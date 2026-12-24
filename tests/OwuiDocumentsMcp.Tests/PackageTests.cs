using System.Text;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tests;

public sealed class PackageTests
{
    private static byte[] Changed(string blank, Action<Package> change)
    {
        var package = Package.Load(Resource.Read(blank));
        change(package);
        return package.Save();
    }

    private static void Refused(byte[] data, string hint, long maxUnpacked = 1 << 28) =>
        Assert.Contains(hint, Assert.Throws<DocumentException>(() => OfficeFile.Open("x.xlsx", data, maxUnpacked)).Message, StringComparison.Ordinal);

    [Fact]
    public void Unreadable_files_are_named()
    {
        byte[] old = [0xD0, 0xCF, 0x11, 0xE0, .. new byte[20]];
        Refused(old, "old binary");
        Refused([.. old, .. Encoding.Unicode.GetBytes("EncryptedPackage")], "password");
        Refused("%PDF-1.7"u8.ToArray(), "not a readable Office file");
        Refused([], "not a readable Office file");
        Refused(Changed("blank.xlsx", package => package.SetContentType("xl/workbook.xml", "application/xml")), "not a Word, Excel or PowerPoint file");
    }

    [Fact]
    public void Attacks_with_xml_are_refused()
    {
        var entities = Changed("blank.xlsx", package =>
            package.Write("xl/workbook.xml", """<?xml version="1.0"?><!DOCTYPE a [<!ENTITY b "c">]><a>&b;</a>"""u8.ToArray()));
        var file = OfficeFile.Open("x.xlsx", entities);
        Assert.Contains("damaged", Assert.Throws<DocumentException>(() => file.Package.Tree("xl/workbook.xml")).Message, StringComparison.Ordinal);

        var deep = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("<a>", 100_000)) + string.Concat(Enumerable.Repeat("</a>", 100_000)));
        Assert.Contains("too many nested", Assert.Throws<DocumentException>(() => Xml.Parse(deep)).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Bombs_and_huge_workbooks_are_refused()
    {
        Refused(Changed("blank.xlsx", package => package.Write("xl/media/x.bin", new byte[5_000_000])), "too large when unpacked", 1_000_000);
        var cells = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("<c />", 2_000_001)));
        Refused(Changed("blank.xlsx", package => package.Write("xl/worksheets/sheet1.xml", cells)), "more than 2,000,000 cells");
    }

    [Fact]
    public void Templates_become_normal_files_without_macros()
    {
        var data = Changed("blank.xlsx", package =>
        {
            package.Add("xl/vbaProject.bin", "macro"u8.ToArray(), "application/vnd.ms-office.vbaProject");
            package.Relate("xl/workbook.xml", "vbaProject", "xl/vbaProject.bin");
            package.SetContentType("xl/workbook.xml", "application/vnd.ms-excel.template.macroEnabled.main+xml");
        });
        var file = OfficeFile.Open("x.xltm", data);
        Assert.True(file.HasMacros);
        file.Package.RemoveMacros();
        Assert.DoesNotContain(file.Package.Names, name => name.Contains("vba", StringComparison.OrdinalIgnoreCase));
        ServerFixture.AssertValid("xlsx", file.Package.Save());
    }

    [Fact]
    public void Previews_of_the_old_content_are_dropped()
    {
        var package = Package.Load(Changed("blank.pptx", package =>
        {
            package.Add("docProps/thumbnail.jpeg", [1], "image/jpeg");
            package.RelateAs("", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail", "docProps/thumbnail.jpeg");
            package.Add("docProps/app2.xml", Xml.Parse("<Properties xmlns=\"urn:x\"><TitlesOfParts>Geheime Folie</TitlesOfParts><Company>Firma</Company></Properties>"), "application/xml");
            package.RelateAs("", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties", "docProps/app2.xml");
        }));
        package.UpdateProperties(null, isNew: false);
        Assert.DoesNotContain("docProps/thumbnail.jpeg", package.Names);
        Assert.Equal("Firma", package.Tree("docProps/app2.xml").Value);
    }

    [Theory]
    [InlineData("Angebot", "Angebot.xlsx")]
    [InlineData("a/b\\c:d.docx", "a b c d.xlsx")]
    [InlineData("../../etc/x.xlsx", "etc x.xlsx")]
    [InlineData("", "document.xlsx")]
    [InlineData("v1.2 final", "v1.2 final.xlsx")]
    public void Output_names_are_safe(string given, string name) => Assert.Equal(name, OfficeFile.OutputName(given, OfficeKind.Xlsx));

    [Fact]
    public void Images_are_recognised_by_content()
    {
        var picture = ImageInfo.Read(ServerFixture.Picture(3000, 1000));
        Assert.Equal(("png", 3000, 1000), (picture.Extension, picture.Width, picture.Height));
        Assert.Throws<DocumentException>(() => ImageInfo.Read("<svg/>"u8.ToArray()));
        Assert.Throws<DocumentException>(() => ImageInfo.Read([0xFF, 0xD8, 0xFF, 0xE0]));
    }
}

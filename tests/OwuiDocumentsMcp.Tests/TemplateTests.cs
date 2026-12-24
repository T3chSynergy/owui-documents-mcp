using System.Text;
using Microsoft.Extensions.FileProviders;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Extensions.Options;
using OwuiDocumentsMcp.Office;
using OwuiDocumentsMcp.Templates;

namespace OwuiDocumentsMcp.Tests;

public sealed class TemplateTests : IDisposable
{
    private readonly DirectoryInfo _folder = Directory.CreateTempSubdirectory("vorlagen");

    public void Dispose() => _folder.Delete(recursive: true);

    private sealed class Host : IHostEnvironment
    {
        public string EnvironmentName { get; set; } = "Testing";

        public string ApplicationName { get; set; } = "Test";

        public string ContentRootPath { get; set; } = Path.GetTempPath();

        public IFileProvider ContentRootFileProvider { get; set; } = new NullFileProvider();
    }

    private static TemplateStore Store(string folder) =>
        new(Options.Create(new DocumentsOptions { TemplatesDirectory = folder }), new Host(), NullLogger<TemplateStore>.Instance);

    private string Write(string name, string text = "")
    {
        var path = Path.Combine(_folder.FullName, name);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, text);
        return path;
    }

    [Fact]
    public void Folder_is_read_with_its_descriptions()
    {
        Write("a/brief.docx");
        Write("b/brief.docx");
        Write("~$brief.docx");
        Write(".versteckt.docx");
        Write("liesmich.txt");
        Write("a/brief.yaml", "title: Brief A\nkeep_content: false\nplaceholders:\n  kunde.name: Name\nstyles: {table: Firma}\n");
        Write("b/brief.yaml", "title: [kaputt\n");
        var store = Store(_folder.FullName);
        Assert.Equal(["a/brief.docx", "b/brief.docx"], store.All().Select(template => template.Name));

        var first = store.Find("brief a")!;
        Assert.Equal((false, "Name", "Firma"), (first.KeepContent, first.Placeholders["kunde.name"], first.Styles["table"]));
        Assert.Equal("b/brief.docx", store.Find(@"B\Brief")!.Name);
        Assert.Null(store.Find("../a/brief"));
        Assert.Null(store.Find(" "));
        Assert.Contains("Several templates", Assert.Throws<DocumentException>(() => store.Find("brief")).Message, StringComparison.Ordinal);

        Directory.Delete(Path.Combine(_folder.FullName, "a"), recursive: true);
        Assert.Equal("b/brief.docx", store.Find("brief")!.Name); // Änderungen gelten ohne Neustart.
        Assert.Empty(Store(Path.Combine(_folder.FullName, "fehlt")).All());
    }

    [Fact]
    public void Links_out_of_the_folder_are_ignored()
    {
        var outside = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.docx");
        File.WriteAllText(outside, "x");
        try
        {
            File.CreateSymbolicLink(Path.Combine(_folder.FullName, "link.docx"), outside);
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
            return; // Windows erlaubt Verknüpfungen nur mit besonderem Recht.
        }
        finally
        {
            File.Delete(outside);
        }

        Assert.Empty(Store(_folder.FullName).All());
    }

    [Fact]
    public void Descriptions_in_an_old_encoding_are_readable()
    {
        Write("brief.dotx");
        File.WriteAllBytes(Path.Combine(_folder.FullName, "brief.yml"), Encoding.Latin1.GetBytes("title: Geschäftsbrief\n"));
        Assert.Equal(("Geschäftsbrief", OfficeKind.Docx), Store(_folder.FullName).All().Select(template => (template.Title, template.Kind)).Single());
    }
}

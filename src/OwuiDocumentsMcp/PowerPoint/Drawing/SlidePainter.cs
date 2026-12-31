using System.Diagnostics;
using System.Globalization;
using System.Xml.Linq;
using OwuiDocumentsMcp.Images;
using OwuiDocumentsMcp.Office;
using SkiaSharp;

namespace OwuiDocumentsMcp.PowerPoint.Drawing;

/// <summary>
/// Zeichnet Folien als Bild, damit ein Modell ihr Aussehen prüfen kann. Das ist eine Vorschau ohne PowerPoint: Aufbau,
/// Farben, Text, Tabellen und Diagramme stimmen, Feinheiten wie Schatten, 3D und Animationen fehlen.
/// </summary>
internal sealed class SlidePainter : IDisposable
{
    private const float EmuPerPoint = 12_700;

    /// <summary>Längste Seite in Pixeln. Mehr verkleinern viele Modelle wieder.</summary>
    private const float Longest = 1600;

    /// <summary>Längste Seite, wenn nur Farben zu vergleichen sind.</summary>
    private const float Smallest = 480;

    private const int MaxGroups = 20;
    private const int MaxHints = 10;

    /// <summary>Text darf seinen Rahmen um so viel überragen, ohne dass es auffällt, in Punkt.</summary>
    internal const float Tolerance = 6;

    private static readonly TimeSpan MaxTime = TimeSpan.FromSeconds(15);

    /// <summary>Ein PDF enthält alle Folien und darf länger dauern.</summary>
    private static readonly TimeSpan MaxPdfTime = TimeSpan.FromSeconds(60);

    /// <summary>Fotos kommen als JPEG ins PDF. Verlustfrei wären sie um ein Vielfaches größer.</summary>
    private const int PhotoQuality = 90;

    /// <summary>Unter diesem Kontrast ist Text kaum zu erkennen. Bewusst niedrig, damit zartes Grau in Vorlagen keine Meldung auslöst.</summary>
    private const double BarelyVisible = 2;

    /// <summary>Unter diesem Kontrast gilt nach WCAG auch großer Text als schlecht lesbar.</summary>
    private const double HardlyReadable = 3;

    private const string HardToRead = "hard to read: ";

    private readonly Presentation _deck;
    private readonly FontBook _fonts = new();
    private readonly ImageCache _images;
    private readonly Stopwatch _clock = Stopwatch.StartNew();
    private TimeSpan _maxTime = MaxTime;
    private float _scale;
    private double _minContrast = BarelyVisible;
    private readonly SKSize _size;
    private readonly List<string> _hints = [];
    private SKCanvas _canvas = null!;
    private Brush _brush = null!;

    /// <summary>Wie die Zeichenfläche vor der ersten Form steht. In einem PDF ist das nicht dasselbe wie in einem Bild.</summary>
    private SKMatrix _base;

    /// <summary>In ein PDF kommen auch die Links. Ein Bild hat keine.</summary>
    private bool _isPdf;
    private List<Sheet> _sheets = [];
    private int _number;

    /// <summary>Beim Zeichnen als Bild: was schon gezeichnet ist, um Text mit dem zu vergleichen, was hinter ihm liegt.</summary>
    private SKSurface? _surface;

    /// <summary>Beim Messen: je Form die Fläche in Punkt, die sie bedeckt.</summary>
    private List<(Shape Shape, SKRect Area)>? _seen;

    /// <summary>Die Form der Folie, des Layouts oder des Masters, zu der gerade gezeichnet wird. In einer Gruppe ist es die Gruppe.</summary>
    private Shape? _whole;

    public SlidePainter(Presentation deck)
    {
        _deck = deck;
        _images = new ImageCache(deck.Package);
        _size = new SKSize(Math.Clamp(deck.Width / EmuPerPoint, 36, 5000), Math.Clamp(deck.Height / EmuPerPoint, 36, 5000));
        _scale = Longest / Math.Max(_size.Width, _size.Height);
    }

    /// <summary>Texte der zuletzt gezeichneten Folie, die nicht in ihre Form passen.</summary>
    public List<Tight> Texts { get; } = [];

    /// <summary>Schriften der Präsentation, die es auf dem Server nicht gibt.</summary>
    public IReadOnlyCollection<string> MissingFonts => _fonts.Missing;

    private Package Package => _deck.Package;

    /// <summary>Nummer, die auf der Folie steht. Die Zählung kann später als bei 1 beginnen.</summary>
    private int Number => _number + _deck.Root.Int("firstSlideNum", 1) - 1;

    public void Dispose()
    {
        _images.Dispose();
        _fonts.Dispose();
    }

    /// <summary>Das Bild einer Folie und was daran auffällt, z. B. Text, der nicht in seinen Rahmen passt.</summary>
    public (Picture Picture, IReadOnlyList<string> Hints) Draw(int number)
    {
        var info = new SKImageInfo((int)Math.Ceiling(_size.Width * _scale), (int)Math.Ceiling(_size.Height * _scale), SKColorType.Rgba8888, SKAlphaType.Opaque);
        using var surface = SKSurface.Create(info) ?? throw new DocumentException("The slide cannot be drawn.");
        surface.Canvas.Clear(SKColors.White);
        surface.Canvas.Scale(_scale);
        _surface = surface;
        try
        {
            Paint(number, surface.Canvas);
        }
        finally
        {
            _surface = null;
        }

        return (PictureConverter.Encode($"slide{number}", surface), [.. _hints]);
    }

    /// <summary>
    /// Alle Folien als PDF, eine Seite je Folie, ohne ausgeblendete. Text bleibt Text: Er lässt sich suchen und kopieren,
    /// und Links funktionieren.
    /// </summary>
    /// <param name="title">Titel in den Eigenschaften der Datei.</param>
    public PdfFile Pdf(string title)
    {
        var wanted = Enumerable.Range(1, _deck.Slides.Count).ToLookup(number => Package.Tree(_deck.Slides[number - 1]).Flag("show", fallback: true));
        if (!wanted[true].Any())
        {
            throw new DocumentException("A PDF needs at least one slide that is not hidden.");
        }

        (_maxTime, _isPdf) = (MaxPdfTime, true);
        _clock.Restart();
        var hints = new List<(int Slide, string Hint)>();
        using var file = new MemoryStream();
        using var white = new SKPaint { Color = SKColors.White };
        using (var document = SKDocument.CreatePdf(file, new SKDocumentPdfMetadata { Title = title, Creator = "owui-documents-mcp", EncodingQuality = PhotoQuality })
            ?? throw new DocumentException("The PDF cannot be created."))
        {
            foreach (var number in wanted[true])
            {
                // Ohne eigenes Weiß ist die Seite in manchen Programmen durchsichtig.
                var canvas = document.BeginPage(_size.Width, _size.Height);
                canvas.DrawRect(new SKRect(0, 0, _size.Width, _size.Height), white);
                Paint(number, canvas);
                hints.AddRange(_hints.Select(hint => (number, hint)));
                document.EndPage();
            }

            document.Close();
        }

        return new PdfFile(file.ToArray(), hints, [.. wanted[false]], [.. _fonts.Missing]);
    }

    /// <summary>Text einer Folie, der sich kaum von dem abhebt, was hinter ihm liegt. Dafür genügt ein kleines Bild.</summary>
    public IReadOnlyList<string> Unreadable(int number)
    {
        var scale = _scale;
        (_scale, _minContrast) = (Smallest / Math.Max(_size.Width, _size.Height), HardlyReadable);
        try
        {
            return [.. Draw(number).Hints.Where(hint => hint.StartsWith(HardToRead, StringComparison.Ordinal)).Select(hint => hint[HardToRead.Length..])];
        }
        finally
        {
            (_scale, _minContrast) = (scale, BarelyVisible);
        }
    }

    /// <summary>
    /// Was auf einer Folie wo zu sehen ist: je Form der Folie, des Layouts und des Masters die Fläche, die sie bedeckt.
    /// Von einem Textfeld ohne Füllung und Rahmen ist das nur der Text, mit einem Zuschlag für andere Schriften. So
    /// findet sich freier Platz auch in einem Platzhalter, der über die ganze Folie reicht und drei Zeilen enthält.
    /// </summary>
    public IReadOnlyList<(Shape Shape, Box Area)> Measure(int number)
    {
        // Gezeichnet wird wie sonst, nur ohne Bilder und auf eine winzige Fläche. So gelten dieselben Regeln wie im Bild.
        using var surface = SKSurface.Create(new SKImageInfo(8, 8)) ?? throw new DocumentException("The slide cannot be measured.");
        var seen = _seen = [];
        try
        {
            Paint(number, surface.Canvas);
        }
        finally
        {
            _seen = null;
        }

        static long Emu(float points) => (long)Math.Round(points * (double)EmuPerPoint);
        return [.. seen.Select(entry => (entry.Shape, new Box(Emu(entry.Area.Left), Emu(entry.Area.Top), Emu(entry.Area.Width), Emu(entry.Area.Height))))];
    }

    /// <summary>Was an einer Folie auffällt, ohne sie als Bild auszugeben, z. B. Text, der nicht in seinen Rahmen passt.</summary>
    public IReadOnlyList<string> Hints(int number)
    {
        Measure(number);
        return [.. _hints];
    }

    private void Paint(int number, SKCanvas canvas)
    {
        _number = number;
        _hints.Clear();
        Texts.Clear();
        _canvas = canvas;
        _base = canvas.TotalMatrix;
        _brush = new Brush(_canvas, Package, _images) { SkipsPictures = _seen is not null };
        var slide = _deck.Slides[number - 1];
        var layout = _deck.LayoutOf(slide);
        var sheets = _sheets = Sheets(slide, layout);
        if (_seen is null)
        {
            DrawBackground(sheets);
        }

        // Von hinten nach vorn. Platzhalter von Master und Layout sind nur Muster und bleiben unsichtbar.
        // showMasterSp="0" blendet alles aus, was dahinter liegt.
        foreach (var sheet in Enumerable.Reverse(sheets.Take(sheets.FindIndex(sheet => !sheet.Root.Flag("showMasterSp", fallback: true)) is >= 0 and var last ? last + 1 : sheets.Count)))
        {
            foreach (var shape in Shapes(Presentation.Tree(sheet.Root)).Where(shape => sheet.Part == slide || shape.Placeholder is null))
            {
                _whole = shape;
                DrawShape(shape, new Frame(sheet, layout));
            }
        }

        if (_brush.Unreadable.Count > 0)
        {
            Hint($"gray box instead of {string.Join(", ", _brush.Unreadable)}, this image format cannot be drawn here");
        }
    }

    /// <summary>Merkt sich beim Messen eine Fläche, die die Form bedeckt, zu der gerade gezeichnet wird.</summary>
    /// <param name="area">Die Fläche in der Form, so gedreht und verschoben wie die Zeichenfläche gerade.</param>
    private void Mark(SKRect area)
    {
        if (_seen is null || _whole is null)
        {
            return;
        }

        var covered = _canvas.TotalMatrix.MapRect(area);
        if (_seen.Count > 0 && ReferenceEquals(_seen[^1].Shape, _whole))
        {
            covered = SKRect.Union(_seen[^1].Area, covered);
            _seen.RemoveAt(_seen.Count - 1);
        }

        _seen.Add((_whole, covered));
    }

    /// <summary>Folie, Layout und Master, soweit sie zu sehen sind.</summary>
    private List<Sheet> Sheets(string slide, Layout? layout)
    {
        var root = Package.Tree(slide);
        var master = layout is null ? null : Package.Tree(layout.Master);
        var themePart = layout is null ? null : Package.Related(layout.Master, "theme").FirstOrDefault();
        var theme = themePart is null ? null : Package.Tree(themePart);
        var map = master?.Element(Ns.P + "clrMap");

        Sheet Sheet(string part, XElement tree)
        {
            var other = tree.Element(Ns.P + "clrMapOvr")?.Element(Ns.A + "overrideClrMapping");
            map = other ?? map;
            return new Sheet(part, tree, new Theme(themePart ?? part, theme, map));
        }

        if (layout is null)
        {
            return [Sheet(slide, root)];
        }

        var back = new Sheet(layout.Master, master!, new Theme(themePart ?? layout.Master, theme, map));
        var middle = Sheet(layout.Part, layout.Root);
        var front = Sheet(slide, root);
        return [front, middle, back];
    }

    private void DrawBackground(List<Sheet> sheets)
    {
        var found = sheets.Select(sheet => (Sheet: sheet, Node: sheet.Root.Element(Ns.P + "cSld")?.Element(Ns.P + "bg"))).FirstOrDefault(entry => entry.Node is not null);
        if (found.Node is null)
        {
            return;
        }

        var (sheet, area) = (found.Sheet, new SKRect(0, 0, _size.Width, _size.Height));
        using var path = Rectangle(area);
        if (found.Node.Element(Ns.P + "bgPr") is { } own)
        {
            _brush.Fill(path, Brush.FillIn(own), area, sheet.Theme, sheet.Part);
        }
        else if (found.Node.Element(Ns.P + "bgRef") is { } reference)
        {
            _brush.Fill(path, sheet.Theme.Fill(reference.Int("idx")), area, sheet.Theme, sheet.Theme.Part, sheet.Theme.Color(reference));
        }
    }

    /// <summary>Füllt eine Fläche so, als sähe man durch sie hindurch auf den Hintergrund der Folie.</summary>
    private void FillWithBackground(SKPath path)
    {
        using var _ = new SKAutoCanvasRestore(_canvas);
        _canvas.ClipPath(path, SKClipOperation.Intersect, antialias: true);
        _canvas.SetMatrix(_base);
        DrawBackground(_sheets);
    }

    // Formen

    /// <summary>
    /// Formen in der Reihenfolge des Stapels. Zu neueren Arten wie Formeln oder 3D-Modellen legt PowerPoint einen
    /// einfachen Ersatz bei, der sich zeichnen lässt.
    /// </summary>
    private static IEnumerable<Shape> Shapes(XElement? tree)
    {
        foreach (var node in tree?.Elements() ?? [])
        {
            if (node.Name == Ns.Mc + "AlternateContent")
            {
                var simple = Shapes(node.Element(Ns.Mc + "Fallback")).ToList();
                foreach (var shape in simple.Count > 0 ? simple : Shapes(node.Element(Ns.Mc + "Choice")))
                {
                    yield return shape;
                }
            }
            else if (node.Name.LocalName is "sp" or "pic" or "graphicFrame" or "grpSp" or "cxnSp")
            {
                yield return new Shape(node);
            }
        }
    }

    private void DrawShape(Shape shape, Frame frame)
    {
        if (_seen is null && _clock.Elapsed > _maxTime)
        {
            throw new DocumentException(_isPdf
                ? $"The PDF takes too long, it stopped at slide {_number}. Delete slides or split the presentation, or leave out `pdf`."
                : $"Drawing slide {_number} takes too long. Use read_pptx instead.");
        }

        if (shape.IsEmptyPlaceholder)
        {
            // Beim Bearbeiten steht dort "Titel hinzufügen", beim Vorführen nichts.
            if (!shape.IsFurniture)
            {
                Hint($"the placeholder \"{shape.Name}\" is empty");
            }

            return;
        }

        var (transform, box) = (Transform(shape), Place(shape, frame));
        if (shape.IsHidden || !IsDrawable(box))
        {
            return;
        }

        var turn = transform.Int("rot") / 60_000f;
        var (flipX, flipY) = (transform.Flag("flipH"), transform.Flag("flipV"));
        using var _ = new SKAutoCanvasRestore(_canvas);
        _canvas.Translate(box.MidX, box.MidY);
        _canvas.RotateDegrees(turn);
        _canvas.Scale(flipX ? -1 : 1, flipY ? -1 : 1);
        _canvas.Translate(-box.Width / 2, -box.Height / 2);
        var size = new SKSize(box.Width, box.Height);
        frame = frame with { FlipX = frame.FlipX ^ flipX, FlipY = frame.FlipY ^ flipY };
        switch (shape.Node.Name.LocalName)
        {
            case "grpSp":
                DrawGroup(shape, transform, size, frame);
                break;
            case "graphicFrame":
                DrawContent(shape, size, frame);
                break;
            default:
                DrawOutline(shape, size, frame);
                break;
        }
    }

    private static XElement? Transform(Shape shape) =>
        shape.Format?.Element(Ns.A + "xfrm") ?? shape.Node.Element(shape.Node.Name.Namespace + "xfrm") ?? shape.Node.Element(shape.Node.Name.Namespace + "grpSpPr")?.Element(Ns.A + "xfrm");

    /// <summary>Lage in Punkt, innerhalb der umgebenden Gruppe.</summary>
    private SKRect Place(Shape shape, Frame frame)
    {
        var box = Box.Of(Transform(shape)) ?? _deck.Position(shape, frame.Layout);
        var (left, top) = (((box.Left / EmuPerPoint) - frame.OriginX) * frame.ScaleX, ((box.Top / EmuPerPoint) - frame.OriginY) * frame.ScaleY);
        return SKRect.Create(left, top, box.Width / EmuPerPoint * frame.ScaleX, box.Height / EmuPerPoint * frame.ScaleY);
    }

    private bool IsDrawable(SKRect box)
    {
        var limit = 100 * Math.Max(_size.Width, _size.Height);
        return new[] { box.Left, box.Top, box.Width, box.Height }.All(value => float.IsFinite(value) && Math.Abs(value) < limit) && box.Width >= 0 && box.Height >= 0;
    }

    private void DrawGroup(Shape shape, XElement? transform, SKSize size, Frame frame)
    {
        if (frame.Depth > MaxGroups)
        {
            return;
        }

        var (origin, extent) = (transform?.Element(Ns.A + "chOff"), transform?.Element(Ns.A + "chExt"));
        var (width, height) = (extent.Long("cx") / EmuPerPoint, extent.Long("cy") / EmuPerPoint);
        var inner = frame with
        {
            OriginX = origin.Long("x") / EmuPerPoint,
            OriginY = origin.Long("y") / EmuPerPoint,
            ScaleX = width > 0 ? size.Width / width : 1,
            ScaleY = height > 0 ? size.Height / height : 1,
            Fill = Brush.FillIn(shape.Node.Element(shape.Node.Name.Namespace + "grpSpPr")) is { } fill && fill.Name.LocalName != "grpFill" ? fill : frame.Fill,
            Depth = frame.Depth + 1,
        };
        foreach (var child in Shapes(shape.Node))
        {
            DrawShape(child, inner);
        }
    }

    /// <summary>Form, Linie oder Bild.</summary>
    private void DrawOutline(Shape shape, SKSize size, Frame frame)
    {
        var (sheet, theme) = (frame.Sheet, frame.Sheet.Theme);
        var patterns = Patterns(shape, frame.Layout);
        var style = shape.Node.Element(shape.Node.Name.Namespace + "style");
        // Eigene Angaben gehen vor, dann kommt die Formatvorlage der Form und erst danach das Layout.
        IReadOnlyList<XElement> properties = [.. patterns.Select(pattern => pattern.Format).Prepend(shape.Format).OfType<XElement>()];
        var area = new SKRect(0, 0, size.Width, size.Height);

        var outline = properties.SelectMany(node => node.Elements()).FirstOrDefault(node => node.Name.LocalName is "prstGeom" or "custGeom");
        var geometry = new Geometry(outline, size.Width, size.Height);

        var fill = Brush.FillIn(shape.Format);
        var (part, own) = (sheet.Part, (SKColor?)null);
        if (fill?.Name.LocalName == "grpFill")
        {
            fill = frame.Fill;
        }
        else if (fill is null && style?.Element(Ns.A + "fillRef") is { } reference)
        {
            (fill, part, own) = (theme.Fill(reference.Int("idx")), theme.Part, theme.Color(reference));
        }

        fill ??= properties.Select(Brush.FillIn).FirstOrDefault(node => node is not null);

        DrawShadow(geometry, properties, style, fill, theme);
        var picture = shape.Node.Element(shape.Node.Name.Namespace + "blipFill");
        foreach (var piece in geometry.Outlines)
        {
            if (shape.Node.Flag("useBgFill"))
            {
                FillWithBackground(piece.Path);
            }
            else
            {
                _brush.Fill(piece.Path, fill, area, theme, part, own, piece.Fill);
            }

            if (picture is not null)
            {
                _brush.Fill(piece.Path, picture, area, theme, sheet.Part);
            }
        }

        var lines = Lines(properties, style, theme, out var lineColor);
        using (var line = Brush.Line(lines, theme, lineColor))
        {
            foreach (var piece in geometry.Outlines.Where(piece => line is not null && piece.HasLine))
            {
                _canvas.DrawPath(piece.Path, line!);
                _brush.Arrows(piece.Path, lines, line!);
            }

            // Ohne Füllung und Linie ist von der Form selbst nichts zu sehen, nur ihr Text.
            if (line is not null || picture is not null || shape.Node.Flag("useBgFill") || fill is { Name.LocalName: not "noFill" })
            {
                Mark(area);
            }
        }

        foreach (var piece in geometry.Outlines)
        {
            piece.Path.Dispose();
        }

        if (shape.Text is { } body)
        {
            // SmartArt gibt für den Text oft einen eigenen Bereich an.
            var inner = Box.Of(shape.Node.Element(shape.Node.Name.Namespace + "txXfrm"));
            var place = Box.Of(shape.Format?.Element(Ns.A + "xfrm"));
            var space = inner is { } text && place is { } outer
                ? SKRect.Create((text.Left - outer.Left) / EmuPerPoint, (text.Top - outer.Top) / EmuPerPoint, text.Width / EmuPerPoint, text.Height / EmuPerPoint)
                : geometry.TextArea;
            DrawText(shape, body, space, size, patterns, style, frame);
        }
    }

    private static IReadOnlyList<XElement> Lines(IReadOnlyList<XElement> properties, XElement? style, Theme theme, out SKColor? own)
    {
        var reference = style?.Element(Ns.A + "lnRef");
        own = theme.Color(reference);
        var lines = properties.Select(node => node.Element(Ns.A + "ln")).ToList();
        lines.Insert(Math.Min(1, lines.Count), reference is null ? null : theme.Line(reference.Int("idx")));
        return [.. lines.OfType<XElement>()];
    }

    private void DrawShadow(Geometry geometry, IReadOnlyList<XElement> properties, XElement? style, XElement? fill, Theme theme)
    {
        var effects = properties.Select(node => node.Element(Ns.A + "effectLst")).FirstOrDefault(node => node is not null);
        var reference = style?.Element(Ns.A + "effectRef");
        effects ??= reference is null ? null : theme.Effects(reference.Int("idx"));
        if (effects?.Element(Ns.A + "outerShdw") is not { } shadow || fill?.Name.LocalName is null or "noFill" || theme.Color(shadow, theme.Color(reference)) is not { } color)
        {
            return;
        }

        var (sin, cos) = MathF.SinCos(shadow.Int("dir") / 60_000f * MathF.PI / 180);
        var distance = Math.Clamp(shadow.Long("dist") / EmuPerPoint, 0, 100);
        using var blur = SKMaskFilter.CreateBlur(SKBlurStyle.Normal, Math.Clamp(shadow.Long("blurRad") / EmuPerPoint / 2, 0.1f, 30));
        using var paint = new SKPaint { Color = color, MaskFilter = blur, IsAntialias = true };
        using var _ = new SKAutoCanvasRestore(_canvas);
        _canvas.Translate(cos * distance, sin * distance);
        foreach (var piece in geometry.Outlines.Where(piece => piece.Fill != "none"))
        {
            _canvas.DrawPath(piece.Path, paint);
        }
    }

    /// <summary>Die Platzhalter in Layout und Master, von denen eine Form erbt.</summary>
    private List<Shape> Patterns(Shape shape, Layout? layout)
    {
        if (shape.Placeholder is null || layout is null)
        {
            return [];
        }

        var middle = layout.Placeholders.FirstOrDefault(other => other.Index == shape.Index) ?? layout.Placeholders.FirstOrDefault(other => other.Type == shape.Type);
        return [.. new[] { middle, _deck.MasterPlaceholder(middle?.Type ?? shape.Type!, layout) }.OfType<Shape>()];
    }

    // Text

    private void DrawText(Shape shape, XElement body, SKRect area, SKSize size, List<Shape> patterns, XElement? style, Frame frame)
    {
        if (!body.Descendants(Ns.A + "t").Any(text => text.Value.Length > 0))
        {
            return;
        }

        var bodies = patterns.Select(pattern => pattern.Text).Prepend(body).OfType<XElement>().ToList();
        var own = body.Element(Ns.A + "bodyPr");
        IReadOnlyList<XElement> settings = [.. bodies.Select(node => node.Element(Ns.A + "bodyPr")).OfType<XElement>()];
        string? Setting(string name) => settings.Select(node => node.Get(name)).FirstOrDefault(value => value is not null);
        float Inset(string name, long fallback) => Math.Clamp((settings.FirstOrDefault(node => node.Get(name) is not null)?.Long(name) ?? fallback) / EmuPerPoint, 0, 2000);

        using var _ = new SKAutoCanvasRestore(_canvas);
        // Text steht auch in gespiegelten Formen lesbar da.
        _canvas.Translate(size.Width / 2, size.Height / 2);
        _canvas.Scale(frame.FlipX ? -1 : 1, frame.FlipY ? -1 : 1);
        var turn = (frame.FlipY ? 180 : 0) + (own.Int("rot") / 60_000f) + (Setting("vert") switch { "vert" or "eaVert" or "wordArtVert" => 90, "vert270" => 270, _ => 0 });
        _canvas.RotateDegrees(turn);
        var isUpright = Setting("vert") is "vert" or "eaVert" or "wordArtVert" or "vert270";
        area.Offset(-size.Width / 2, -size.Height / 2);
        area = isUpright ? SKRect.Create(area.Top, area.Left, area.Height, area.Width) : area;
        area = new SKRect(area.Left + Inset("lIns", 91_440), area.Top + Inset("tIns", 45_720), area.Right - Inset("rIns", 91_440), area.Bottom - Inset("bIns", 45_720));

        var wraps = Setting("wrap") != "none";
        var columns = Math.Clamp(int.TryParse(Setting("numCol"), out var count) ? count : 1, 1, 16);
        var gap = Inset("spcCol", 0);
        var fit = settings.SelectMany(node => node.Elements()).FirstOrDefault(node => node.Name.LocalName is "normAutofit" or "noAutofit" or "spAutoFit");
        var lists = bodies.Select(node => node.Element(Ns.A + "lstStyle")).Concat(MasterText(shape, patterns, frame)).ToList();
        lists.Insert(1, TextStyle.Defaults(style?.Element(Ns.A + "fontRef")));
        var width = (area.Width - (gap * (columns - 1))) / columns;
        var flow = new TextFlow(_fonts, body, new TextStyle(frame.Sheet.Theme, [.. lists.OfType<XElement>()], Number), wraps ? width : float.PositiveInfinity, fit?.Name.LocalName == "normAutofit" ? fit : null);

        var free = area.Height - (columns > 1 ? Math.Min(flow.Height, area.Height) : flow.Height);
        var top = area.Top + (Setting("anchor") switch { "ctr" => free / 2, "b" => free, _ => 0 });
        if (!wraps || Setting("anchorCtr") is "1" or "true")
        {
            // Ohne Umbruch richtet sich der Text an seiner eigenen Breite aus.
            area = SKRect.Create(area.MidX - (flow.Width / 2), area.Top, flow.Width, area.Height);
        }

        if (own?.Element(Ns.A + "prstTxWarp")?.Get("prst") is not (null or "textNoShape" or "textPlain"))
        {
            Hint($"the WordArt \"{shape.Name}\" is bent in PowerPoint, here it is drawn as plain text");
        }

        if (flow.HasRightToLeft)
        {
            Hint("Arabic and Hebrew letters are drawn in the wrong order here, PowerPoint shows them correctly");
        }

        // Mit den Schriften auf dem Rechner der Person braucht der Text oft etwas mehr Platz, mit einer Ersatzschrift erst recht.
        var extra = _fonts.Missing.Count > 0 ? 0.2f : 0.1f;
        if (_seen is not null && flow.Bounds(new SKRect(area.Left, top, area.Right, Math.Max(area.Bottom, top)), columns, gap, extra, out var taller) is { } covered)
        {
            // Er wächst von dort weg, wo er verankert ist.
            taller += covered.Height * extra / 2;
            var (up, down) = Setting("anchor") switch { "ctr" => (taller / 2, taller / 2), "b" => (taller, 0f), _ => (0f, taller) };
            Mark(new SKRect(covered.Left, covered.Top - up, covered.Right, covered.Bottom + down));
        }

        var place = new SKRect(area.Left, top, area.Right, Math.Max(area.Bottom, top));
        CompareColors(shape, flow.Colors(place, columns, gap));
        flow.Draw(_canvas, place, columns, gap);
        foreach (var (spot, id) in _isPdf ? flow.Links(place, columns, gap) : [])
        {
            Link(spot, frame.Sheet.Part, id);
        }

        if (Math.Max(area.Height, 0) * columns is var room && (flow.Height > room || flow.Broken is not null))
        {
            Texts.Add(new Tight(shape, flow.Height, room, fit?.Name.LocalName == "spAutoFit", flow.Broken));
        }

        // Ein Rahmen, der mit dem Text wächst, fällt nur auf, wenn der Text den Rand der Folie erreicht.
        var space = fit?.Name.LocalName == "spAutoFit" ? _size.Height - Tolerance : Math.Max(area.Height, 0) * columns;
        if (flow.Height > space + Tolerance)
        {
            // Die Formen in der Zeichnung eines SmartArt haben keine Namen.
            Hint($"the text of {(shape.Name.Length > 0 ? $"\"{shape.Name}\"" : "a SmartArt box")} needs {Cm(flow.Height)} cm height, but there is room for {Cm(space)} cm");
        }
    }

    /// <summary>Macht eine Fläche im PDF anklickbar. Links auf andere Folien und auf Dateien fehlen dort.</summary>
    private void Link(SKRect area, string part, string? id)
    {
        if (Package.Relation(part, id) is { IsExternal: true } relation && Uri.TryCreate(relation.Target, UriKind.Absolute, out var address) && address.Scheme is "http" or "https" or "mailto")
        {
            _canvas.DrawUrlAnnotation(area, address.AbsoluteUri);
        }
    }

    /// <summary>Vergleicht die Schriftfarbe mit dem, was an derselben Stelle schon gezeichnet ist.</summary>
    private void CompareColors(Shape shape, IEnumerable<(SKRect Area, SKColor Color, int Letters)> parts)
    {
        if (_surface?.PeekPixels() is not { } pixels)
        {
            return;
        }

        using (pixels)
        {
            var (all, bad) = (0, 0);
            var worst = (Contrast: double.MaxValue, Text: SKColors.Black, Back: SKColors.White);
            foreach (var (area, color, letters) in parts.Take(400))
            {
                var seen = _canvas.TotalMatrix.MapRect(area);
                var points = (from x in Enumerable.Range(0, 4)
                              from y in Enumerable.Range(0, 3)
                              let left = (int)(seen.Left + ((x + 0.5f) * seen.Width / 4))
                              let up = (int)(seen.Top + ((y + 0.5f) * seen.Height / 3))
                              where left >= 0 && up >= 0 && left < pixels.Width && up < pixels.Height
                              select pixels.GetPixelColor(left, up)).ToList();
                if (points.Count == 0)
                {
                    continue; // Neben der Folie.
                }

                // Hinter Text auf einem Foto liegen viele Farben. Es zählt der mittlere Kontrast, nicht die ungünstigste Stelle.
                var (contrast, text, back) = points.Select(back => (Text: Brush.Mix(back, color.WithAlpha(255), color.Alpha / 255f), Back: back))
                    .Select(pair => (DeckColor.Contrast(pair.Text, pair.Back), pair.Text, pair.Back)).OrderBy(entry => entry.Item1).ElementAt(points.Count / 2);
                all += letters;
                if (contrast < _minContrast)
                {
                    bad += letters;
                    worst = contrast < worst.Contrast ? (contrast, text, back) : worst;
                }
            }

            if (bad * 2 > all)
            {
                Hint($"{HardToRead}{(shape.Name.Length > 0 ? $"\"{shape.Name}\"" : "a SmartArt box")} with text {DeckColor.Hex(worst.Text)} on {DeckColor.Hex(worst.Back)}");
            }
        }
    }

    private void Hint(string text)
    {
        if (_hints.Count < MaxHints && !_hints.Contains(text))
        {
            _hints.Add(text);
        }
    }

    private static string Cm(float points) => Box.Cm((long)(points * EmuPerPoint));

    /// <summary>Vorgaben für Text aus Master und Präsentation.</summary>
    private IEnumerable<XElement?> MasterText(Shape shape, List<Shape> patterns, Frame frame)
    {
        if (shape.Placeholder is not null && frame.Layout is { } layout)
        {
            var styles = Package.Tree(layout.Master).Element(Ns.P + "txStyles");
            yield return (patterns.FirstOrDefault()?.Type ?? shape.Type) switch
            {
                "title" or "ctrTitle" => styles?.Element(Ns.P + "titleStyle"),
                "dt" or "ftr" or "sldNum" => styles?.Element(Ns.P + "otherStyle"),
                _ => styles?.Element(Ns.P + "bodyStyle"),
            };
        }

        yield return _deck.Root.Element(Ns.P + "defaultTextStyle");
    }

    // Tabellen, Diagramme, SmartArt

    private void DrawContent(Shape shape, SKSize size, Frame frame)
    {
        var data = shape.Node.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData");
        if (data?.Element(Ns.A + "tbl") is { } table)
        {
            DrawTable(shape, table, size, frame);
        }
        else if (_seen is not null)
        {
            // Diagramm, SmartArt oder Objekt füllen ihren Rahmen aus.
            Mark(new SKRect(0, 0, size.Width, size.Height));
        }
        else if (Package.Relation(frame.Sheet.Part, data?.Element(Ns.C + "chart")?.Get(Ns.R + "id")) is { } chart && Package.Contains(chart.Target))
        {
            var texts = new[] { _deck.Root.Element(Ns.P + "defaultTextStyle") }.OfType<XElement>().ToList();
            var root = Package.Tree(chart.Target);
            var theme = Package.Related(chart.Target, "themeOverride").FirstOrDefault() is { } other
                ? new Theme(other, Package.Tree(other), root.Element(Ns.C + "clrMapOvr"))
                : frame.Sheet.Theme;
            var painter = new ChartPainter(_brush, _fonts, new TextStyle(theme, texts, Number), chart.Target, Culture(frame.Sheet.Root));
            if (!painter.Draw(root, size))
            {
                DrawSubstitute(size, "chart", $"the chart \"{shape.Name}\" is of a kind that cannot be drawn here");
            }
        }
        else if (data?.Element(Ns.Dgm + "relIds") is not null)
        {
            DrawSmartArt(shape, size, frame);
        }
        else if (data?.Descendants(Ns.P + "pic").FirstOrDefault() is { } picture)
        {
            // Eingebettete Objekte bringen ein Bild ihres Inhalts mit.
            _brush.Picture(picture.Element(Ns.P + "blipFill") ?? picture, new SKRect(0, 0, size.Width, size.Height), frame.Sheet.Theme, frame.Sheet.Part);
        }
        else
        {
            DrawSubstitute(size, "object", $"\"{shape.Name}\" cannot be drawn here");
        }
    }

    /// <summary>PowerPoint zeigt Zahlen nach der Sprache des Rechners. Hier entscheidet die Sprache der Folie.</summary>
    private static CultureInfo Culture(XElement root) =>
        root.Descendants().Select(node => node.Get("lang")).FirstOrDefault(value => value is not null)?.StartsWith("de", StringComparison.OrdinalIgnoreCase) == true
            ? CultureInfo.GetCultureInfo("de-DE")
            : CultureInfo.InvariantCulture;

    private void DrawSubstitute(SKSize size, string kind, string hint)
    {
        using var gray = new SKPaint { Color = new SKColor(0xD9, 0xD9, 0xD9) };
        _canvas.DrawRect(new SKRect(0, 0, size.Width, size.Height), gray);
        Hint($"gray box: {hint}");
        using var text = new SKPaint { Color = SKColors.DimGray, IsAntialias = true };
        _canvas.DrawText($"[{kind}]", size.Width / 2, size.Height / 2, SKTextAlign.Center, _fonts.Font(_fonts.Face("Arial", bold: false, italic: false), 14), text);
    }

    /// <summary>PowerPoint legt zu SmartArt die fertigen Formen ab.</summary>
    private void DrawSmartArt(Shape shape, SKSize size, Frame frame)
    {
        var drawing = Package.Relations(frame.Sheet.Part).Where(relation => relation.Kind == "diagramDrawing" && Package.Contains(relation.Target)).Select(relation => relation.Target).ToList();
        var ids = shape.Node.Descendants(Ns.Dgm + "relIds").First();
        // Welche Zeichnung zu welchem SmartArt gehört, steht in dessen Daten.
        var number = Package.Relation(frame.Sheet.Part, ids.Get(Ns.R + "dm")) is { } relation && Package.Contains(relation.Target)
            ? Package.Tree(relation.Target).Descendants().FirstOrDefault(node => node.Name.LocalName == "dataModelExt")?.Get("relId")
            : null;
        var part = Package.Relation(frame.Sheet.Part, number) is { } known && Package.Contains(known.Target) ? known.Target : drawing.FirstOrDefault();
        var shapes = part is null ? [] : Shapes(Package.Tree(part).Elements().FirstOrDefault(node => node.Name.LocalName == "spTree")).ToList();
        if (part is null || shapes.Count == 0)
        {
            DrawSubstitute(size, "SmartArt", $"the SmartArt \"{shape.Name}\" cannot be drawn here");
            return;
        }

        var inner = new Frame(frame.Sheet with { Part = part }, null) { Depth = frame.Depth + 1, FlipX = frame.FlipX, FlipY = frame.FlipY };
        foreach (var child in shapes)
        {
            DrawShape(child, inner);
        }
    }

    private void DrawTable(Shape shape, XElement table, SKSize size, Frame frame)
    {
        var styles = Package.Related(_deck.Main, "tableStyles").FirstOrDefault() is { } part ? Package.Tree(part) : null;
        var painter = new TablePainter(_brush, _fonts, frame.Sheet, styles, _deck.Root.Element(Ns.P + "defaultTextStyle"), Number);
        var height = painter.Draw(table);
        if (painter.Broken is { } word)
        {
            Texts.Add(new Tight(shape, height, height, Grows: true, word));
        }

        // Eine Tabelle ist so breit wie ihre Spalten und so hoch wie ihr Text, auch wenn ihr Rahmen kleiner ist.
        var width = table.Element(Ns.A + "tblGrid")?.Elements(Ns.A + "gridCol").Sum(column => Math.Clamp(column.Long("w"), 0, 100_000_000) / EmuPerPoint) ?? 0;
        Mark(new SKRect(0, 0, Math.Max(size.Width, width), Math.Max(size.Height, height)));
        var top = Place(shape, frame).Top;
        if (top + height > _size.Height + Tolerance && height > size.Height + Tolerance)
        {
            Hint($"the table \"{shape.Name}\" needs {Cm(height)} cm height and runs over the bottom of the slide");
        }
    }

    private static SKPath Rectangle(SKRect area)
    {
        using var builder = new SKPathBuilder();
        builder.AddRect(area);
        return builder.Detach();
    }

    /// <summary>Umgebung einer Form: ihre Seite und die umgebende Gruppe.</summary>
    private sealed record Frame(Sheet Sheet, Layout? Layout)
    {
        public float OriginX { get; init; }

        public float OriginY { get; init; }

        public float ScaleX { get; init; } = 1;

        public float ScaleY { get; init; } = 1;

        public bool FlipX { get; init; }

        public bool FlipY { get; init; }

        /// <summary>Füllung der Gruppe, die ihre Formen übernehmen können.</summary>
        public XElement? Fill { get; init; }

        public int Depth { get; init; }
    }
}

/// <summary>Folie, Layout oder Master mit den Farben, die dort gelten.</summary>
internal sealed record Sheet(string Part, XElement Root, Theme Theme);

/// <summary>Eine Präsentation als PDF.</summary>
/// <param name="Data">Die Datei.</param>
/// <param name="Hints">Was an den Folien auffällt, z. B. Elemente, die sich nicht zeichnen lassen.</param>
/// <param name="Hidden">Ausgeblendete Folien, die im PDF fehlen.</param>
/// <param name="MissingFonts">Schriften, für die eine ähnliche eingesprungen ist.</param>
internal sealed record PdfFile(byte[] Data, IReadOnlyList<(int Slide, string Hint)> Hints, IReadOnlyList<int> Hidden, IReadOnlyList<string> MissingFonts);

/// <summary>Ein Text, der nicht in seine Form passt.</summary>
/// <param name="Shape">Die Form.</param>
/// <param name="Need">Die Höhe, die der Text braucht, in Punkt.</param>
/// <param name="Room">Die Höhe, die er hat, in Punkt.</param>
/// <param name="Grows">Ob der Rahmen mit dem Text wächst.</param>
/// <param name="Broken">Ein Wort, das mitten darin umbricht, und welcher Anteil davon in die Zeile passt.</param>
internal sealed record Tight(Shape Shape, float Need, float Room, bool Grows, (string Word, float Share)? Broken = null);

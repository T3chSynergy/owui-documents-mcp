# Verwendete Bibliotheken und Dateien

Das Programm enthält diese Bibliotheken in unveränderter Form:

| Bibliothek | Lizenz | Urheber |
| --- | --- | --- |
| [ClosedXML](https://github.com/ClosedXML/ClosedXML), [ClosedXML.Parser](https://github.com/ClosedXML/ClosedXML.Parser) | MIT | Jan Havlíček, Francois Botha, Aleksei Pankratev, Manuel de Leon, Amir Ghezelbash |
| [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) | MIT | Microsoft Corporation |
| [ExcelNumberFormat](https://github.com/andersnm/ExcelNumberFormat) | MIT | ExcelNumberFormat developers |
| [Markdig](https://github.com/xoofx/markdig) | BSD-2-Clause | Alexandre Mutel |
| [Mermaider](https://github.com/nullean/mermaider), Sugiyama | MIT | Nullean und andere |
| [MCP C# SDK](https://github.com/modelcontextprotocol/csharp-sdk) | Apache-2.0 | Model Context Protocol a Series of LF Projects, LLC |
| [RBush](https://github.com/viceroypenguin/RBush) | MIT | Turning Code, LLC und andere |
| [SixLabors.Fonts](https://github.com/SixLabors/Fonts) 1.0 | Apache-2.0 | Six Labors |
| [SkiaSharp und HarfBuzzSharp](https://github.com/mono/SkiaSharp) | MIT | Microsoft Corporation |
| [Skia](https://skia.org), [HarfBuzz](https://github.com/harfbuzz/harfbuzz) und weitere Teile von SkiaSharp | BSD-3-Clause, Old MIT und andere, siehe `SkiaSharp-LICENSES.txt` im Programmordner | Google Inc. und andere |
| [Svg.Skia](https://github.com/wieslawsoltes/Svg.Skia) (mit ShimSkiaSharp, Svg.Animation, Svg.Model, Svg.SceneGraph) | MIT | Wiesław Šoltés |
| [Svg.Custom](https://github.com/wieslawsoltes/Svg.Skia), auf Grundlage von [SVG.NET](https://github.com/svg-net/SVG) | MS-PL | Wiesław Šoltés, SVG.NET-Projekt |
| [ExCSS](https://github.com/TylerBrinks/ExCSS) | MIT | Tyler Brinks |
| [YamlDotNet](https://github.com/aaubry/YamlDotNet) | MIT | Antoine Aubry und andere |
| [.NET-Erweiterungen](https://github.com/dotnet) (`Microsoft.Extensions.*`, `System.*`) | MIT | Microsoft Corporation und .NET Foundation |

Die leeren Grunddateien `blank.docx` und `blank.pptx` in `src/OwuiDocumentsMcp/Resources` und die Beispielvorlagen für Word
und PowerPoint bauen auf den Standardvorlagen von [python-docx](https://github.com/python-openxml/python-docx) und
[python-pptx](https://github.com/scanny/python-pptx) auf.

Die Formen in `src/OwuiDocumentsMcp/Resources/shapes.xml` stammen aus der Datei `presetShapeDefinitions.xml` von
[Apache POI](https://poi.apache.org) 5.2.5 (Apache-2.0) und entsprechen dem Standard ECMA-376. Sie sind gekürzt, und in der
Form „pie“ sind zwei vertauschte Seiten berichtigt. Hinweis von Apache POI: „Apache POI, Copyright 2003-2023 The Apache
Software Foundation. This product includes software developed at The Apache Software Foundation
(<https://www.apache.org/>).“

## Docker-Image

Das Docker-Image baut auf dem Image `mcr.microsoft.com/dotnet/aspnet` von Microsoft auf, also auf Ubuntu mit der
.NET-Laufzeit. Das Dockerfile installiert dazu diese Pakete von Ubuntu in unveränderter Form:

| Paket | Inhalt | Lizenz | Urheber |
| --- | --- | --- | --- |
| `fonts-crosextra-carlito` | Schrift Carlito | SIL OFL 1.1 | tyPoland Lukasz Dziedzic |
| `fonts-crosextra-caladea` | Schrift Caladea | SIL OFL 1.1 | The Caladea Project Authors |
| `fonts-liberation` | Schriften Liberation Sans, Serif und Mono | SIL OFL 1.1 | Red Hat, Inc. |
| `fonts-liberation-sans-narrow` | Schrift Liberation Sans Narrow | GPL-2 mit Ausnahme für Schriften | Red Hat, Inc. |
| `fonts-dejavu-core`, `fonts-dejavu-mono` | Schriften DejaVu Sans, Serif und Mono | Bitstream Vera, Teile gemeinfrei | Bitstream, Inc. und andere |
| `libfontconfig1`, `fontconfig-config` | Schriftverwaltung | MIT-ähnlich | Keith Packard und andere |
| `tini` | Startet den Server im Container und reicht Signale weiter | MIT | Thomas Orozco |

Die Lizenztexte dieser Pakete und aller übrigen Teile von Ubuntu stehen im Image unter
`/usr/share/doc/<Paket>/copyright`, die der .NET-Laufzeit (MIT) unter `/usr/share/dotnet`. Die Quelltexte der Pakete
stellt Ubuntu bereit: <https://packages.ubuntu.com>.

## Lizenztexte

### MIT (python-docx, python-pptx und die oben genannten Bibliotheken)

Copyright (c) 2013 Steve Canny, <https://github.com/scanny>, sowie die oben genannten Urheber

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in
all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
THE SOFTWARE.

### BSD-2-Clause (Markdig)

Copyright (c) 2018-2019, Alexandre Mutel. All rights reserved.

Redistribution and use in source and binary forms, with or without modification, are permitted provided that the following
conditions are met:

1. Redistributions of source code must retain the above copyright notice, this list of conditions and the following
   disclaimer.
2. Redistributions in binary form must reproduce the above copyright notice, this list of conditions and the following
   disclaimer in the documentation and/or other materials provided with the distribution.

THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND ANY EXPRESS OR IMPLIED WARRANTIES,
INCLUDING, BUT NOT LIMITED TO, THE IMPLIED WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE
DISCLAIMED. IN NO EVENT SHALL THE COPYRIGHT HOLDER OR CONTRIBUTORS BE LIABLE FOR ANY DIRECT, INDIRECT, INCIDENTAL,
SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES;
LOSS OF USE, DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY, WHETHER IN
CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF THIS
SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.

### MS-PL (Svg.Custom)

This license governs use of the accompanying software. If you use the software, you accept this license. If you do not
accept the license, do not use the software.

1. Definitions

   The terms "reproduce," "reproduction," "derivative works," and "distribution" have the same meaning here as under U.S.
   copyright law. A "contribution" is the original software, or any additions or changes to the software. A "contributor"
   is any person that distributes its contribution under this license. "Licensed patents" are a contributor's patent
   claims that read directly on its contribution.

2. Grant of Rights

   (A) Copyright Grant- Subject to the terms of this license, including the license conditions and limitations in section
   3, each contributor grants you a non-exclusive, worldwide, royalty-free copyright license to reproduce its
   contribution, prepare derivative works of its contribution, and distribute its contribution or any derivative works
   that you create.

   (B) Patent Grant- Subject to the terms of this license, including the license conditions and limitations in section 3,
   each contributor grants you a non-exclusive, worldwide, royalty-free license under its licensed patents to make, have
   made, use, sell, offer for sale, import, and/or otherwise dispose of its contribution in the software or derivative
   works of the contribution in the software.

3. Conditions and Limitations

   (A) No Trademark License- This license does not grant you rights to use any contributors' name, logo, or trademarks.

   (B) If you bring a patent claim against any contributor over patents that you claim are infringed by the software, your
   patent license from such contributor to the software ends automatically.

   (C) If you distribute any portion of the software, you must retain all copyright, patent, trademark, and attribution
   notices that are present in the software.

   (D) If you distribute any portion of the software in source code form, you may do so only under this license by
   including a complete copy of this license with your distribution. If you distribute any portion of the software in
   compiled or object code form, you may only do so under a license that complies with this license.

   (E) The software is licensed "as-is." You bear the risk of using it. The contributors give no express warranties,
   guarantees or conditions. You may have additional consumer rights under your local laws which this license cannot
   change. To the extent permitted under your local laws, the contributors exclude the implied warranties of
   merchantability, fitness for a particular purpose and non-infringement.

### Apache-2.0 (MCP C# SDK, SixLabors.Fonts, Formen aus Apache POI)

Der Text der Lizenz steht unter <https://www.apache.org/licenses/LICENSE-2.0>.

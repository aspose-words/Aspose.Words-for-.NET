// Copyright (c) 2001-2025 Aspose Pty Ltd. All Rights Reserved.
//
// This file is part of Aspose.Words. The source code in this file
// is only intended as a supplement to the documentation, and is provided
// "as is", without warranty of any kind, either expressed or implied.
//////////////////////////////////////////////////////////////////////////

using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Aspose.Words;
using Aspose.Words.Fonts;
using Aspose.Words.Math;
using Aspose.Words.Saving;
using NUnit.Framework;

namespace ApiExamples
{
    [TestFixture]
    public class ExSvgSaveOptions : ApiExampleBase
    {
        [Test]
        public void SaveLikeImage()
        {
            //ExStart
            //ExFor:SvgSaveOptions.FitToViewPort
            //ExFor:SvgSaveOptions.ShowPageBorder
            //ExFor:SvgSaveOptions.TextOutputMode
            //ExFor:SvgTextOutputMode
            //ExSummary:Shows how to mimic the properties of images when converting a .docx document to .svg.
            Document doc = new Document(MyDir + "Document.docx");

            // Configure the SvgSaveOptions object to save with no page borders or selectable text.
            SvgSaveOptions options = new SvgSaveOptions
            {
                FitToViewPort = true,
                ShowPageBorder = false,
                TextOutputMode = SvgTextOutputMode.UsePlacedGlyphs
            };

            doc.Save(ArtifactsDir + "SvgSaveOptions.SaveLikeImage.svg", options);
            //ExEnd
        }

        [Test]
        public void SvgResourceFolder()
        {
            //ExStart
            //ExFor:SvgSaveOptions
            //ExFor:SvgSaveOptions.ExportEmbeddedImages
            //ExFor:SvgSaveOptions.ResourceSavingCallback
            //ExFor:SvgSaveOptions.ResourcesFolder
            //ExFor:SvgSaveOptions.ResourcesFolderAlias
            //ExFor:SvgSaveOptions.SaveFormat
            //ExSummary:Shows how to manipulate and print the URIs of linked resources created while converting a document to .svg.
            Document doc = new Document(MyDir + "Rendering.docx");

            SvgSaveOptions options = new SvgSaveOptions
            {
                SaveFormat = SaveFormat.Svg,
                ExportEmbeddedImages = false,
                ResourcesFolder = ArtifactsDir + "SvgResourceFolder",
                ResourcesFolderAlias = ArtifactsDir + "SvgResourceFolderAlias",
                ShowPageBorder = false,

                ResourceSavingCallback = new ResourceUriPrinter()
            };

            Directory.CreateDirectory(options.ResourcesFolderAlias);

            doc.Save(ArtifactsDir + "SvgSaveOptions.SvgResourceFolder.svg", options);
            //ExEnd
        }

        //ExStart
        //ExFor:SvgSaveOptions
        //ExFor:SvgSaveOptions.ExportEmbeddedImages
        //ExFor:SvgSaveOptions.ResourceSavingCallback
        //ExFor:SvgSaveOptions.ResourcesFolder
        //ExFor:SvgSaveOptions.ResourcesFolderAlias
        //ExFor:SvgSaveOptions.SaveFormat
        //ExSummary:Shows how to manipulate and print the URIs of linked resources created while converting a document to .svg (ResourceUriPrinter).
        /// <summary>
        /// Counts and prints URIs of resources contained by as they are converted to .svg.
        /// </summary>
        private class ResourceUriPrinter : IResourceSavingCallback
        {
            void IResourceSavingCallback.ResourceSaving(ResourceSavingArgs args)
            {
                Console.WriteLine($"Resource #{++mSavedResourceCount} \"{args.ResourceFileName}\"");
                Console.WriteLine("\t" + args.ResourceFileUri);
            }

            private int mSavedResourceCount;
        }
        //ExEnd

        [Test]
        public void SaveOfficeMath()
        {
            //ExStart:SaveOfficeMath
            //GistId:a775441ecb396eea917a2717cb9e8f8f
            //ExFor:NodeRendererBase.Save(String, SvgSaveOptions)
            //ExFor:NodeRendererBase.Save(Stream, SvgSaveOptions)
            //ExSummary:Shows how to pass save options when rendering office math.
            Document doc = new Document(MyDir + "Office math.docx");

            OfficeMath math = (OfficeMath)doc.GetChild(NodeType.OfficeMath, 0, true);

            SvgSaveOptions options = new SvgSaveOptions();
            options.TextOutputMode = SvgTextOutputMode.UsePlacedGlyphs;

            math.GetMathRenderer().Save(ArtifactsDir + "SvgSaveOptions.Output.svg", options);
            
            using (MemoryStream stream = new MemoryStream())
                math.GetMathRenderer().Save(stream, options);
            //ExEnd:SaveOfficeMath
        }

        [Test]
        public void MaxImageResolution()
        {
            //ExStart:MaxImageResolution
            //GistId:6e4482e7434754c31c6f2f6e4bf48bb1
            //ExFor:ShapeBase.SoftEdge
            //ExFor:SoftEdgeFormat.Radius
            //ExFor:SoftEdgeFormat.Remove
            //ExFor:SvgSaveOptions.MaxImageResolution
            //ExSummary:Shows how to set limit for image resolution.
            Document doc = new Document(MyDir + "Rendering.docx");

            SvgSaveOptions saveOptions = new SvgSaveOptions();
            saveOptions.MaxImageResolution = 72;

            doc.Save(ArtifactsDir + "SvgSaveOptions.MaxImageResolution.svg", saveOptions);
            //ExEnd:MaxImageResolution
        }

        [Test]
        public void IdPrefixSvg()
        {
            //ExStart:IdPrefixSvg
            //GistId:f86d49dc0e6781b93e576539a01e6ca2
            //ExFor:SvgSaveOptions.IdPrefix
            //ExSummary:Shows how to add a prefix that is prepended to all generated element IDs (svg).
            Document doc = new Document(MyDir + "Id prefix.docx");

            SvgSaveOptions saveOptions = new SvgSaveOptions();
            saveOptions.IdPrefix = "pfx1_";

            doc.Save(ArtifactsDir + "SvgSaveOptions.IdPrefixSvg.html", saveOptions);
            //ExEnd:IdPrefixSvg
        }

        [Test]
        public void RemoveJavaScriptFromLinksSvg()
        {
            //ExStart:RemoveJavaScriptFromLinksSvg
            //GistId:f86d49dc0e6781b93e576539a01e6ca2
            //ExFor:SvgSaveOptions.RemoveJavaScriptFromLinks
            //ExSummary:Shows how to remove JavaScript from the links (svg).
            Document doc = new Document(MyDir + "JavaScript in HREF.docx");

            SvgSaveOptions saveOptions = new SvgSaveOptions();
            saveOptions.RemoveJavaScriptFromLinks = true;

            doc.Save(ArtifactsDir + "SvgSaveOptions.RemoveJavaScriptFromLinksSvg.html", saveOptions);
            //ExEnd:RemoveJavaScriptFromLinksSvg
        }

        [Test]
        public void UseWebFonts()
        {
            //ExStart:UseWebFonts
            //GistId:9d5c214992b3d914940d54f07c06d166
            //ExFor:SvgTextOutputMode
            //ExFor:SvgSaveOptions.ExportEmbeddedFonts
            //ExFor:SvgSaveOptions.FontFormat
            //ExSummary:Shows how to export SVG text with linked or embedded TrueType web fonts.
            Document doc = new Document();
            doc.FontSettings = new FontSettings();
            doc.FontSettings.SetFontsSources(new FontSourceBase[] { new FileFontSource(FontsDir + "Arvo-Regular.ttf") });

            DocumentBuilder builder = new DocumentBuilder(doc);
            builder.Font.Name = "Arvo";
            builder.Write("Text with a web font.");

            SvgSaveOptions options = new SvgSaveOptions
            {
                TextOutputMode = SvgTextOutputMode.UseWebFonts,
                FontFormat = ExportFontFormat.Ttf,
                ExportEmbeddedFonts = false
            };

            // Save the font as a separate file referenced by the SVG.
            string linkedSvgPath = ArtifactsDir + "SvgSaveOptions.UseWebFonts.Linked.svg";
            doc.Save(linkedSvgPath, options);

            // Embed the font in the SVG as a Base64 data URI.
            string embeddedSvgPath = ArtifactsDir + "SvgSaveOptions.UseWebFonts.Embedded.svg";
            options.ExportEmbeddedFonts = true;
            doc.Save(embeddedSvgPath, options);
            //ExEnd:UseWebFonts

            string linkedSvg = File.ReadAllText(linkedSvgPath);
            string embeddedSvg = File.ReadAllText(embeddedSvgPath);
            Assert.That(linkedSvg, Does.Contain("@font-face"));
            Assert.That(embeddedSvg, Does.Contain("@font-face"));
            
            XNamespace svg = "http://www.w3.org/2000/svg";
            Assert.That(string.Join("",XDocument.Parse(linkedSvg, LoadOptions.PreserveWhitespace).Descendants(svg + "text")
                .Select(text => text.Value)), Does.Contain("Text with a web font."));
            Assert.That(string.Join("",XDocument.Parse(embeddedSvg, LoadOptions.PreserveWhitespace).Descendants(svg + "text")
                .Select(text => text.Value)), Does.Contain("Text with a web font."));

            Regex linkedFontPattern = new Regex(@"url\(['""]?([^'""()]+\.ttf)['""]?\)");
            Match linkedFont = linkedFontPattern.Match(linkedSvg);
            Assert.That(linkedFont.Success, Is.True);
            Assert.That(linkedFontPattern.IsMatch(embeddedSvg), Is.False);
            byte[] linkedFontBytes = File.ReadAllBytes(Path.Combine(ArtifactsDir, linkedFont.Groups[1].Value));

            Regex embeddedFontPattern = new Regex(@"url\(['""]?data:[^;,]+;base64,([A-Za-z0-9+/=]+)['""]?\)");
            Match embeddedFont = embeddedFontPattern.Match(embeddedSvg);
            Assert.That(embeddedFont.Success, Is.True);
            Assert.That(embeddedFontPattern.IsMatch(linkedSvg), Is.False);
            
            byte[] embeddedFontBytes = Convert.FromBase64String(embeddedFont.Groups[1].Value);
            byte[] trueTypeSignature = { 0, 1, 0, 0 };
            Assert.That(linkedFontBytes.Take(4), Is.EqualTo(trueTypeSignature));
            Assert.That(embeddedFontBytes.Take(4), Is.EqualTo(trueTypeSignature));
        }
    }
}

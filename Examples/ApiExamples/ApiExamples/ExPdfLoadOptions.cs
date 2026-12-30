// Copyright (c) 2001-2025 Aspose Pty Ltd. All Rights Reserved.
//
// This file is part of Aspose.Words. The source code in this file
// is only intended as a supplement to the documentation, and is provided
// "as is", without warranty of any kind, either expressed or implied.
//////////////////////////////////////////////////////////////////////////

using Aspose.Words;
using Aspose.Words.Loading;
using NUnit.Framework;

namespace ApiExamples
{
    [TestFixture]
    internal class ExPdfLoadOptions : ApiExampleBase
    {
        [TestCase(true)]
        [TestCase(false)]
        public void SkipPdfImages(bool isSkipPdfImages)
        {
            //ExStart
            //ExFor:PdfLoadOptions
            //ExFor:PdfLoadOptions.SkipPdfImages
            //ExFor:PdfLoadOptions.PageIndex
            //ExFor:PdfLoadOptions.PageCount
            //ExSummary:Shows how to skip images during loading PDF files.
            PdfLoadOptions options = new PdfLoadOptions();
            options.SkipPdfImages = isSkipPdfImages;
            options.PageIndex = 0;
            options.PageCount = 1;

            Document doc = new Document(MyDir + "Images.pdf", options);
            NodeCollection shapeCollection = doc.GetChildNodes(NodeType.Shape, true);

            if (isSkipPdfImages)
                Assert.That(0, Is.EqualTo(shapeCollection.Count));
            else
                Assert.That(0, Is.Not.EqualTo(shapeCollection.Count));
            //ExEnd
        }

        [TestCase(true, OcrLanguage.English)]
        [TestCase(true, OcrLanguage.Auto)]
        [TestCase(false, OcrLanguage.Auto)]
        public void RecognizeScannedPdf(bool useOcr, OcrLanguage language)
        {
            //ExStart:RecognizeScannedPdf
            //GistId:498e18ad150e1dedb4dc504a78c43c8e
            //ExFor:PdfLoadOptions.UseOcr
            //ExFor:PdfLoadOptions.OcrLanguage
            //ExFor:OcrLanguage
            //ExSummary:Shows how to recognize text in an image-only PDF using Aspose.OCR.
            // Install the Aspose.OCR package and apply its license to avoid truncated text.
            // Auto detects the language. Specify English when the language is known.
            PdfLoadOptions options = new PdfLoadOptions
            {
                UseOcr = useOcr,
                OcrLanguage = language
            };

            Document doc = new Document(MyDir + "Scanned text.pdf", options);
            string text = doc.GetText();
            //ExEnd:RecognizeScannedPdf

            // Check a phrase near the start of the scan because trial OCR truncates long text.
            if (useOcr)
            {
                Assert.That(text, Does.Contain("a certain icy pang").IgnoreCase);
                Assert.That(doc.FirstSection.Body.GetText(), Does.Contain("pleasure of your acquaintance").IgnoreCase);
            }
            else
            {
                Assert.That(text, Does.Not.Contain("a certain icy pang").IgnoreCase);
                Assert.That(doc.GetChildNodes(NodeType.Shape, true), Has.Count.EqualTo(1));
            }
        }
    }
}

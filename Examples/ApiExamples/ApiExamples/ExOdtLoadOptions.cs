// Copyright (c) 2001-2026 Aspose Pty Ltd. All Rights Reserved.
//
// This file is part of Aspose.Words. The source code in this file
// is only intended as a supplement to the documentation, and is provided
// "as is", without warranty of any kind, either expressed or implied.
//////////////////////////////////////////////////////////////////////////

using Aspose.Words;
using Aspose.Words.Loading;
using NUnit.Framework;
using System.IO;

namespace ApiExamples
{
    [TestFixture]
    internal class ExOdtLoadOptions : ApiExampleBase
    {
        [TestCase("OpenPGP protected.odt", "OpenPGP protected.asc", "test-password", "PGP encrypted ODT")]
        [TestCase("OpenPGP unprotected.ott", "OpenPGP unprotected.asc", null, "PGP encrypted OTT")]
        public void LoadGpgEncryptedDocument(string fileName, string keyFileName, string keyPassword, string expectedText)
        {
            //ExStart:LoadGpgEncryptedDocument
            //GistId:498e18ad150e1dedb4dc504a78c43c8e
            //ExFor:OdtLoadOptions
            //ExFor:OdtLoadOptions.#ctor
            //ExFor:OdtLoadOptions.PgpPrivateKey
            //ExFor:OdtLoadOptions.PgpPrivateKeyPassword
            //ExSummary:Shows how to open an OpenPGP-encrypted ODT or OTT document.
            // Use the matching ASCII-armored private key. The bundled keys are for testing only.
            OdtLoadOptions options = new OdtLoadOptions();
            options.PgpPrivateKey = File.ReadAllText(MyDir + keyFileName);

            // Only password-protected private keys require a passphrase.
            if (keyPassword != null)
                options.PgpPrivateKeyPassword = keyPassword;

            Document doc = new Document(MyDir + fileName, options);
            string outputPath = ArtifactsDir + Path.GetFileNameWithoutExtension(fileName) + ".docx";
            doc.Save(outputPath);
            //ExEnd:LoadGpgEncryptedDocument

            Assert.That(FileFormatUtil.DetectFileFormat(MyDir + fileName).IsEncrypted, Is.True);
            Assert.That(FileFormatUtil.DetectFileFormat(outputPath).IsEncrypted, Is.False);
            Document converted = new Document(outputPath);
            Assert.That(converted.OriginalLoadFormat, Is.EqualTo(LoadFormat.Docx));
            Assert.That(converted.GetText(), Does.Contain(expectedText));
        }
    }
}
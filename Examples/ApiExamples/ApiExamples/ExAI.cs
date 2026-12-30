// Copyright (c) 2001-2025 Aspose Pty Ltd. All Rights Reserved.
//
// This file is part of Aspose.Words. The source code in this file
// is only intended as a supplement to the documentation, and is provided
// "as is", without warranty of any kind, either expressed or implied.
//////////////////////////////////////////////////////////////////////////

using NUnit.Framework;
using Aspose.Words;
using System;
using System.Threading;
using Aspose.Words.AI;

namespace ApiExamples
{
    [TestFixture]
    public class ExAI : ApiExampleBase
    {
        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void AiSummarize()
        {
            //ExStart:AiSummarize
            //GistId:366eb64fd56dec3c2eaa40410e594182
            //ExFor:GoogleAiModel
            //ExFor:OpenAiModel
            //ExFor:OpenAiModel.WithOrganization(String)
            //ExFor:OpenAiModel.WithProject(String)
            //ExFor:AiModel
            //ExFor:AiModel.Summarize(Document, SummarizeOptions)
            //ExFor:AiModel.Summarize(Document[], SummarizeOptions)
            //ExFor:AiModel.Create(AiModelType)
            //ExFor:AiModel.WithApiKey(String)
            //ExFor:AiModelType
            //ExFor:SummarizeOptions
            //ExFor:SummarizeOptions.#ctor
            //ExFor:SummarizeOptions.SummaryLength
            //ExFor:SummaryLength
            //ExSummary:Shows how to summarize text using OpenAI and Google models.
            Document firstDoc = new Document(MyDir + "Big document.docx");
            Document secondDoc = new Document(MyDir + "Document.docx");

            string apiKey = Environment.GetEnvironmentVariable("API_KEY");
            // Use OpenAI or Google generative language models.
            AiModel model = ((OpenAiModel)AiModel.Create(AiModelType.Gpt4OMini).WithApiKey(apiKey)).WithOrganization("Organization").WithProject("Project");

            SummarizeOptions options = new SummarizeOptions();

            options.SummaryLength = SummaryLength.Short;
            Document oneDocumentSummary = model.Summarize(firstDoc, options);
            oneDocumentSummary.Save(ArtifactsDir + "AI.AiSummarize.One.docx");

            options.SummaryLength = SummaryLength.Long;
            Document multiDocumentSummary = model.Summarize(new Document[] { firstDoc, secondDoc }, options);
            multiDocumentSummary.Save(ArtifactsDir + "AI.AiSummarize.Multi.docx");
            //ExEnd:AiSummarize
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void AiTranslate()
        {
            //ExStart:AiTranslate
            //GistId:695136dbbe4f541a8a0a17b3d3468689
            //ExFor:AiModel.Translate(Document, AI.Language)
            //ExFor:AI.Language
            //ExSummary:Shows how to translate text using Google models.
            Document doc = new Document(MyDir + "Document.docx");

            string apiKey = Environment.GetEnvironmentVariable("API_KEY");
            // Use Google generative language models.
            AiModel model = AiModel.Create(AiModelType.GeminiFlashLatest).WithApiKey(apiKey);

            Document translatedDoc = model.Translate(doc, Language.Arabic);
            translatedDoc.Save(ArtifactsDir + "AI.AiTranslate.docx");
            //ExEnd:AiTranslate
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void AiGrammar()
        {
            //ExStart:AiGrammar
            //GistId:f86d49dc0e6781b93e576539a01e6ca2
            //ExFor:AiModel.CheckGrammar(Document, CheckGrammarOptions)
            //ExFor:CheckGrammarOptions
            //ExSummary:Shows how to check the grammar of a document.
            Document doc = new Document(MyDir + "Big document.docx");

            string apiKey = Environment.GetEnvironmentVariable("API_KEY");
            // Use OpenAI generative language models.
            AiModel model = AiModel.Create(AiModelType.Gpt4OMini).WithApiKey(apiKey);

            CheckGrammarOptions grammarOptions = new CheckGrammarOptions();
            grammarOptions.ImproveStylistics = true;

            Document proofedDoc = model.CheckGrammar(doc, grammarOptions);
            proofedDoc.Save(ArtifactsDir + "AI.AiGrammar.docx");
            //ExEnd:AiGrammar
        }

        //ExStart:SelfHostedModel
        //GistId:67c1d01ce69d189983b497fd497a7768
        //ExFor:OpenAiModel
        //ExFor:AiModel.Url
        //ExSummary:Shows how to use self-hosted AI model based on OpenAiModel.
        [Test, Ignore("This test should be run manually when you are configuring your model")] //ExSkip
        public void SelfHostedModel()
        {
            Document doc = new Document(MyDir + "Big document.docx");

            string apiKey = Environment.GetEnvironmentVariable("API_KEY");
            // Use OpenAI generative language models.
            AiModel model = new CustomAiModel("my-model-24b", "https://my.a.com/").WithApiKey(apiKey);

            Document translatedDoc = model.Translate(doc, Language.Russian);
            translatedDoc.Save(ArtifactsDir + "AI.SelfHostedModel.docx");
        }

        /// <summary>
        /// Custom self-hosted AI model.
        /// </summary>
        internal class CustomAiModel : OpenAiModel
        {
            internal CustomAiModel(string name, string url) : base(name)
            {
                mUrl = url;
            }

            public override string Url
            {
                get { return mUrl; }
            }

            private readonly string mUrl;
        }
        //ExEnd:SelfHostedModel

        [Test]
        public void ChangeDefaultUrl()
        {
            //ExStart:ChangeDefaultUrl
            //GistId:bd7947d9ad5eb092f532604cb15f593b
            //ExFor:AiModel.Url
            //ExSummary:Shows how to change model default url.
            string apiKey = Environment.GetEnvironmentVariable("API_KEY");
            AiModel model = AiModel.Create(AiModelType.Gpt4OMini).WithApiKey(apiKey);
            // Default value "https://api.openai.com/".
            model.Url = "https://my.a.com/";
            //ExEnd:ChangeDefaultUrl

            Assert.That(model.Url, Is.EqualTo("https://my.a.com/"));
        }

        [Test]
        public void ChangeDefaultTimeout()
        {
            //ExStart:ChangeDefaultTimeout
            //GistId:bd7947d9ad5eb092f532604cb15f593b
            //ExFor:AiModel.Timeout
            //ExSummary:Shows how to change model default timeout.
            string apiKey = Environment.GetEnvironmentVariable("API_KEY");
            AiModel model = AiModel.Create(AiModelType.Gpt4OMini).WithApiKey(apiKey);
            // Default value 100000ms.
            model.Timeout = 250000;
            //ExEnd:ChangeDefaultTimeout

            Assert.That(model.Timeout, Is.EqualTo(250000));
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void Gemini()
        {
            //ExStart:Gemini
            //GistId:0da8468118377c4860b28603bc95ffe6
            //ExFor:GoogleAiModel
            //ExFor:GoogleAiModel.#ctor(String)
            //ExFor:GoogleAiModel.#ctor(String, String)
            //ExSummary:Shows how to use google AI model.
            string apiKey = Environment.GetEnvironmentVariable("API_KEY");
            GoogleAiModel model = new GoogleAiModel("gemini-flash-latest", apiKey);

            Document doc = new Document(MyDir + "Big document.docx");
            SummarizeOptions summarizeOptions = new SummarizeOptions() { SummaryLength = SummaryLength.VeryShort };
            Document summary = model.Summarize(doc, summarizeOptions);
            //ExEnd:Gemini
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void OpenAiModelConstructor()
        {
            //ExStart:OpenAiModelConstructor
            //GistId:8c640b84550c83678329a9a92f10bcdd
            //ExFor:OpenAiModel.#ctor(String,String)
            //ExSummary:Shows how to create an OpenAI model instance directly using an API key and model name.
            string apiKey = Environment.GetEnvironmentVariable("API_KEY");
            // Create an OpenAI model instance using the constructor with model name and API key.
            OpenAiModel model = new OpenAiModel("gpt-4o-mini", apiKey);

            Document doc = new Document(MyDir + "Big document.docx");
            // Summarize the document using the OpenAI model with short summary length.
            SummarizeOptions summarizeOptions = new SummarizeOptions() { SummaryLength = SummaryLength.VeryShort };
            Document summary = model.Summarize(doc, summarizeOptions);

            summary.Save(ArtifactsDir + "OpenAiModel.OpenAiModelConstructor.docx");
            //ExEnd:OpenAiModelConstructor

            // Verify the summary was generated (non-empty content).
            Assert.That(summary.GetText().Trim().Length, Is.GreaterThan(0));
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void AsposeLlmSummarize()
        {
            //ExStart:AsposeLlmSummarize
            //GistId:13ac22ab31bbd694d29ab4db2a496206
            //ExFor:AsposeLlmModel.#ctor(String)
            //ExFor:AsposeLlmModel.Summarize(Document, SummarizeOptions)
            //ExFor:AsposeLlmModel.Summarize(Document[], SummarizeOptions)
            //ExFor:AsposeLlmModel.Dispose
            //ExSummary:Shows how to summarize documents with a local model, so the content never leaves the machine.
            // Aspose.LLM is a separate package with its own license, for example:
            // new Aspose.LLM.License().SetLicense("Aspose.Total.lic");
            Document firstDoc = new Document(MyDir + "Big document.docx");
            Document secondDoc = new Document(MyDir + "Document.docx");

            // Disposing the model releases the local model and its native resources.
            using (AsposeLlmModel model = new AsposeLlmModel("Qwen25_3BPresetCpu"))
            {
                SummarizeOptions summarizeOptions = new SummarizeOptions();
                
                summarizeOptions.SummaryLength = SummaryLength.Short;
                Document summary = model.Summarize(firstDoc, summarizeOptions);
                summary.Save(ArtifactsDir + "AI.AsposeLlmSummarize.One.docx");

                summarizeOptions.SummaryLength = SummaryLength.Medium;
                Document combinedSummary = model.Summarize(new Document[] { firstDoc, secondDoc }, summarizeOptions);
                combinedSummary.Save(ArtifactsDir + "AI.AsposeLlmSummarize.Multiple.docx");
            }
            //ExEnd:AsposeLlmSummarize
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void AsposeLlmTranslate()
        {
            //ExStart:AsposeLlmTranslate
            //GistId:13ac22ab31bbd694d29ab4db2a496206
            //ExFor:AsposeLlmModel.Translate(Document, AI.Language)
            //ExSummary:Shows how to translate a document with a local model.
            Document doc = new Document(MyDir + "Document.docx");

            using (AsposeLlmModel model = new AsposeLlmModel("Qwen25_3BPresetCpu"))
            {
                Document translatedDoc = model.Translate(doc, Language.German);
                translatedDoc.Save(ArtifactsDir + "AI.AsposeLlmTranslate.docx");
            }
            //ExEnd:AsposeLlmTranslate
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void AnthropicAiModelConstructor()
        {
            //ExStart:AnthropicAiModelConstructor
            //GistId:498e18ad150e1dedb4dc504a78c43c8e
            //ExFor:AnthropicAiModel
            //ExFor:AnthropicAiModel.#ctor(String,String)
            //ExFor:AnthropicAiModel.#ctor(String)
            //ExFor:AiModel.WithApiKey(String)
            //ExSummary:Shows how to create an Anthropic model by name without a predefined AiModelType.
            string modelName = "claude-3-7-sonnet-latest";
            string apiKey = Environment.GetEnvironmentVariable("ANTHROPIC_API_KEY") ?? "example-api-key";

            // Supply the key when creating the model or configure it later.
            AiModel model = new AnthropicAiModel(modelName, apiKey);
            AiModel alternative = new AnthropicAiModel(modelName).WithApiKey(apiKey);
            //ExEnd:AnthropicAiModelConstructor

            Assert.That(model, Is.TypeOf<AnthropicAiModel>());
            Assert.That(alternative, Is.TypeOf<AnthropicAiModel>());
            Assert.That(model.Url, Is.EqualTo("https://api.anthropic.com/"));
            Assert.That(alternative.Url, Is.EqualTo(model.Url));
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void CheckGrammarAndReportUsage()
        {
            //ExStart:CheckGrammarAndReportUsage
            //GistId:498e18ad150e1dedb4dc504a78c43c8e
            //ExFor:AiModel.CheckGrammarWithResult(Document,CheckGrammarOptions)
            //ExFor:AiModel.Temperature
            //ExFor:AiModel.MaxTokens
            //ExFor:CheckGrammarOptions.CheckPunctuation
            //ExFor:CheckGrammarResult
            //ExFor:CheckGrammarResult.Document
            //ExFor:CheckGrammarResult.Usage
            //ExFor:AiUsage
            //ExFor:AiUsage.PromptTokens
            //ExFor:AiUsage.CompletionTokens
            //ExFor:AiUsage.TotalTokens
            //ExSummary:Shows how to proofread text and report the tokens used by the operation.
            Document doc = new Document();
            new DocumentBuilder(doc).Write("She go to school every day");

            AiModel model = AiModel.Create(AiModelType.Gpt4OMini)
                .WithApiKey(Environment.GetEnvironmentVariable("OPENAI_API_KEY"));
            model.Url = Environment.GetEnvironmentVariable("OPENAI_BASE_URL") ?? model.Url;
            model.Temperature = 0;
            model.MaxTokens = 500;

            // Set CheckPunctuation to false to preserve the original punctuation.
            CheckGrammarOptions options = new CheckGrammarOptions
            {
                CheckPunctuation = true,
                ImproveStylistics = false,
                PreserveFormatting = false
            };

            CheckGrammarResult result = model.CheckGrammarWithResult(doc, options);
            result.Document.Save(ArtifactsDir + "AI.CheckGrammarAndReportUsage.docx");

            AiUsage usage = result.Usage;
            Console.WriteLine($"Prompt: {usage.PromptTokens}, completion: {usage.CompletionTokens}, total: {usage.TotalTokens}");
            //ExEnd:CheckGrammarAndReportUsage

            Assert.That(result.Document.GetText(), Does.Contain("goes to school every day."));
            Assert.That(usage.PromptTokens, Is.Positive);
            Assert.That(usage.CompletionTokens, Is.Positive);
            Assert.That(usage.TotalTokens, Is.EqualTo(usage.PromptTokens + usage.CompletionTokens));
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void CancelGrammarCheck()
        {
            //ExStart:CancelGrammarCheck
            //GistId:498e18ad150e1dedb4dc504a78c43c8e
            //ExFor:AiModel.CheckGrammarWithResult(Document,CheckGrammarOptions,CancellationToken)
            //ExSummary:Shows how to cancel a grammar check before sending a request.
            Document doc = new Document();
            new DocumentBuilder(doc).Write("She go to school.");
            AiModel model = AiModel.Create(AiModelType.Gpt4OMini);

            bool canceled = false;
            using (CancellationTokenSource source = new CancellationTokenSource())
            {
                // Simulate a user canceling before the check starts.
                source.Cancel();
                try
                {
                    model.CheckGrammarWithResult(doc, new CheckGrammarOptions(), source.Token);
                }
                catch (OperationCanceledException)
                {
                    canceled = true;
                    Console.WriteLine("Grammar check canceled.");
                }
            }
            //ExEnd:CancelGrammarCheck

            Assert.That(canceled, Is.True);
        }

        [Test, Explicit("This test should be run manually to manage API requests amount")]
        public void HandleGrammarCheckError()
        {
            //ExStart:HandleGrammarCheckError
            //GistId:498e18ad150e1dedb4dc504a78c43c8e
            //ExFor:AiException
            //ExFor:AiException.ErrorType
            //ExFor:AiException.HttpStatusCode
            //ExFor:AiException.ProviderErrorCode
            //ExFor:AiException.ProviderMessage
            //ExFor:AiErrorType
            //ExSummary:Shows how to handle grammar check failures without parsing provider messages.
            Document doc = new Document();
            new DocumentBuilder(doc).Write("She go to school.");
            AiModel model = AiModel.Create(AiModelType.Gpt4OMini).WithApiKey("invalid-key");
            model.Url = Environment.GetEnvironmentVariable("OPENAI_BASE_URL") ?? model.Url;

            AiException failure = null;
            try
            {
                model.CheckGrammarWithResult(doc);
            }
            catch (AiException error)
            {
                failure = error;
                Console.WriteLine($"HTTP {error.HttpStatusCode}, {error.ProviderErrorCode}: {error.ProviderMessage}");
                switch (error.ErrorType)
                {
                    case AiErrorType.ApiKeyNotProvided:
                    case AiErrorType.InvalidApiKey:
                        Console.WriteLine("Check the configured API key.");
                        break;
                    case AiErrorType.InvalidEndpoint:
                    case AiErrorType.ModelNotFound:
                    case AiErrorType.UnsupportedRegion:
                        Console.WriteLine("Verify the endpoint and model availability in your region.");
                        break;
                    case AiErrorType.RequestTooLarge:
                        Console.WriteLine("Split the document into smaller sections.");
                        break;
                    case AiErrorType.RateLimit:
                    case AiErrorType.ProviderUnavailable:
                    case AiErrorType.Timeout:
                        Console.WriteLine("Try again later.");
                        break;
                    default:
                        throw;
                }
            }
            //ExEnd:HandleGrammarCheckError

            Assert.That(failure, Is.Not.Null);
            Assert.That(failure.ErrorType, Is.EqualTo(AiErrorType.InvalidApiKey));
            Assert.That(failure.HttpStatusCode, Is.EqualTo(401));
            Assert.That(failure.ProviderMessage, Is.Not.Null.And.Not.Empty);
        }
    }
}

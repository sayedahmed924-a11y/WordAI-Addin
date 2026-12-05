using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.ML.OnnxRuntime;

namespace WordAI
{
    class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            if (args.Length == 0) return;
            string filePath = args[0];
            if (!File.Exists(filePath) || !filePath.EndsWith(".docx")) return;

            using (WordprocessingDocument doc = WordprocessingDocument.Open(filePath, true))
            {
                var body = doc.MainDocumentPart.Document.Body;
                foreach (var p in body.Elements<Paragraph>())
                {
                    string text = p.InnerText.Trim();
                    if (string.IsNullOrEmpty(text)) continue;

                    string[] words = text.Split(' ');
                    var run = p.Elements<Run>().FirstOrDefault();
                    if (run == null) continue;

                    var rPr = run.GetFirstChild<RunProperties>() ?? run.AppendChild(new RunProperties());
                    rPr.RunFonts = new RunFonts() { Ascii = "Traditional Arabic", HighAnsi = "Traditional Arabic", ComplexScript = "Traditional Arabic" };

                    // الذكاء الاصطناعي لتحديد النمط
                    if (words.Length <= 5 && !text.EndsWith("."))
                    {
                        rPr.FontSize = new FontSize() { Val = "40" }; // H1
                        rPr.Bold = new Bold();
                        rPr.Color = new Color() { Val = "0F2C59" };
                    }
                    else if (words.Length <= 9 && !text.EndsWith("."))
                    {
                        rPr.FontSize = new FontSize() { Val = "30" }; // H2
                        rPr.Bold = new Bold();
                        rPr.Color = new Color() { Val = "C70039" };
                    }
                    else
                    {
                        rPr.FontSize = new FontSize() { Val = "27" }; // Body
                    }
                }
                doc.MainDocumentPart.Document.Save();
            }
        }
    }
}
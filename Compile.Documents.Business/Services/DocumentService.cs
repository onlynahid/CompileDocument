using Compile.Documents.Business.Services;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using static Compile.Documents.Business.Dtos.GeneratePdfRequestDto;
namespace WordDoc.Business.Services
{
    public class DocumentService : IDocumentService
    {
        // =====================================================================
        // PLACEHOLDER TAPMA (dəyişməyib)
        // =====================================================================
        public TemplateInfoDto ExtractPlaceholders(byte[] docxBytes)
        {
            var placeholders = new HashSet<string>();
            using var stream = new MemoryStream(docxBytes);
            using var doc = WordprocessingDocument.Open(stream, false);
            var body = doc.MainDocumentPart?.Document?.Body;
            if (body == null) return new TemplateInfoDto();

            foreach (var para in body.Descendants<Paragraph>())
            {
                var fullText = string.Concat(
                    para.Descendants<Run>()
                        .SelectMany(r => r.Descendants<Text>())
                        .Select(t => t.Text));

                var matches = Regex.Matches(fullText, @"<([^<>]+)>");
                foreach (Match m in matches)
                    placeholders.Add(m.Groups[1].Value);
            }

            return new TemplateInfoDto { Placeholders = placeholders.ToList() };
        }

        // =====================================================================
        // ƏSAS METOD — indi Aspose Cloud əvəzinə lokal LibreOffice çağırır
        // =====================================================================
        public byte[] FillAndConvertToPdf(byte[] docxBytes, Dictionary<string, string> fields)
        {
            var filledDocx = FillTemplate(docxBytes, fields);
            return ConvertToPdfViaLibreOffice(filledDocx);
        }

        public List<string> DebugExtractRawXml(byte[] docxBytes)
        {
            var result = new List<string>();
            using var stream = new MemoryStream(docxBytes);
            using var doc = WordprocessingDocument.Open(stream, false);
            var body = doc.MainDocumentPart?.Document?.Body;
            if (body == null) return result;

            foreach (var para in body.Descendants<Paragraph>())
            {
                var runs = para.Descendants<Run>().ToList();
                if (!runs.Any()) continue;

                var combined = string.Concat(
                    runs.Select(r => string.Concat(
                        r.Descendants<Text>().Select(t => t.Text))));

                if (combined.Contains("<"))
                    result.Add($"PARAGRAPH: [{combined}]");

                foreach (var run in runs)
                {
                    var runText = string.Concat(run.Descendants<Text>().Select(t => t.Text));
                    if (!string.IsNullOrEmpty(runText))
                        result.Add($"  RUN: [{runText}]");
                }
            }

            return result;
        }

        // =====================================================================
        // LOKAL KONVERTASİYA — LibreOffice headless ilə (Aspose Cloud-un əvəzi)
        // =====================================================================
        // ÖN ŞƏRT: Serverdə LibreOffice quraşdırılmalıdır.
        //   Windows : https://www.libreoffice.org/download/  (quraşdırdıqdan sonra
        //              "soffice.exe" adətən "C:\Program Files\LibreOffice\program\" qovluğunda olur)
        //   Linux   : sudo apt-get install -y libreoffice
        //   Docker  : FROM mcr.microsoft.com/dotnet/aspnet:8.0
        //             RUN apt-get update && apt-get install -y libreoffice
        //
        // Mümkün olarsa, _sofficePath-i appsettings.json-dan oxutmaq daha düzgün olar.
        private static readonly string _sofficePath = GetSofficePath();

        private static string GetSofficePath()
        {
            // Mühit dəyişənindən oxumağa cəhd et, yoxdursa default yol istifadə et
            var envPath = Environment.GetEnvironmentVariable("LIBREOFFICE_PATH");
            if (!string.IsNullOrWhiteSpace(envPath)) return envPath;

            if (OperatingSystem.IsWindows())
                return @"C:\Program Files\LibreOffice\program\soffice.exe";

            return "/usr/bin/soffice"; // Linux/Docker üçün standart yol
        }

        private static byte[] ConvertToPdfViaLibreOffice(byte[] docxBytes)
        {
            // Hər çağırış üçün unikal müvəqqəti qovluq yaradılır ki,
            // paralel sorğular bir-birinə mane olmasın
            var tempDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);

            var inputPath = Path.Combine(tempDir, "input.docx");
            var outputPath = Path.Combine(tempDir, "input.pdf");

            try
            {
                File.WriteAllBytes(inputPath, docxBytes);

                var psi = new ProcessStartInfo
                {
                    FileName = _sofficePath,
                    Arguments = $"--headless --norestore --convert-to pdf --outdir \"{tempDir}\" \"{inputPath}\"",
                    UseShellExecute = false,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    CreateNoWindow = true
                };

                using var process = Process.Start(psi)
                    ?? throw new Exception("LibreOffice prosesi başladıla bilmədi (soffice tapılmadı).");

                // Konvertasiya adətən bir neçə saniyə çəkir, amma böyük faylar üçün
                // timeout-u artırmaq lazım ola bilər
                var finished = process.WaitForExit(60_000); // 60 saniyə timeout

                if (!finished)
                {
                    process.Kill(entireProcessTree: true);
                    throw new Exception("LibreOffice konvertasiyası 60 saniyədə tamamlanmadı (timeout).");
                }

                var stdErr = process.StandardError.ReadToEnd();

                if (process.ExitCode != 0 || !File.Exists(outputPath))
                    throw new Exception($"LibreOffice konvertasiya xətası (exit code {process.ExitCode}): {stdErr}");

                return File.ReadAllBytes(outputPath);
            }
            finally
            {
                // Müvəqqəti faylları təmizlə
                try { Directory.Delete(tempDir, recursive: true); } catch { /* ignore cleanup errors */ }
            }
        }

        // =====================================================================
        // TEMPLATE DOLDURMA (dəyişməyib)
        // =====================================================================
        private static byte[] FillTemplate(byte[] docxBytes, Dictionary<string, string> fields)
        {
            using var outputStream = new MemoryStream();
            using (var inputStream = new MemoryStream(docxBytes))
                inputStream.CopyTo(outputStream);
            outputStream.Position = 0;

            using (var doc = WordprocessingDocument.Open(outputStream, true))
            {
                var mainPart = doc.MainDocumentPart;
                if (mainPart == null) return docxBytes;

                // Body
                if (mainPart.Document?.Body != null)
                    NormalizeAndReplace(mainPart.Document.Body, fields);

                // Headers
                foreach (var header in mainPart.HeaderParts)
                    if (header.Header != null)
                        NormalizeAndReplace(header.Header, fields);

                // Footers
                foreach (var footer in mainPart.FooterParts)
                    if (footer.Footer != null)
                        NormalizeAndReplace(footer.Footer, fields);

                mainPart.Document.Save();
            }

            return outputStream.ToArray();
        }

        private static void NormalizeAndReplace(OpenXmlElement body, Dictionary<string, string> fields)
        {
            foreach (var para in body.Descendants<Paragraph>().ToList())
            {
                // Flatten all runs and their texts, tracking run and text indices
                var runs = para.Elements<Run>().ToList();
                var runTextList = new List<(Run run, Text text, int runIdx, int textIdx, int absStart, int absEnd)>();
                int absPos = 0;
                for (int i = 0; i < runs.Count; i++)
                {
                    var texts = runs[i].Elements<Text>().ToList();
                    for (int j = 0; j < texts.Count; j++)
                    {
                        var t = texts[j];
                        int start = absPos;
                        int len = t.Text?.Length ?? 0;
                        runTextList.Add((runs[i], t, i, j, start, start + len));
                        absPos += len;
                    }
                }
                var fullText = string.Concat(runTextList.Select(rt => rt.text.Text));

                // Find all placeholders in the full text
                var matches = Regex.Matches(fullText, @"<([^<>]+)>");
                if (matches.Count == 0) continue;

                // Build a map of replacement ranges
                var replaceRanges = new List<(int start, int length, string replacement)>();
                foreach (Match m in matches)
                {
                    var key = m.Groups[1].Value.Trim();
                    if (fields.TryGetValue(key, out var val))
                        replaceRanges.Add((m.Index, m.Length, val));
                }
                if (replaceRanges.Count == 0) continue;

                // Create a char array for the new text, and a map for which run each char belongs to
                char[] newText = fullText.ToCharArray();
                int[] runMap = new int[newText.Length];
                int pos = 0;
                foreach (var rt in runTextList)
                {
                    for (int i = rt.absStart; i < rt.absEnd; i++)
                        runMap[i] = rt.runIdx;
                }

                // Apply replacements from end to start to avoid shifting indices
                foreach (var (start, length, replacement) in replaceRanges.OrderByDescending(r => r.start))
                {
                    // Remove the placeholder chars
                    var before = newText.Take(start).ToArray();
                    var after = newText.Skip(start + length).ToArray();
                    newText = before.Concat(replacement).Concat(after).ToArray();

                    // Update runMap accordingly
                    var beforeMap = runMap.Take(start).ToArray();
                    var afterMap = runMap.Skip(start + length).ToArray();
                    int runIdx = runMap[start]; // Use the run where the placeholder started
                    var replMap = Enumerable.Repeat(runIdx, replacement.Length).ToArray();
                    runMap = beforeMap.Concat(replMap).Concat(afterMap).ToArray();
                }

                // Now, rebuild runs: for each contiguous region with the same runIdx, create a run with original formatting
                para.RemoveAllChildren<Run>();
                int idx = 0;
                while (idx < newText.Length)
                {
                    int runIdx = runMap[idx];
                    int end = idx;
                    while (end < newText.Length && runMap[end] == runIdx) end++;
                    string txt = new string(newText, idx, end - idx);

                    // Clone formatting from the original run
                    var origRun = runs[runIdx];
                    var newRun = (Run)origRun.CloneNode(false); // clone formatting, not children
                    newRun.RemoveAllChildren<Text>();
                    newRun.AppendChild(new Text(txt) { Space = SpaceProcessingModeValues.Preserve });
                    para.AppendChild(newRun);

                    idx = end;
                }
            }

            // Recursively process tables
            foreach (var table in body.Descendants<Table>())
            {
                foreach (var cell in table.Descendants<TableCell>())
                {
                    NormalizeAndReplace(cell, fields);
                }
            }
        }
    }
}
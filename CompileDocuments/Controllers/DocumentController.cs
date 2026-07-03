using Compile.Documents.Business.Dtos;
using Compile.Documents.Business.Services;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
namespace CompileDocuments.Controllers
{
    [Route("api/[controller]")]
    [ApiController]
    public class DocumentController : ControllerBase
    {
        private readonly IDocumentService _documentService;

        public DocumentController(IDocumentService documentService)
        {
            _documentService = documentService;
        }

        /// <summary>Word şablonunu yükləyin (.docx) — placeholder-lər &lt;FieldName&gt; formatında olmalıdır</summary>
        [HttpPost("upload-template")]
        public async Task<IActionResult> UploadTemplate(IFormFile file)
        {
            if (file == null || file.Length == 0)
                return BadRequest("Fayl seçilməyib.");

            if (!file.FileName.EndsWith(".docx"))
                return BadRequest("Yalnız .docx formatı qəbul edilir.");

            using var ms = new MemoryStream();
            await file.CopyToAsync(ms);
            var result = _documentService.ExtractPlaceholders(ms.ToArray());
            return Ok(result);
        }

        /// <summary>Şablonu doldurun və PDF kimi qaytarın</summary>
        /// <summary>Şablonu doldurun və PDF kimi qaytarın</summary>
        [HttpPost("generate-pdf")]
        public async Task<IActionResult> GeneratePdf(
            IFormFile template,
            [FromQuery] string? fields)
        {
            if (template == null || template.Length == 0)
                return BadRequest("Şablon faylı seçilməyib.");

            if (string.IsNullOrWhiteSpace(fields))
                return BadRequest("Fields göndərilməlidir.");

            Dictionary<string, string>? parsedFields;
            try
            {
                parsedFields = System.Text.Json.JsonSerializer
                    .Deserialize<Dictionary<string, string>>(fields);
            }
            catch
            {
                return BadRequest("Fields düzgün JSON formatında deyil.");
            }

            if (parsedFields == null || parsedFields.Count == 0)
                return BadRequest("Fields boşdur.");

            using var ms = new MemoryStream();
            await template.CopyToAsync(ms);

            var pdfBytes = _documentService.FillAndConvertToPdf(ms.ToArray(), parsedFields);
            return File(pdfBytes, "application/pdf", "sened.pdf");
        }

        [HttpPost("debug-fill")]
        public async Task<IActionResult> DebugFill(
    IFormFile template,
    [FromForm] string fieldsJson)
        {
            using var ms = new MemoryStream();
            await template.CopyToAsync(ms);
            var docxBytes = ms.ToArray();

            // 1. Placeholder-ləri tap
            var placeholders = _documentService.ExtractPlaceholders(docxBytes);

            // 2. Fields-i parse et
            Dictionary<string, string> fields;
            try
            {
                fields = System.Text.Json.JsonSerializer
                    .Deserialize<Dictionary<string, string>>(fieldsJson)
                    ?? new Dictionary<string, string>();
            }
            catch (Exception ex)
            {
                return BadRequest($"JSON parse xətası: {ex.Message}");
            }

            // 3. Hansı key-lər uyğun gəlir, hansılar gəlmir
            var matched = placeholders.Placeholders
                .Where(p => fields.ContainsKey(p)).ToList();
            var notMatched = placeholders.Placeholders
                .Where(p => !fields.ContainsKey(p)).ToList();

            return Ok(new
            {
                foundPlaceholders = placeholders.Placeholders,
                receivedFields = fields.Keys.ToList(),
                matched,
                notMatched,
                message = notMatched.Any()
                    ? $"BU KEY-LƏR UYĞUN GƏLMİR: {string.Join(", ", notMatched)}"
                    : "Bütün placeholder-lər uyğundur ✅"
            });
        }
        [HttpPost("debug-xml")]
        public async Task<IActionResult> DebugXml(IFormFile template)
        {
            using var ms = new MemoryStream();
            await template.CopyToAsync(ms);
            var result = _documentService.DebugExtractRawXml(ms.ToArray());
            return Ok(result);
        }
        [HttpPost("debug-raw")]
        public IActionResult DebugRaw()
        {
            return Ok(new
            {
                formCount = Request.Form.Count,
                formKeys = Request.Form.Keys.ToList(),
                formValues = Request.Form.ToDictionary(x => x.Key, x => x.Value.ToString()),
                filesCount = Request.Form.Files.Count,
                filesNames = Request.Form.Files.Select(f => f.Name).ToList(),
                contentType = Request.ContentType
            });
        }
    }
}
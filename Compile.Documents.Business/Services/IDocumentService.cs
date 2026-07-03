using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using static Compile.Documents.Business.Dtos.GeneratePdfRequestDto;

namespace Compile.Documents.Business.Services
{
    public interface IDocumentService
    {
        /// <summary>Word faylından &lt;PlaceHolder&gt; formatında sahələri çıxarır</summary>
        TemplateInfoDto ExtractPlaceholders(byte[] docxBytes);

        /// <summary>Sahələri doldurub PDF qaytarır</summary>
        byte[] FillAndConvertToPdf(byte[] docxBytes, Dictionary<string, string> fields);
        List<string> DebugExtractRawXml(byte[] docxBytes);
    }
}

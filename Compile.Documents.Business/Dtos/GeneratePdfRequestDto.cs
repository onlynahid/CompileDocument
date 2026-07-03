using Microsoft.AspNetCore.Http;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Compile.Documents.Business.Dtos
{
    public class GeneratePdfRequestDto
    {
         /// <summary>Word şablon faylı (.docx)</summary>
            public IFormFile Template { get; set; } = null!;
        /// <summary>
        /// Sahə-dəyər cütləri JSON formatında.
        /// Nümunə: {"Direktor_Ad_Soyad":"Əli Həsənov","Tarix":"24.06.2025"}
        /// </summary>
        public string Fields { get; set; } = string.Empty;


        public class TemplateInfoDto
        {
            /// <summary>Şablonda tapılan placeholder-lərin siyahısı</summary>
            public List<string> Placeholders { get; set; } = new();
        }
    }
}

using System.ComponentModel.DataAnnotations;

namespace CARGO.Models
{
    public class FormData
    {
        [Required(ErrorMessage = "Обозначение обязательно.")]
        public string? Denomination { get; set; }

        [Required(ErrorMessage = "Сумма денег обязательно.")]
        public string? Value { get; set; }
        public int? invoice { get; set; }
    }
}

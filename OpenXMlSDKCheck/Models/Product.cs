using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;
using OpenXMlSDKCheck.Attributes;

namespace OpenXMlSDKCheck.Models
{
    [Table("Products")]
    public class Product
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        [ExcelColumn("ID", 0, IncludeInImport = false)]
        public int Id { get; set; }

        [Required]
        [StringLength(200)]
        [ExcelColumn("Product Name", 1)]
        public string Name { get; set; }

        [StringLength(500)]
        [ExcelColumn("Description", 2)]
        public string Description { get; set; }

        [Column(TypeName = "decimal")]
        [ExcelColumn("Price", 3, Format = "C")]
        public decimal Price { get; set; }

        [ExcelColumn("Quantity", 4)]
        public int Quantity { get; set; }

        [StringLength(100)]
        [ExcelColumn("Category", 5)]
        public string Category { get; set; }
    }
}
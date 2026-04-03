using System;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Mvc;
using OpenXMlSDKCheck.Data;
using OpenXMlSDKCheck.Models;
using OpenXMlSDKCheck.Services.Generic;

namespace OpenXMlSDKCheck.Controllers
{
    /// <summary>
    /// Enterprise-ready dynamic import/export controller.
    /// Uses generic services with zero hardcoded columns - fully driven by [ExcelColumn] attributes.
    /// Automatically adapts to any entity type without code changes.
    /// </summary>
    public class DynamicImportExportController : Controller
    {
        private readonly GenericExcelService<Product> _excelService = new GenericExcelService<Product>();
        private readonly GenericCsvService<Product> _csvService = new GenericCsvService<Product>();

        public ActionResult Index()
        {
            using (var db = new AppDbContext())
            {
                var products = db.Products.ToList();
                ViewBag.ProductCount = products.Count;
                return View(products);
            }
        }

        [HttpPost]
        public ActionResult Import(HttpPostedFileBase file)
        {
            if (file == null || file.ContentLength == 0)
            {
                TempData["Error"] = "Please select a file to import.";
                return RedirectToAction("Index");
            }

            try
            {
                var extension = Path.GetExtension(file.FileName).ToLowerInvariant();
                System.Collections.Generic.List<Product> products;

                if (extension == ".xlsx")
                {
                    products = _excelService.ImportFromXlsx(file.InputStream);
                }
                else if (extension == ".xls")
                {
                    products = _excelService.ImportFromXls(file.InputStream);
                }
                else if (extension == ".csv")
                {
                    products = _csvService.ImportFromCsv(file.InputStream);
                }
                else
                {
                    throw new NotSupportedException(string.Format("File format '{0}' is not supported.", extension));
                }

                if (products.Any())
                {
                    using (var db = new AppDbContext())
                    {
                        db.Products.AddRange(products);
                        db.SaveChanges();
                    }
                }

                TempData["Success"] = string.Format("Successfully imported {0} products from {1} using dynamic mapping.", products.Count, file.FileName);
            }
            catch (Exception ex)
            {
                TempData["Error"] = string.Format("Import failed: {0}", ex.Message);
            }

            return RedirectToAction("Index");
        }

        public ActionResult Export(string format)
        {
            using (var db = new AppDbContext())
            {
                var products = db.Products.ToList();
                var formatLower = format.ToLowerInvariant();

                if (formatLower == "xlsx")
                {
                    return File(_excelService.ExportToXlsx(products),
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        "Products_Dynamic.xlsx");
                }
                else if (formatLower == "xls")
                {
                    return File(_excelService.ExportToXls(products),
                        "application/vnd.ms-excel",
                        "Products_Dynamic.xls");
                }
                else if (formatLower == "csv")
                {
                    return File(_csvService.ExportToCsv(products),
                        "text/csv",
                        "Products_Dynamic.csv");
                }
                else
                {
                    throw new NotSupportedException(string.Format("Export format '{0}' is not supported.", format));
                }
            }
        }

        [HttpPost]
        public ActionResult ClearAll()
        {
            using (var db = new AppDbContext())
            {
                db.Database.ExecuteSqlCommand("DELETE FROM Products");
            }
            TempData["Success"] = "All products cleared.";
            return RedirectToAction("Index");
        }

        [HttpPost]
        public ActionResult SeedSampleData()
        {
            var sampleProducts = Enumerable.Range(1, 100).Select(i => new Product
            {
                Name = $"Product {i}",
                Description = $"Description for product {i}",
                Price = Math.Round((decimal)(10.0 + i * 1.5), 2),
                Quantity = i * 5,
                Category = $"Category {(i % 5) + 1}"
            }).ToList();

            using (var db = new AppDbContext())
            {
                db.Products.AddRange(sampleProducts);
                db.SaveChanges();
            }

            TempData["Success"] = "Seeded 100 sample products using dynamic service.";
            return RedirectToAction("Index");
        }
    }
}

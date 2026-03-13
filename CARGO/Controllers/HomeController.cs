using System;
using System.IO;
using System.Web;
using CARGO.Models;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Http;
using System.Xml.Linq;
using System.Linq;
using OfficeOpenXml;
using System.Collections.Generic;
using Microsoft.EntityFrameworkCore;
using System.Diagnostics;

namespace CARGO.Controllers
{
    public class HomeController : Controller
    {
        private readonly IWebHostEnvironment _webHostEnvironment;

        private readonly Product_context db;

        private readonly ILogger<HomeController> _logger;

        System.Globalization.CultureInfo culture = new System.Globalization.CultureInfo("tg-TJ"); // или культура вашего региона


        public HomeController(IWebHostEnvironment webHostEnvironment, Product_context db_, ILogger<HomeController> logger)
        {
            _webHostEnvironment = webHostEnvironment;
            db = db_;
            _logger = logger;
        }

        public IActionResult Consumption(int? id)
        {
            ViewBag.InVoice = id;
            ViewBag.totle = hook(id);
            ViewBag.totle2 = mony(id);
            return View();
        }


        public double? hook(int? id)
        {
            double? total = 0;
            var consumption = db.Consumptions.Where(p => p.Invoice == id);
            foreach (var doom in consumption)
            {
                total = total + doom.Value;
            }
            return total;
        }

        public double? mony(int? id)
        {
            double? total = 0;
            var cool = db.Products.Where(p => p.invoice == id && p.status == 4);
            foreach (var doom in cool)
            {
                total = total + doom.total;
            }
            return total;
        }




        [HttpPost]
        public IActionResult InvoiceForm(string Invoice)
        {
            int number = int.Parse(Invoice);
            Product add = new Product
            {

                client = "null",
                number = 920000000,
                city = "null",
                denomination = "null",
                place = 0,
                weight = 0,
                price = 0,
                total = 0,
                invoice = number,
                status = 2
            };

            db.Products.Add(add);
            db.SaveChanges();

            return View("Privacy");
        }




        [HttpPost]
        public IActionResult SubmitForm(FormData contact)
        {
            if (ModelState.IsValid)
            {
                string? denomination = contact.Denomination;
                double? value = double.Parse(contact.Value, culture);
                int? invoice = contact.invoice;
                _logger.LogInformation($"{denomination} {value} {invoice}");
                //ViewBag.InVoice = invoice;
                //ViewBag.totle = hook(invoice);
                //ViewBag.totle2 = mony(invoice);
                // Обработка данных формы (например, сохранение в базу данных)
                var add = new Consumption()
                {
                    Denomination = denomination,
                    Value = value,
                    Invoice = invoice
                };
                db.Consumptions.Add(add);
                db.SaveChanges();
                // Перенаправление на другую страницу
                return RedirectToAction("Consumption", new { id = invoice });
            }
            else
            {
                // Возвращение представления с ошибками
                return View(contact);
            }
        }



        public IActionResult Report(int? id)
        {
            var products = db.Products.Where(p => p.invoice == id && p.number != 920000000).OrderBy(item => item.number).ToList();
            _logger.LogInformation($"=======> {id}");
            ViewBag.InVoice = id;
            double total = 0;
            int place = 0;
            double weight = 0;
            var product = db.Products.Where(p => p.invoice == id);
            foreach(var doom in product)
            {
                total = total + doom.total;
                place = place + doom.place;
                weight = weight + doom.weight;
            }
            ViewBag.totle = total;
            ViewBag.place = place;
            ViewBag.weight = weight;
            return View(products);
        }

            public IActionResult Index()
        {
            /*var entitiesToDelete = db.Products.Where(p => p.invoice == 1082);
            db.Products.RemoveRange(entitiesToDelete);
            db.SaveChanges();*/

            /*Product add = new Product
            {

                client = "tolib",
                number = 929999595,
                city = "Khujand",
                denomination = "car",
                place = 1,
                weight = 1500,
                price = 10,
                total = 15000,
                invoice = 1080,
                status = 1,
                id = 1414
            };
            
             db.Products.Add(add);
             db.SaveChanges();*/

            /*using (var db = new Product_context())
            {
                Product add_new = db.Products.First(p => p.weight == 10);
                add_new.total = 50;
                db.SaveChanges();
            }*/


            //var products = db.Products.Select(p => p.invoice).Distinct().ToList();
            var products = db.Products
                                .GroupBy(p => p.invoice)
                                .Select(g => g.First())
                                .AsEnumerable()
                                .Where(p => p.invoice != 1000)
                                .ToList();
            return View(products);
        }

        [HttpPost]
        public IActionResult Remove(string invoice, string id)
        {
            var cleans = db.Products.First(p => p.id == int.Parse(id));
            cleans.invoice = 1000;
            cleans.status = 1;
            db.SaveChanges();

            return RedirectToAction("addInvoice", new { id = int.Parse(invoice) });
        }

        public IActionResult addInvoice(int? id)
        {
            _logger.LogInformation($"{id}");
            ViewBag.Invoice = id;
            dellnull(id.ToString());
            return View();
        }


        public ActionResult ExportData(string InVoice)
        {
            _logger.LogInformation($"={InVoice}=");
            int voice = int.Parse(InVoice); 
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            // Создание нового файла Excel
            ExcelPackage excelPackage = new ExcelPackage();
            ExcelWorksheet worksheet = excelPackage.Workbook.Worksheets.Add("Расход");
            ExcelWorksheet worksheet_ = excelPackage.Workbook.Worksheets.Add("Долг");

            // Заполняем ячейки
            worksheet.Cells[1, 1].Value = $"Инвойс {InVoice}";
            worksheet.Cells["A1:C1"].Style.Font.Size = 25;
            worksheet.Cells["A1"].Style.Font.Bold = true;
            worksheet.Cells["A1:C1"].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet.Cells["A1:C1"].Merge = true;
            //worksheet.Cells["A1:E1"].Style.Border.BorderAround(OfficeOpenXml.Style.ExcelBorderStyle.Medium);
            worksheet.Cells["A2:C2"].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;
            worksheet.Column(1).Width = 10;
            worksheet.Column(1).Style.Font.Size = 20;
            worksheet.Column(2).Width = 30;
            worksheet.Column(2).Style.Font.Size = 20;
            worksheet.Column(3).Width = 20;
            worksheet.Column(3).Style.Font.Size = 20;
            //worksheet.Column(4).Width = 25;
            //worksheet.Column(4).Style.Font.Size = 20;
            //worksheet.Column(5).Width = 25;
            //worksheet.Column(5).Style.Font.Size = 20;

            int row = 2;
            int rows = 1;
            double? total = 0;
            worksheet.Cells[row, 1].Value = "№";
            worksheet.Cells[row, 1].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet.Cells[row, 2].Value = "Наименование";
            worksheet.Cells[row, 2].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet.Cells[row, 3].Value = "Сумма";
            worksheet.Cells[row, 3].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            foreach (Consumption date in db.Consumptions.Where(p => p.Invoice == voice))
            {
                row++;
                worksheet.Cells[row, 1].Value = rows++;
                worksheet.Cells[row, 2].Value = date.Denomination;
                worksheet.Cells[row, 3].Value = date.Value;
                total += date.Value;
            }

            worksheet.Cells[row, 1].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;
            worksheet.Cells[row, 2].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;
            worksheet.Cells[row, 3].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;

            worksheet.Cells[row + 1, 1].Value = "итог";
            worksheet.Cells[row + 1, 3].Value = total;




            worksheet_.Cells[1, 1].Value = $"Инвойс {InVoice} долги";
            worksheet_.Cells["A1:G1"].Style.Font.Size = 25;
            worksheet_.Cells["A1"].Style.Font.Bold = true;
            worksheet_.Cells["A1:G1"].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet_.Cells["A1:G1"].Merge = true;
            //worksheet.Cells["A1:E1"].Style.Border.BorderAround(OfficeOpenXml.Style.ExcelBorderStyle.Medium);
            worksheet_.Cells["A2:G2"].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;

            worksheet_.Column(1).Width = 7;
            worksheet_.Column(1).Style.Font.Size = 20;
            worksheet_.Column(2).Width = 17;
            worksheet_.Column(2).Style.Font.Size = 20;
            worksheet_.Column(3).Width = 25;
            worksheet_.Column(3).Style.Font.Size = 20;
            worksheet_.Column(4).Width = 35;
            worksheet_.Column(4).Style.Font.Size = 20;
            worksheet_.Column(5).Width = 10;
            worksheet_.Column(5).Style.Font.Size = 20;
            worksheet_.Column(6).Width = 7;
            worksheet_.Column(6).Style.Font.Size = 20;
            worksheet_.Column(7).Width = 15;
            worksheet_.Column(7).Style.Font.Size = 20;
            int row_ = 2;
            int rows_ = 1;
            double? total_ = 0;
            worksheet_.Cells[row_, 1].Value = "№";
            worksheet_.Cells[row_, 1].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet_.Cells[row_, 2].Value = "Клиент";
            worksheet_.Cells[row_, 2].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet_.Cells[row_, 3].Value = "Номер";
            worksheet_.Cells[row_, 3].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet_.Cells[row_, 4].Value = "Город";
            worksheet_.Cells[row_, 4].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet_.Cells[row_, 5].Value = "Вес";
            worksheet_.Cells[row_, 5].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet_.Cells[row_, 6].Value = "Цена";
            worksheet_.Cells[row_, 6].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet_.Cells[row_, 7].Value = "Сумма";
            worksheet_.Cells[row_, 7].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;


            foreach (Product date in db.Products.Where(p => p.invoice == voice && p.status == 2 ))
            {
                row_++;
                worksheet_.Cells[row_, 1].Value = rows_++;
                worksheet_.Cells[row_, 2].Value = date.client;
                worksheet_.Cells[row_, 3].Value = date.number;
                worksheet_.Cells[row_, 4].Value = date.city;
                worksheet_.Cells[row_, 5].Value = date.weight;
                worksheet_.Cells[row_, 6].Value = date.price;
                worksheet_.Cells[row_, 7].Value = date.total;
                total_ += date.total;
            }
            worksheet_.Cells[row_, 1].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;
            worksheet_.Cells[row_, 2].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;
            worksheet_.Cells[row_, 3].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;
            worksheet_.Cells[row_, 4].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;
            worksheet_.Cells[row_, 5].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;
            worksheet_.Cells[row_, 6].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;
            worksheet_.Cells[row_, 7].Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Medium;


            worksheet_.Cells[row_ + 1, 1].Value = "итог";
            worksheet_.Cells[row_ + 1, 7].Value = total_;


            // Сохранение файла Excel
            byte[] fileBytes = excelPackage.GetAsByteArray();
            return File(fileBytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "Products.xlsx");
        }

        [HttpPost]
        public IActionResult ChangeBase(string client, string? number, string? denomination,  string? city, string? weight, string? price, string id, string? invoice)
        {
            double a = double.Parse(weight, culture);
            double b = double.Parse(price, culture);

            using (var db = new Product_context())
            {
                Product add_new = db.Products.First(p => p.id == int.Parse(id));
                add_new.client = client;
                add_new.number = int.Parse(number);
                add_new.denomination = denomination;
                add_new.city = city;
                add_new.weight = double.Parse(weight, culture);
                add_new.price = double.Parse(price, culture);
                add_new.total = a * b;
                db.SaveChanges();
            }
            /*"Khujand"*/
            /*Product add = new Product
            {

                client = client,
            };

            db.Products.Add(add);
            db.SaveChanges();*/
            return View("Warehouse");

        }

       

        [HttpPost]
        public IActionResult Clean(string id, string invoice)
        {
            _logger.LogInformation($"{id}");
            var cleans = db.Products.Where(p => p.id == int.Parse(id));
            db.RemoveRange(cleans);
            db.SaveChanges();
            return View("Warehouse");
        }

        [HttpPost]
        public IActionResult CleanCon(string id, string invoice)
        {
            _logger.LogInformation($"{id}");

            var cleans = db.Consumptions.Where(p => p.id == int.Parse(id));
            db.RemoveRange(cleans);
            db.SaveChanges();
            return RedirectToAction("Consumption", new { id = int.Parse(invoice) });
        }

        [HttpPost]
        public IActionResult ChangeStatus(string status, string id, string invoice)
        {
            _logger.LogInformation($"{status} {id} {invoice}");
            Product Change = db.Products.First(p => p.id == int.Parse(id) && p.invoice == int.Parse(invoice));
            Change.status = int.Parse(status);
            db.SaveChanges();
            int InVoice = int.Parse(invoice);

            return RedirectToAction("Report", new {id=InVoice});
        }

        [HttpPost]
        public IActionResult addObject(string client, string number, string city, string denomination, string weight, string price, string? invoice, string? id)
        {
            double a = double.Parse(weight, culture);
            double b = double.Parse(price, culture);
            _logger.LogInformation($"doom => {a}");
            _logger.LogInformation($"doom => {b}");
            /*"Khujand"*/
            Product add = new Product
            {

                client = client,
                number = int.Parse(number),
                city = city,
                denomination = denomination,
                place = 1,
                weight = a,
                price = b,
                total = a * b,
                invoice = int.Parse(invoice),
                status = 1,
                id = int.Parse(id)
            };

            db.Products.Add(add);
            db.SaveChanges();
            _logger.LogInformation($"{invoice} {client}");
            dellnull(invoice);
            return View("Warehouse");
        }

        public void dellnull(string invoice)
        {
            int a = db.Products.Count();
            if(a > 2)
            {
                var dell = db.Products.Where(p => p.invoice == int.Parse(invoice) && p.number == 920000000);
                db.RemoveRange(dell);
                db.SaveChanges();
            }
        }

        public IActionResult Camera(int? id, int? status)
        {
            ViewBag.doom = id;
            ViewBag.cool = status;
            _logger.LogInformation($"{id} ====== {status}");
            return View();
        }

        [HttpGet]
        public IActionResult Warehouse()
        {
            return View();
        }
        
        [HttpPost]
        public IActionResult Send(string Invoice, string id)
        {
            _logger.LogInformation($"{Invoice} {id}");
            var Change = db.Products.FirstOrDefault(p => p.id == int.Parse(id));
            Change.invoice = int.Parse(Invoice);
            Change.status = 2;
            db.SaveChanges();
            return RedirectToAction("Warehouse");
        }

        [HttpPost]
        public async Task<ActionResult> MyAction()
        {
            
            //var result = await SomeAsyncMethod();
               
            using(var reader = new StreamReader(Request.Body))
            {
                var xmlString = await reader.ReadToEndAsync();
                _logger.LogInformation($"doom {xmlString}");
                XDocument doc = XDocument.Parse(xmlString);

                var itemValue = doc.Root.Element("item")?.Value;
                var itemValue_ = doc.Root.Element("invoice")?.Value;
                var itemValue__ = doc.Root.Element("status")?.Value;
                var result = await SomeAsyncMethod(itemValue, itemValue_, itemValue__);

                _logger.LogInformation($"doom => {result} {itemValue_} {itemValue__}");

                return Json(new { data = $"{result}" });
            }




            //return Json(new { data = "doom in doom" });
        }
        

        private async Task<string> SomeAsyncMethod(string? id_, string? invoice_, string? status_)
        {
            string[] stat = new string[7];
            stat[0] = "doom";
            stat[1] = "Турция";
            stat[2] = "В пути";
            stat[3] = "В складе";
            stat[4] = "Заплатил";
            stat[5] = "Доствака 1";
            stat[6] = "Доствака 2";


            int id = int.Parse(id_);
            int invoice = int.Parse(invoice_);
            int status = int.Parse(status_);
            int hook = status - 1;
            //var product = db.Products.FirstOrDefault(p => p.id == id && p.invoice == invoice  && p.status == hook);
            var product = db.Products.FirstOrDefault(p => p.id == id);
            if(product.status == status)
            {
                return $"Успешно сделоно, Город {product.city}, Имя {product.client}, Номер {product.number}, Весь {product.weight} город {product.city}";
            }
            else if(product.status == hook)
            {
                product.status = status;
                product.invoice = invoice;
                db.SaveChanges();
                return "";
            }
            else
            {
                return $"Cтатус товара {stat[product.status]} Инвойс {product.invoice}, номер {product.number} имя {product.client} город {product.city}";
            }
            /*if (product != null)
            {
                product.status = status;
                db.SaveChanges();
                return $"Успешно сделоно, Город {product.city}, Имя {product.client}, Весь {product.weight}";
            }
            else
            {
                // Возвращайте что-то другое, например, сообщение об ошибке
                var product_ = db.Products.FirstOrDefault(p => p.id == id && p.invoice == invoice);
                return $"Было сделоно проверка {product_.city}, Имя {product_.client}, Весь {product_.weight}, Статус {stat[product_.status]}";
            }*/

            /*using (var db = new Product_context())
            {
                Product add_new = db.Products.First(p => p.client.StartsWith("Habib"));
                add_new.client = "habib";
                db.SaveChanges();
            }*/
            /*// Ваша асинхронная логика здесь
            await Task.Delay(1000); // Пример задержки

            return "Hello, world!";*/
        }



        // Обработка 
        /*[HttpPost]
        public IActionResult Camera(string name = "qrcode.png")
        {
            var imagePath = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot/qr", name);
            if (!System.IO.File.Exists(imagePath))
            {
                return NotFound("not found 1");
            }
            var doom = new QR();
            doom.QR_scan(imagePath);
            
            using (var image = Image.Load(imagePath))
            {
                image.Mutate(x => x.Resize(150, 150));
                var save = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot/qr_bit", name);
                image.Save(save);
                
            }

            var room = new QR();
            room.QR_scan(imagePath);

            var imagePath_bit = Path.Combine(Directory.GetCurrentDirectory(), "wwwroot/qr_bit", name);
            if (!System.IO.File.Exists(imagePath_bit))
            {
                return NotFound("not found 2");
            }
            using (var bitmap = new System.Drawing.Bitmap(imagePath_bit))
            {
                // Сканировать штрих-код из объекта Bitmap с помощью ZXing
                var reader = new ZXing.Windows.Compatibility.BarcodeReader();
               
                var result = reader.Decode(bitmap);

                // Извлечь результат сканирования
                if (result != null)
                {

                    // Сохранить результат в ViewBag для отображения в представлении
                    ViewBag.ScanResult = result.Text;

                }
            }
            return View();
        }*/
        // Фото
        /*[HttpPost]
        public IActionResult UploadImage([FromBody] ImageDataModel imageDataModel)
        {
            if (imageDataModel != null && !string.IsNullOrEmpty(imageDataModel.ImageData))
            {
                // Извлечение данных изображения (удаление префикса "data:image/png;base64,")
                var base64Data = imageDataModel.ImageData.Substring(imageDataModel.ImageData.IndexOf(',') + 1);
                var imageBytes = Convert.FromBase64String(base64Data);

                // Сохранение изображения на сервереggr
                var filePath = Path.Combine(_webHostEnvironment.WebRootPath, "qr", "qrcode.png");
                System.IO.File.WriteAllBytes(filePath, imageBytes);

                return Content("Image uploaded successfully");
            }

            return Content("Image upload failed");
        }*/

        public IActionResult Privacy()
        {
            return View();
        }



        [ResponseCache(Duration = 0, Location = ResponseCacheLocation.None, NoStore = true)]
        public IActionResult Error()
        {
            return View(new ErrorViewModel { RequestId = Activity.Current?.Id ?? HttpContext.TraceIdentifier });
        }
    }
    /*public class ImageDataModel
    {
        public string ImageData { get; set; }
    }*/
    










    }
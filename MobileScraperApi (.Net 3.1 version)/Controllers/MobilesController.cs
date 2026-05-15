using ImageMagick;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using MobileScraperApi.Data;
using MobileScraperApi.Helper;
using MobileScraperApi.Models;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace MobileScraperApi.Controllers
{


    [Route("api/[controller]")]
    [ApiController]
    public class MobilesController : ControllerBase
    {
        private readonly MobileRepository _repo;
        string imagesDstFolderPath = Startup.imagesDstFolderPath; //"";
        string imagesSrcFolderPath = Startup.imagesSrcFolderPath;//"";
        string tempStoragePath = Startup.tempStoragePath;//"";

        string imagesDir = "";
        public MobilesController(MobileRepository repo) => _repo = repo;

        [HttpGet("list")]
        public IActionResult GetList()
        {
            var urls = _repo.GetLiveProductsToCrawl();
            return Ok(urls); // returns JSON array of { id, url }
        }

        [HttpPost("updatebulk")]
        public async Task<IActionResult> Updatebulk([FromBody] MobileDetailsPayload dto)
        {
            try
            {
                Logger.Log("--------------------------------------------------------------------------------------------------------------------");
                Logger.Log("Bulk Crawle (without images)" + dto.PriceOyeURL);
                List<MobileDetails> lstMobiles = FetchDetails(dto, true);
                if (lstMobiles != null)
                {
                    string tempFile = tempStoragePath + "\\" + DateTime.Now.ToString("yyyyMMddHHmmss") + ".xlsx";
                    if (System.IO.File.Exists(tempFile))
                    {
                        System.IO.File.Delete(tempFile);
                    }
                    Logger.Log("Creating Excel File: " + tempFile);
                    ExporttoExcel(lstMobiles, tempFile);
                    DataTable dtMobile = GetDataTableFromExcel(tempFile, true);
                    System.Data.DataSet excelData = new System.Data.DataSet();
                    excelData.Tables.Add(dtMobile);
                    Logger.Log("Data Fetched from Excel File");
                    PriceOyePushData(excelData, dto.PinpackUrl, true);
                    if (System.IO.File.Exists(tempFile))
                    {
                        System.IO.File.Delete(tempFile);
                    }
                }

                if (dto == null) return BadRequest();
                return Ok();

            }
            catch (Exception ex)
            {
                Logger.Log(ex.Message);
                throw;
            }
        }

        [HttpPost("updatesingle")]
        public async Task<IActionResult> Updatesingle([FromBody] MobileDetailsPayload dto)
        {
            try
            {
                Logger.Log("--------------------------------------------------------------------------------------------------------------------");
                Logger.Log("Single Mobile Crawle (with images)" + dto.PriceOyeURL);
                List<MobileDetails> lstMobiles = FetchDetails(dto, false);
                if (lstMobiles != null)
                {
                    string tempFile = tempStoragePath + "\\" + DateTime.Now.ToString("yyyyMMddHHmmss") + ".xlsx";
                    if (System.IO.File.Exists(tempFile))
                    {
                        System.IO.File.Delete(tempFile);
                    }
                    ExporttoExcel(lstMobiles, tempFile);
                    DataTable dtMobile = GetDataTableFromExcel(tempFile, true);
                    System.Data.DataSet excelData = new System.Data.DataSet();
                    excelData.Tables.Add(dtMobile);
                    PriceOyePushData(excelData, dto.PinpackUrl, false);
                    if (System.IO.File.Exists(tempFile))
                    {
                        System.IO.File.Delete(tempFile);
                    }
                }

                if (dto == null) return BadRequest();
                return Ok();

            }
            catch (Exception ex)
            {
                Logger.Log(ex.Message);
                throw;
            }
        }


        #region |PriceOyee Scraper Functions|

        private async Task SaveImagesAsync(MobileDetailsPayload dto)
        {
            if (dto == null)
            {
                Console.WriteLine("⚠️ dto is null, skipping image save.");
                return;
            }

            // ✅ Sanitize product name to avoid invalid path characters
            string safeName = string.Join("_", (dto.Name ?? "UnknownProduct")
                .Split(Path.GetInvalidFileNameChars()));

            string baseDir = Path.Combine(@"C:\Test\PriceOyeImages", safeName);

            // ✅ Ensure main directory exists
            // Directory.CreateDirectory(baseDir);

            // ✅ Process image groups
            if (dto.productData1?.product_color_images != null)
            {
                int i = 0;
                foreach (var color in dto.productData1.product_color_images)
                {

                    // Sanitize color name
                    string safeColor = string.Join("_", color.Key.Split(Path.GetInvalidFileNameChars()));
                    string colorDir = Path.Combine(baseDir, safeColor);
                    Directory.CreateDirectory(colorDir);

                    // Note: Use correct property name (Large)
                    var largeImages = color.Value?.large;
                    if (largeImages == null) continue;

                    foreach (var img in largeImages)
                    {
                        try
                        {
                            if (string.IsNullOrWhiteSpace(img.Base64))
                            {
                                Console.WriteLine($"⚠️ Skipping empty image for {dto.Name}");
                                continue;
                            }

                            // Extract filename
                            string fileName = dto.Name;
                            string name = (i + 1) + "_" + color + "_" + fileName + ".webp";
                            dto.Images.Add(img.Url);
                            //string fileName = Path.GetFileName(new Uri(img.Url).LocalPath);
                            string filePath = Path.Combine(baseDir, name);

                            // Decode Base64 and save
                            byte[] imageBytes = Convert.FromBase64String(img.Base64);
                            await System.IO.File.WriteAllBytesAsync(filePath, imageBytes);
                            i++;
                            Console.WriteLine($"✅ Saved: {filePath}");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"⚠️ Error saving image for {dto.Name}: {ex.Message}");
                        }
                    }
                }
            }
        }
        private List<MobileDetails> FetchDetails(MobileDetailsPayload dto, bool isBulk = false)
        {
            try
            {
                Logger.Log("Fetching Mobile Details from API Payload");
                List<MobileDetails> lstDetails = new List<MobileDetails>();
                int ProductIds = 1;

                string productAllData = "";
                MobileDetails mDetails = new MobileDetails();
                mDetails.URL = dto.PriceOyeURL;
                mDetails.ProductId = ProductIds;



                var brandName = dto.productData1.dataSet.brand_name;
                //mDetails.Make = Convert.ToString(brandName).Replace(",Mobiles,Digit,", ",Mobiles,Jazz Digit,").Replace(",Mobiles,VGO-TEL", ",Mobiles,VGO TEL");
                mDetails.Make = Convert.ToString(brandName).Replace(",Mobiles,VGO-TEL", ",Mobiles,VGO TEL");

                //Name
                var productName = dto.Name;
                mDetails.Name = Convert.ToString(productName).Trim();


                var salePrice = Convert.ToString(dto.pPrice.SalePrice);
                var retailPrice = Convert.ToString(dto.pPrice.MarketPrice);
                var savingPercent = 0;
                PhonePrice pPrice = new PhonePrice();
                pPrice.SalePrice = Convert.ToString(salePrice);
                pPrice.MarketPrice = Convert.ToString(retailPrice);
                pPrice.DiscountPercentage = Convert.ToString(savingPercent);
                mDetails.pPrice = pPrice;


                //Collors
                // Extract dataPrices dictionary
                var jObjPrice = dto.productData1.product_config.dataPrices;

                // Convert to JObject safely
                var dataPriceObj = JObject.FromObject(jObjPrice);

                // Check if it contains any entries
                if (dataPriceObj.HasValues)
                {
                    mDetails.Colors = new List<string>();
                    // Iterate through all color keys (JProperty objects)
                    foreach (JProperty colorProp in dataPriceObj.Properties())
                    {
                        mDetails.Colors.Add(colorProp.Name);
                    }

                    // Debug output or further processing
                    // Console.WriteLine("Extracted Colors: " + string.Join(", ", lstColors));
                }



                #region |Images|



                if (!isBulk)
                {

                    if (!Directory.Exists(tempStoragePath + ProductIds + @"\ProductImages\"))
                    {
                        Directory.CreateDirectory(tempStoragePath + ProductIds + @"\ProductImages\");
                    }
                    imagesDir = tempStoragePath + ProductIds + @"\ProductImages\" + ProductIds;
                    if (!Directory.Exists(imagesDir))
                    {
                        Directory.CreateDirectory(imagesDir);
                    }
                    // Logger.Log("Creating temp images at:" + imagesDir);
                    getColorImages(dto, imagesDir);
                }

                var productStatus = dto.Status;
                mDetails.Status = Convert.ToString(productStatus);

                //Save Images here


                #endregion


                #region |Phone Features|

                try
                {
                    // 1️⃣ Extract and parse the JSON specification string from your model
                    var specificationJson = dto.productData1.dataSet.specification;

                    if (string.IsNullOrWhiteSpace(specificationJson))
                    {
                        Console.WriteLine("⚠️ No specification data found.");
                    }
                    else
                    {
                        var jObj = JsonConvert.DeserializeObject<JObject>(
                            specificationJson,
                            new JsonSerializerSettings { DateParseHandling = DateParseHandling.None }
                        );

                        if (jObj != null)
                        {
                            // 2️⃣ General Features
                            var generalFeatures = jObj["General Features"]?.FirstOrDefault();
                            if (generalFeatures != null)
                            {
                                mDetails.gFeatures = new PhoneGeneralFeatures
                                {
                                    ReleaseDate = Convert.ToString(generalFeatures["Release Date"]),
                                    SimSupport = Convert.ToString(generalFeatures["SIM Support"]),
                                    PhoneDimensions = Convert.ToString(generalFeatures["Phone Dimensions"]),
                                    PhoneWeight = Convert.ToString(generalFeatures["Phone Weight"]),
                                    OperatingSystem = Convert.ToString(generalFeatures["Operating System"])
                                };
                            }

                            // 3️⃣ Display
                            var dispFeatures = jObj["Display"]?.FirstOrDefault();
                            if (dispFeatures != null)
                            {
                                mDetails.pDisplay = new PhoneDisplay();
                                mDetails.pDisplay.screenSize = Convert.ToString(dispFeatures["Screen Size"]);
                                mDetails.pDisplay.screenResolution = Convert.ToString(dispFeatures["Screen Resolution"]);
                                mDetails.pDisplay.screenType = Convert.ToString(dispFeatures["Screen Type"]);
                                mDetails.pDisplay.screenProtection = Convert.ToString(dispFeatures["Screen Protection"]);

                            }

                            // 4️⃣ Memory
                            var memFeatures = jObj["Memory"]?.FirstOrDefault();
                            if (memFeatures != null)
                            {
                                mDetails.pMemory = new PhoneMemory
                                {
                                    internalMemory = Convert.ToString(memFeatures["Internal Memory"]),
                                    ram = Convert.ToString(memFeatures["RAM"]),
                                    cardSlot = Convert.ToString(memFeatures["Card Slot"])
                                };
                            }

                            // 5️⃣ Performance
                            var perfFeatures = jObj["Performance"]?.FirstOrDefault();
                            if (perfFeatures != null)
                            {
                                mDetails.pPerformance = new PhonePerformance
                                {
                                    Processor = Convert.ToString(perfFeatures["Processor"]),
                                    GPU = Convert.ToString(perfFeatures["GPU"])
                                };
                            }

                            // 6️⃣ Battery
                            var batteryFeatures = jObj["Battery"]?.FirstOrDefault();
                            if (batteryFeatures != null)
                            {
                                mDetails.Battery = Convert.ToString(batteryFeatures["Type"]);
                            }

                            // 7️⃣ Camera
                            var cameraFeatures = jObj["Camera"]?.FirstOrDefault();
                            if (cameraFeatures != null)
                            {
                                mDetails.pCamera = new PhoneCamera
                                {
                                    FrontCamera = Convert.ToString(cameraFeatures["Front Camera"]),
                                    FrontFlashLight = Convert.ToString(cameraFeatures["Front Flash Light"]),
                                    FrontVideoRecording = Convert.ToString(cameraFeatures["Front Video Recording"]),
                                    BackFlashLight = Convert.ToString(cameraFeatures["Back Flash Light"]),
                                    BackCamera = Convert.ToString(cameraFeatures["Back Camera"]),
                                    BackVideoRecording = Convert.ToString(cameraFeatures["Back Video Recording"])
                                };
                            }

                            // 8️⃣ Connectivity
                            var connectivityFeatures = jObj["Connectivity"]?.FirstOrDefault();
                            if (connectivityFeatures != null)
                            {
                                mDetails.pConnectivity = new PhoneConnectivity
                                {
                                    Bluetooth = Convert.ToString(connectivityFeatures["Bluetooth"]),
                                    threeG = Convert.ToString(connectivityFeatures["3G"]),
                                    FourGLTE = Convert.ToString(connectivityFeatures["4G/LTE"]),
                                    FiveG = Convert.ToString(connectivityFeatures["5G"]),
                                    Radio = Convert.ToString(connectivityFeatures["Radio"]),
                                    WiFi = Convert.ToString(connectivityFeatures["WiFi"]),
                                    NFC = Convert.ToString(connectivityFeatures["NFC"])
                                };
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Logger.Log("❌ Error parsing product specification: " + ex.Message);
                }

                //Gtin/Gtin13 number
                //try
                //{
                //    string gtin_pattern = "gtin\"\\s+:\\s\"[0-9]{13}";
                //    Match ProductScript = Regex.Match(content, gtin_pattern);

                //    if (ProductScript != null && !string.IsNullOrEmpty(ProductScript.Value))
                //    {
                //        List<string> splittedList_Gtin = ProductScript.Value.Replace("\"", "").Split(':').ToList();
                //        if (splittedList_Gtin.Count > 0)
                //        {
                //            mDetails.Gtin = splittedList_Gtin[1].Trim();
                //        }
                //    }

                //    string gtin13_pattern = "gtin13\"\\s+:\\s\"[0-9]{13}";
                //    ProductScript = Regex.Match(content, gtin13_pattern);

                //    if (ProductScript != null && !string.IsNullOrEmpty(ProductScript.Value))
                //    {
                //        List<string> splittedList_Gtin13 = ProductScript.Value.Replace("\"", "").Split(':').ToList();
                //        if (splittedList_Gtin13.Count > 0)
                //        {
                //            mDetails.Gtin13 = splittedList_Gtin13[1].Trim();
                //        }
                //    }
                //}
                //catch (Exception ex)
                //{

                //}

                #endregion

                SeoTags objSeoTags = new SeoTags();
                objSeoTags.metaTitle = "";
                objSeoTags.metaDescription = "";
                objSeoTags.metaKeywords = "";
                objSeoTags.ogTitle = "";
                objSeoTags.ogDescription = "";
                mDetails.pSeoTags = objSeoTags;

                #region |Handle Multiple variants|
                foreach (JProperty colorProp in dataPriceObj.Properties())
                {
                    // colorProp.Name → "crystal_black", "elegant_blue"
                    JObject variantsObj = colorProp.Value as JObject;
                    if (variantsObj == null) continue;
                    foreach (JProperty variantProp in variantsObj.Properties())
                    {
                        string variantName = variantProp.Name;
                        if (lstDetails != null && (!lstDetails.Any(x => x.Variant.Equals(variantName, StringComparison.OrdinalIgnoreCase))))
                        {
                            JArray variantArray = variantProp.Value as JArray;
                            //string json = Newtonsoft.Json.JsonConvert.SerializeObject(mDetails);
                            //MobileDetails mVariant = Newtonsoft.Json.JsonConvert.DeserializeObject<MobileDetails>(json);
                            foreach (JObject storeEntry in variantArray)
                            {
                                string storeName = Convert.ToString(storeEntry["store_name"]);
                                if (!string.Equals(storeName, "Priceoye", StringComparison.OrdinalIgnoreCase))
                                    continue; // Only process PriceOye entries (as per your logic)

                                // Clone base details
                                string json = JsonConvert.SerializeObject(mDetails);
                                MobileDetails mVariant = JsonConvert.DeserializeObject<MobileDetails>(json);

                                // Fetch values safely
                                mVariant.Variant = variantName;
                                mVariant.pPrice.SalePrice = Convert.ToString(storeEntry["product_price"]);
                                mVariant.pPrice.MarketPrice = Convert.ToString(storeEntry["retail_price"]);
                                mVariant.pPrice.DiscountPercentage = Convert.ToString(storeEntry["saving_percent"]);
                                mVariant.Status = Convert.ToString(storeEntry["product_availability"]);

                                // Optional: handle case-insensitive stock status
                                if (!string.Equals(mVariant.Status, "in stock", StringComparison.OrdinalIgnoreCase))
                                {
                                    bool foundInStock = false;

                                    // 🔁 Loop through all other colors in dataPriceObj
                                    foreach (JProperty otherColorProp in dataPriceObj.Properties())
                                    {
                                        JObject otherVariantsObj = otherColorProp.Value as JObject;
                                        if (otherVariantsObj == null) continue;

                                        // Skip same color (optional)
                                        // if (otherColorProp.Name.Equals(currentColor, StringComparison.OrdinalIgnoreCase)) continue;

                                        // Check if same variant exists in this color
                                        if (otherVariantsObj.TryGetValue(variantName, out JToken? otherVariantToken))
                                        {
                                            JArray otherVariantArray = otherVariantToken as JArray;
                                            if (otherVariantArray == null || otherVariantArray.Count == 0) continue;

                                            // Loop through entries for this variant in another color
                                            foreach (JObject otherEntry in otherVariantArray)
                                            {
                                                string otherStatus = Convert.ToString(otherEntry["product_availability"]);
                                                string otherStore = Convert.ToString(otherEntry["store_name"]);

                                                if (string.Equals(otherStore, "priceoye", StringComparison.OrdinalIgnoreCase) &&
                                                    string.Equals(otherStatus, "in stock", StringComparison.OrdinalIgnoreCase))
                                                {
                                                    foundInStock = true;
                                                    break;
                                                }
                                            }
                                        }

                                        if (foundInStock) break;
                                    }

                                    // ✅ If found "In Stock" in any other color → mark this variant as In Stock
                                    if (foundInStock)
                                    {
                                        mVariant.Status = "In Stock";
                                    }
                                }


                                lstDetails.Add(mVariant);

                                // Only one PriceOye entry per variant — stop further looping
                                break;
                            }
                        }

                        //lstDetails.Add(mVariant);
                        //break;
                    }
                }

                //lstDetails.Add(mDetails);

                #endregion





                return lstDetails;

            }
            catch (Exception ex)
            {
                return null;
            }
        }
        private string ExporttoExcel(List<MobileDetails> lstDetails, string directory)
        {
            ExcelPackage excel = new ExcelPackage();
            var workSheet = excel.Workbook.Worksheets.Add("Sheet1");
            workSheet.TabColor = System.Drawing.Color.Black;
            workSheet.DefaultRowHeight = 12;
            workSheet.Row(1).Height = 20;
            workSheet.Row(1).Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            workSheet.Row(1).Style.Font.Bold = true;
            workSheet.Cells[1, 1].Value = "SNo";
            workSheet.Cells[1, 2].Value = "ProductID";
            workSheet.Cells[1, 3].Value = "Make";
            workSheet.Cells[1, 4].Value = "Name";
            workSheet.Cells[1, 5].Value = "Variant";
            workSheet.Cells[1, 6].Value = "SalePrice";
            workSheet.Cells[1, 7].Value = "MarketPrice";
            workSheet.Cells[1, 8].Value = "Discount";
            workSheet.Cells[1, 9].Value = "Colors";
            workSheet.Cells[1, 10].Value = "ReleaseDate";
            workSheet.Cells[1, 11].Value = "SIM Support";
            workSheet.Cells[1, 12].Value = "Phone Dimensions";
            workSheet.Cells[1, 13].Value = "Phone Weight";
            workSheet.Cells[1, 14].Value = "Operating System";
            workSheet.Cells[1, 15].Value = "Screen Size";
            workSheet.Cells[1, 16].Value = "Screen Resolution";
            workSheet.Cells[1, 17].Value = "Screen Type";
            workSheet.Cells[1, 18].Value = "Screen Protection";
            workSheet.Cells[1, 19].Value = "Internal Memory";
            workSheet.Cells[1, 20].Value = "RAM";
            workSheet.Cells[1, 21].Value = "Card Slot";
            workSheet.Cells[1, 22].Value = "Processor";
            workSheet.Cells[1, 23].Value = "GPU";
            workSheet.Cells[1, 24].Value = "Battery-Type";
            workSheet.Cells[1, 25].Value = "Front Camera";
            workSheet.Cells[1, 26].Value = "Front Flash Light";
            workSheet.Cells[1, 27].Value = "Front Video Recording";
            workSheet.Cells[1, 28].Value = "Back Flash Light";
            workSheet.Cells[1, 29].Value = "Back Camera";
            workSheet.Cells[1, 30].Value = "Back Video Recording";
            workSheet.Cells[1, 31].Value = "Bluetooth";
            workSheet.Cells[1, 32].Value = "3G";
            workSheet.Cells[1, 33].Value = "4G/LTE";
            workSheet.Cells[1, 34].Value = "5G";
            workSheet.Cells[1, 35].Value = "Radio";
            workSheet.Cells[1, 36].Value = "WiFi";
            workSheet.Cells[1, 37].Value = "NFC";
            workSheet.Cells[1, 38].Value = "Images";
            workSheet.Cells[1, 39].Value = "Product-URL";

            workSheet.Cells[1, 40].Value = "title";
            workSheet.Cells[1, 41].Value = "Description";
            workSheet.Cells[1, 42].Value = "Keywords";
            workSheet.Cells[1, 43].Value = "og_title";
            workSheet.Cells[1, 44].Value = "og_description";
            workSheet.Cells[1, 45].Value = "Status";
            workSheet.Cells[1, 46].Value = "Pinpack-URL";

            workSheet.Cells[1, 47].Value = "Gtin";
            workSheet.Cells[1, 48].Value = "Gtin13";

            //Body of table  
            //  
            int recordIndex = 2;
            int SNo = 1;
            foreach (var mDetails in lstDetails)
            {
                workSheet.Cells[recordIndex, 1].Value = SNo;
                SNo++;
                workSheet.Cells[recordIndex, 2].Value = mDetails.ProductId;
                workSheet.Cells[recordIndex, 3].Value = mDetails.Make;
                workSheet.Cells[recordIndex, 4].Value = mDetails.Name;
                workSheet.Cells[recordIndex, 5].Value = mDetails.Variant;
                if (mDetails.pPrice != null)
                {
                    workSheet.Cells[recordIndex, 6].Value = mDetails.pPrice.SalePrice;
                    workSheet.Cells[recordIndex, 7].Value = mDetails.pPrice.MarketPrice;
                    workSheet.Cells[recordIndex, 8].Value = mDetails.pPrice.DiscountPercentage;
                }

                string colors = "";
                if (mDetails.Colors != null)
                {
                    foreach (var item in mDetails.Colors)
                    {
                        if (colors.Equals(""))
                        {
                            colors = item;
                        }
                        else
                        {
                            colors = colors + "," + item;
                        }
                    }
                }

                workSheet.Cells[recordIndex, 9].Value = colors;
                if (mDetails.gFeatures != null)
                {
                    workSheet.Cells[recordIndex, 10].Value = mDetails.gFeatures.ReleaseDate;
                    workSheet.Cells[recordIndex, 11].Value = mDetails.gFeatures.SimSupport;
                    workSheet.Cells[recordIndex, 12].Value = mDetails.gFeatures.PhoneDimensions;
                    workSheet.Cells[recordIndex, 13].Value = mDetails.gFeatures.PhoneWeight;
                    workSheet.Cells[recordIndex, 14].Value = mDetails.gFeatures.OperatingSystem;
                }
                else
                {
                    workSheet.Cells[recordIndex, 10].Value = "";
                    workSheet.Cells[recordIndex, 11].Value = "";
                    workSheet.Cells[recordIndex, 12].Value = "";
                    workSheet.Cells[recordIndex, 13].Value = "";
                    workSheet.Cells[recordIndex, 14].Value = "";
                }
                if (mDetails.pDisplay != null)
                {
                    workSheet.Cells[recordIndex, 15].Value = mDetails.pDisplay.screenSize;
                    workSheet.Cells[recordIndex, 16].Value = mDetails.pDisplay.screenResolution;
                    workSheet.Cells[recordIndex, 17].Value = mDetails.pDisplay.screenType;
                    workSheet.Cells[recordIndex, 18].Value = mDetails.pDisplay.screenProtection;
                }
                if (mDetails.pMemory != null)
                {
                    workSheet.Cells[recordIndex, 19].Value = mDetails.pMemory.internalMemory;
                    workSheet.Cells[recordIndex, 20].Value = mDetails.pMemory.ram;
                    workSheet.Cells[recordIndex, 21].Value = mDetails.pMemory.cardSlot;
                }

                if (mDetails.pPerformance != null)
                {
                    workSheet.Cells[recordIndex, 22].Value = mDetails.pPerformance.Processor;
                    workSheet.Cells[recordIndex, 23].Value = mDetails.pPerformance.GPU;
                }
                workSheet.Cells[recordIndex, 24].Value = mDetails.Battery;
                if (mDetails.pCamera != null)
                {
                    workSheet.Cells[recordIndex, 25].Value = mDetails.pCamera.FrontCamera;
                    workSheet.Cells[recordIndex, 26].Value = mDetails.pCamera.FrontFlashLight;
                    workSheet.Cells[recordIndex, 27].Value = mDetails.pCamera.FrontVideoRecording;
                    workSheet.Cells[recordIndex, 28].Value = mDetails.pCamera.BackFlashLight;
                    workSheet.Cells[recordIndex, 29].Value = mDetails.pCamera.BackCamera;
                    workSheet.Cells[recordIndex, 30].Value = mDetails.pCamera.BackVideoRecording;
                }

                if (mDetails.pConnectivity != null)
                {
                    workSheet.Cells[recordIndex, 31].Value = mDetails.pConnectivity.Bluetooth;
                    workSheet.Cells[recordIndex, 32].Value = mDetails.pConnectivity.threeG;
                    workSheet.Cells[recordIndex, 33].Value = mDetails.pConnectivity.FourGLTE;
                    workSheet.Cells[recordIndex, 34].Value = mDetails.pConnectivity.FiveG;
                    workSheet.Cells[recordIndex, 35].Value = mDetails.pConnectivity.Radio;
                    workSheet.Cells[recordIndex, 36].Value = mDetails.pConnectivity.WiFi;
                    workSheet.Cells[recordIndex, 37].Value = mDetails.pConnectivity.NFC;
                }

                if (mDetails.Images != null)
                {
                    workSheet.Cells[recordIndex, 38].Value = String.Join(",", mDetails.Images);
                }


                workSheet.Cells[recordIndex, 39].Value = mDetails.URL;

                if (mDetails.pSeoTags == null)
                {
                    mDetails.pSeoTags = new SeoTags();
                }

                workSheet.Cells[recordIndex, 40].Value = mDetails.pSeoTags.metaTitle;
                workSheet.Cells[recordIndex, 41].Value = mDetails.pSeoTags.metaDescription;
                workSheet.Cells[recordIndex, 42].Value = mDetails.pSeoTags.metaKeywords;
                workSheet.Cells[recordIndex, 43].Value = mDetails.pSeoTags.ogTitle;
                workSheet.Cells[recordIndex, 44].Value = mDetails.pSeoTags.ogDescription;
                workSheet.Cells[recordIndex, 45].Value = mDetails.Status;

                if (!string.IsNullOrEmpty(mDetails.Gtin))
                {
                    workSheet.Cells[recordIndex, 47].Value = mDetails.Gtin;
                }

                if (!string.IsNullOrEmpty(mDetails.Gtin13))
                {
                    workSheet.Cells[recordIndex, 48].Value = mDetails.Gtin13;
                }

                recordIndex++;
            }
            workSheet.Column(1).AutoFit();
            workSheet.Column(2).AutoFit();
            workSheet.Column(3).AutoFit();
            workSheet.Column(4).AutoFit();
            string filePath = "";
            if (directory.EndsWith(".xlsx"))
            {
                filePath = directory;
            }
            else
            {
                filePath = directory + @"\Crawled-Products.xlsx";
            }
            byte[] data = excel.GetAsByteArray();
            System.IO.File.WriteAllBytes(filePath, data);
            return filePath;

        }
        private static DataTable GetDataTableFromExcel(string path, bool hasHeader = true)
        {
            using (var pck = new OfficeOpenXml.ExcelPackage())
            {
                using (var stream = System.IO.File.OpenRead(path))
                {
                    pck.Load(stream);
                }
                var ws = pck.Workbook.Worksheets.First();
                DataTable tbl = new DataTable();
                foreach (var firstRowCell in ws.Cells[1, 1, 1, ws.Dimension.End.Column])
                {
                    tbl.Columns.Add(hasHeader ? firstRowCell.Text : string.Format("Column {0}", firstRowCell.Start.Column));
                }
                var startRow = hasHeader ? 2 : 1;
                for (int rowNum = startRow; rowNum <= ws.Dimension.End.Row; rowNum++)
                {
                    var wsRow = ws.Cells[rowNum, 1, rowNum, ws.Dimension.End.Column];
                    DataRow row = tbl.Rows.Add();
                    foreach (var cell in wsRow)
                    {
                        row[cell.Start.Column - 1] = cell.Text;
                    }
                }
                return tbl;
            }
        }
        private int SetPriceBands(string comptPrice)
        {
            try
            {
                int CompetitorPrice = Convert.ToInt32(comptPrice);
                int PinPackPrice = CompetitorPrice;

                //Commented on 2023-07-06 - Aamir Ghafoor
                //if (CompetitorPrice < 15000)
                //{
                //    PinPackPrice = PinPackPrice - 50;
                //}
                //else if (CompetitorPrice < 30000 && CompetitorPrice > 15000)
                //{
                //    PinPackPrice = PinPackPrice - 80;
                //}
                //else if (CompetitorPrice < 45000 && CompetitorPrice > 30000)
                //{
                //    PinPackPrice = PinPackPrice - 120;
                //}
                //else if (CompetitorPrice < 80000 && CompetitorPrice > 45000)
                //{
                //    PinPackPrice = PinPackPrice - 180;
                //}
                //else if (CompetitorPrice < 150000 && CompetitorPrice > 80000)
                //{
                //    PinPackPrice = PinPackPrice - 250;
                //}
                //else if (CompetitorPrice > 150000)
                //{
                //    PinPackPrice = PinPackPrice - 350;
                //}

                //Price range update to priceoye price on 2023-07-20 - Aamir Ghafoor
                ////Price range update on 2023-07-06 - Aamir Ghafoor
                //PinPackPrice += 300;

                //Price range update on 2023-10-11 - Aamir Ghafoor
                //PinPackPrice -= 200;

                return PinPackPrice;
            }
            catch (Exception)
            {

                throw;
            }

        }
        private void PriceOyePushData(System.Data.DataSet excelData, string pinPackUrl = "", bool isBulk = false)
        {
            try
            {

                List<Mobile> mobiles = null;
                if (excelData != null && excelData.Tables.Count > 0)
                {
                    string emptyDataName = "N/A";
                    Mobile mobile = null;
                    mobiles = new List<Mobile>();
                    for (int row = 0; row < excelData.Tables[0].Rows.Count; row++)
                    {
                        mobile = new Mobile();
                        mobile.MobileBrand = new MobileBrand();
                        mobile.MobileModel = new MobileModel();
                        mobile.MobileDisplay = new MobileDisplay();
                        mobile.MobileMemory = new MobileMemory();
                        mobile.MobileProcessor = new MobileProcessor();
                        mobile.MobileBattery = new MobileBattery();
                        mobile.MobileCamera = new MobileCamera();
                        //mobile.MobileFeatures = new MobileFeatures();

                        mobile.MobileModel.SNo = Convert.ToInt32(excelData.Tables[0].Rows[row].ItemArray[0]); //SNo
                        mobile.MobileModel.ProductId = Convert.ToInt32(excelData.Tables[0].Rows[row].ItemArray[1]); //ProductID
                                                                                                                    //mobile.MobileBrand.MobileBrandName = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[1]).Trim(); //Make

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[2]))) //Make
                        {
                            string[] brandModelName = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[2]).Replace(",Mobiles,", "")
                                                      .Split(',').Where(x => !string.IsNullOrEmpty(x)).ToArray();
                            if (brandModelName.Length > 0)
                            {
                                mobile.MobileBrand.MobileBrandName = brandModelName[0].Trim(); //Make                               
                            }
                        }

                        mobile.MobileModel.MobileModelName = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[3]).Trim(); //Model

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[4]))) //Variant
                        {
                            string[] storage = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[4]).Split('-').Where(x => !string.IsNullOrEmpty(x)).ToArray();
                            if (storage.Length > 0)
                            {
                                if (storage.Length == 1)
                                {
                                    if (!string.IsNullOrEmpty(storage[0].Trim().ToLower().Replace("gb", "").Replace("ram", "").Trim()))
                                    {
                                        mobile.MobileModel.VariantInternalMemory = storage[0].Trim().ToLower().Replace("gb", "").Replace("ram", "").Trim(); //Internal Memory
                                    }
                                    else
                                    {
                                        mobile.MobileModel.VariantInternalMemory = emptyDataName;
                                    }
                                }
                                else
                                {
                                    if (!string.IsNullOrEmpty(storage[0].Trim().ToLower().Replace("gb", "").Replace("ram", "").Trim()))
                                    {
                                        mobile.MobileModel.VariantInternalMemory = storage[0].Trim().ToLower().Replace("gb", "").Replace("ram", "").Trim(); //Internal Memory
                                    }
                                    else
                                    {
                                        mobile.MobileModel.VariantInternalMemory = emptyDataName;
                                    }

                                    if (!string.IsNullOrEmpty(storage[1].Trim().ToLower().Replace("gb", "").Replace("ram", "").Trim()))
                                    {
                                        mobile.MobileModel.VariantRAM = storage[1].Trim().ToLower().Replace("gb", "").Replace("ram", "").Trim(); //Ram
                                    }
                                    else
                                    {
                                        mobile.MobileModel.VariantRAM = emptyDataName;
                                    }
                                }
                            }
                        }

                        mobile.MobileModel.ActualPrice = Convert.ToDouble(excelData.Tables[0].Rows[row].ItemArray[5]); //SalePrice
                                                                                                                       //Below Price Bands applied on 2022-04-21
                        mobile.MobileModel.ActualPrice = SetPriceBands(Convert.ToString(mobile.MobileModel.ActualPrice));
                        mobile.MobileModel.RetailPrice = Convert.ToDouble(excelData.Tables[0].Rows[row].ItemArray[6]); //MarketPrice
                        mobile.MobileModel.DiscountPercentage = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[7]).Trim(); //Discount

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[8]))) //Colors
                        {
                            mobile.MobileModel.Colors = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[8]).Trim(); //Colors
                        }
                        else
                        {
                            mobile.MobileModel.Colors = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[9])))
                        {
                            mobile.MobileModel.ReleaseDate = Convert.ToDateTime(excelData.Tables[0].Rows[row].ItemArray[9]); //ReleaseDate                                   
                        }
                        else
                        {
                            mobile.MobileModel.ReleaseDate = DateTime.MinValue;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[10]))) //SIM Support
                        {
                            mobile.MobileModel.SimSupport = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[10]).Trim(); //SIM Support
                        }
                        else
                        {
                            mobile.MobileModel.SimSupport = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[11]))) //Phone Dimensions
                        {
                            mobile.MobileModel.PhoneDimensions = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[11]).Trim(); //Phone Dimensions
                        }
                        else
                        {
                            mobile.MobileModel.PhoneDimensions = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(GetSlimness(mobile.MobileModel.PhoneDimensions))) //Slimness
                        {
                            mobile.MobileModel.Slimness = GetSlimness(mobile.MobileModel.PhoneDimensions); //Slimness
                        }
                        else
                        {
                            mobile.MobileModel.Slimness = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[12]))) //Phone Weight
                        {
                            mobile.MobileModel.Weight = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[12]).Trim(); //Phone Weight
                        }
                        else
                        {
                            mobile.MobileModel.Weight = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[13]))) //Operating System
                        {
                            mobile.MobileModel.OperatingSystem = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[13]).Trim(); //Operating System
                        }
                        else
                        {
                            mobile.MobileModel.OperatingSystem = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[14]))) //Screen Size
                        {
                            mobile.MobileDisplay.ScreenSize = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[14]).Trim(); //Screen Size
                        }
                        else
                        {
                            mobile.MobileDisplay.ScreenSize = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[15]))) //Screen Resolution
                        {
                            mobile.MobileDisplay.ScreenResolution = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[15]).Trim(); //Screen Resolution
                        }
                        else
                        {
                            mobile.MobileDisplay.ScreenResolution = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[16]))) //Screen Type
                        {
                            mobile.MobileDisplay.ScreenType = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[16]).Trim(); //Screen Type
                        }
                        else
                        {
                            mobile.MobileDisplay.ScreenType = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[17]))) //Screen Protection
                        {
                            mobile.MobileDisplay.ScreenProtection = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[17]).Trim(); //Screen Protection
                        }
                        else
                        {
                            mobile.MobileDisplay.ScreenProtection = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[18]))) //Internal Memory
                        {
                            mobile.MobileMemory.InternalMemory = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[18]).Trim(); //Internal Memory
                        }
                        else
                        {
                            mobile.MobileMemory.InternalMemory = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[19]))) //RAM Memory
                        {
                            mobile.MobileMemory.RAM = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[19]).Trim(); //RAM Memory
                        }
                        else
                        {
                            mobile.MobileMemory.RAM = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[20]))) //Card Slot
                        {
                            mobile.MobileMemory.CardSlot = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[20]).Trim(); //Card Slot
                        }
                        else
                        {
                            mobile.MobileMemory.CardSlot = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[21]))) //Processor
                        {
                            mobile.MobileProcessor.CPU = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[21]).Trim(); //Processor
                        }
                        else
                        {
                            mobile.MobileProcessor.CPU = emptyDataName;
                        }

                        mobile.MobileProcessor.Chipset = "";
                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[22]))) //GPU
                        {
                            mobile.MobileProcessor.GPU = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[22]).Trim(); //GPU
                        }
                        else
                        {
                            mobile.MobileProcessor.GPU = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[23]))) //Battery-Type
                        {
                            mobile.MobileBattery.Type = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[23]).Trim(); //Battery-Type
                        }
                        else
                        {
                            mobile.MobileBattery.Type = emptyDataName;
                        }

                        mobile.MobileBattery.Charging = "";

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[24]))) //Front Camera
                        {
                            mobile.MobileCamera.FrontCamera = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[24]).Trim(); //Front Camera
                        }
                        else
                        {
                            mobile.MobileCamera.FrontCamera = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[25]))) //Front Flash Light
                        {
                            mobile.MobileCamera.FrontFlashLight = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[25]).Trim(); //Front Flash Light
                        }
                        else
                        {
                            mobile.MobileCamera.FrontFlashLight = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[26]))) //Front Video Recording
                        {
                            mobile.MobileCamera.FrontVideoRecording = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[26]).Trim(); //Front Video Recording
                        }
                        else
                        {
                            mobile.MobileCamera.FrontVideoRecording = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[27]))) //Back Flash Light
                        {
                            mobile.MobileCamera.BackFlashLight = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[27]).Trim(); //Back Flash Light
                        }
                        else
                        {
                            mobile.MobileCamera.BackFlashLight = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[28]))) //Back Camera
                        {
                            mobile.MobileCamera.BackCamera = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[28]).Trim(); //Back Camera
                        }
                        else
                        {
                            mobile.MobileCamera.BackCamera = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[29]))) //Back Video Recording
                        {
                            mobile.MobileCamera.BackVideoRecording = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[29]).Trim(); //Back Video Recording
                        }
                        else
                        {
                            mobile.MobileCamera.BackVideoRecording = emptyDataName;
                        }

                        mobile.MobileModel.Bluetooth = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[30]).Trim(); //Bluetooth
                        mobile.MobileModel.ThreeG = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[31]).Trim(); //3G
                        mobile.MobileModel.FourG = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[32]).Trim(); //4G/LTE
                        mobile.MobileModel.FiveG = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[33]).Trim(); //5G
                        mobile.MobileModel.Radio = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[34]).Trim(); //Radio
                        mobile.MobileModel.WiFi = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[35]).Trim(); //WiFi
                        mobile.MobileModel.NFC = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[36]).Trim(); //NFC

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[38]))) //ProductURL
                        {
                            mobile.MobileModel.ProductURL = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[38]).Trim(); //ProductURL
                        }
                        else
                        {
                            mobile.MobileModel.ProductURL = emptyDataName;
                        }

                        mobile.MobileModel.SEO_Title = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[39]).Trim(); //Title
                        mobile.MobileModel.SEO_Description = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[40]).Trim(); //Description
                        mobile.MobileModel.SEO_Keywords = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[41]).Trim(); //keywords
                        mobile.MobileModel.SEO_OgTitle = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[42]).Trim(); //og_title
                        mobile.MobileModel.SEO_OgDescription = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[43]).Trim(); //og_description

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[44]))) //Status
                        {
                            mobile.MobileModel.Status = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[44]).Trim(); //Status
                        }
                        else
                        {
                            mobile.MobileModel.Status = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[45]))) //Pinpack-URL
                        {
                            mobile.MobileModel.PinpackURL = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[45]).Trim(); //Pinpack-URL
                        }
                        else if (pinPackUrl != "")
                        {
                            mobile.MobileModel.PinpackURL = pinPackUrl;
                        }
                        else
                        {
                            mobile.MobileModel.PinpackURL = emptyDataName;
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[46]))) //Gtin
                        {
                            mobile.MobileModel.Gtin = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[46]).Trim(); //Gtin
                        }
                        else
                        {
                            mobile.MobileModel.Gtin = "0";
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[47]))) //Gtin13
                        {
                            mobile.MobileModel.Gtin13 = Convert.ToString(excelData.Tables[0].Rows[row].ItemArray[47]).Trim(); //Gtin13
                        }
                        else
                        {
                            mobile.MobileModel.Gtin13 = "0";
                        }

                        mobiles.Add(mobile);
                    }
                }

                var test = mobiles;

                //Update different brandnames of mobiles according to db brand names
                foreach (Mobile mobile in mobiles)
                {
                    if (mobile.MobileBrand != null && !string.IsNullOrEmpty(mobile.MobileBrand.MobileBrandName))
                    {
                        //if (mobile.MobileBrand.MobileBrandName.ToLower().Trim() == "digit")
                        //{
                        //    mobile.MobileBrand.MobileBrandName = "Jazz Digit";
                        //}
                        //else 

                        if (mobile.MobileBrand.MobileBrandName.ToLower().Trim() == "vgo-tel")
                        {
                            mobile.MobileBrand.MobileBrandName = "Vgo Tel";
                        }
                    }
                }

                //Exclude discontinued Products
                List<int> discontinuedProductIdList = mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "discontinued")
                                                .Select(y => y.MobileModel.ProductId).ToList();

                if (discontinuedProductIdList.Count > 0)
                {
                    DeleteDiscontinuedImagesFolder(discontinuedProductIdList);

                    mobiles.RemoveAll(r => r.MobileModel.Status.ToLower().Trim() == "discontinued");
                }
                //End Exclude discontinued Products

                //Update status according to pinpack status.
                mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "live").ToList().ForEach(x => x.MobileModel.Status = "InStock");
                mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "launched").ToList().ForEach(x => x.MobileModel.Status = "InStock");

                mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "rumored").ToList().ForEach(x => x.MobileModel.Status = "Rumored");
                mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "coming soon").ToList().ForEach(x => x.MobileModel.Status = "ComingSoon");
                mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "in stock").ToList().ForEach(x => x.MobileModel.Status = "InStock");
                mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "out of stock").ToList().ForEach(x => x.MobileModel.Status = "OutOfStock");
                mobiles.Where(x => x.MobileModel.Status.ToLower().Trim().StartsWith("com")).ToList().ForEach(x => x.MobileModel.Status = "ComingSoon");

                #region Update existing mobile data

                List<int> newlyAddedComingSoonProducts = null;
                List<int> newlyAddedRumoredProducts = null;
                List<int> newlyAddedLiveProducts = null;
                List<Mobile> finalAddUpdateList = null;
                List<int> updatedProductsByURL = null;
                List<int> newlyAddedOutOfStockProducts = null;

                if (mobiles.Count > 0)
                {
                    List<int> updatedLiveProducts = new List<int>();
                    List<int> comingSoonToLiveProducts = new List<int>();
                    List<int> rumoredToLiveProducts = new List<int>();
                    newlyAddedComingSoonProducts = new List<int>();
                    newlyAddedRumoredProducts = new List<int>();
                    newlyAddedOutOfStockProducts = new List<int>();

                    //Case 1
                    //Get live products from db and check if price and other attributes values are updated in new crowled products from priceoye.pk excel data
                    List<MobileProduct> liveProductsFromDb = _repo.GetAllDevicesByStatus(1);
                    List<Mobile> liveProductsFromExcel = mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "instock" &&
                                                      (string.IsNullOrEmpty(x.MobileModel.PinpackURL) ||
                                                      x.MobileModel.PinpackURL.Trim().ToLower() == "n/a")).ToList();

                    if (liveProductsFromDb != null && liveProductsFromDb.Count > 0 && liveProductsFromExcel != null && liveProductsFromExcel.Count > 0)
                    {
                        updatedLiveProducts = GetUpdatedLiveProducts(liveProductsFromDb, liveProductsFromExcel);

                        if (updatedLiveProducts != null && updatedLiveProducts.Count > 0)
                        {
                            DeleteDiscontinuedImagesFolder(updatedLiveProducts);
                        }
                    }

                    //Case 2
                    //Get coming soon products from db and check if status changed to live in live excel products
                    List<MobileProduct> comingSoonProductsFromDb = _repo.GetAllDevicesByStatus(2);
                    liveProductsFromExcel = liveProductsFromExcel.Where(x => !updatedLiveProducts.Contains(x.MobileModel.SNo)).ToList();
                    if (comingSoonProductsFromDb != null && comingSoonProductsFromDb.Count > 0 && liveProductsFromExcel != null && liveProductsFromExcel.Count > 0)
                    {
                        comingSoonToLiveProducts = GetStatusUpdateToLiveProducts(comingSoonProductsFromDb, liveProductsFromExcel);
                    }

                    //Case 3
                    //Get rumored products from db and check if status changed to live in live excel products
                    List<MobileProduct> rumoredProductsFromDb = _repo.GetAllDevicesByStatus(3);
                    liveProductsFromExcel = liveProductsFromExcel.Where(x => !comingSoonToLiveProducts.Contains(x.MobileModel.SNo)).ToList();
                    if (rumoredProductsFromDb != null && rumoredProductsFromDb.Count > 0 && liveProductsFromExcel != null && liveProductsFromExcel.Count > 0)
                    {
                        rumoredToLiveProducts = GetStatusUpdateToLiveProducts(rumoredProductsFromDb, liveProductsFromExcel);
                    }

                    //Case 4
                    //Get coming soon products from db and check for new coming soon products in excel for insertion
                    List<Mobile> comingSoonProductsFromExcel = mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "comingsoon").ToList();
                    newlyAddedComingSoonProducts = GetNewlyAddedComingSoonProducts(comingSoonProductsFromDb, liveProductsFromDb, rumoredProductsFromDb, comingSoonProductsFromExcel);

                    //Case 5
                    //Get rumored products from db and check for new rumored products in excel for insertion
                    List<Mobile> rumoredProductsFromExcel = mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "rumored").ToList();
                    newlyAddedRumoredProducts = GetNewlyAddedRumoredProducts(rumoredProductsFromDb, liveProductsFromDb, comingSoonProductsFromDb, rumoredProductsFromExcel);

                    //Case 6
                    //Get live products from db and check for new live products in excel for insertion
                    List<Mobile> directLiveProductsFromExcel = mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "instock").ToList();
                    newlyAddedLiveProducts = GetNewlyAddedLiveProducts(rumoredProductsFromDb, liveProductsFromDb, comingSoonProductsFromDb, directLiveProductsFromExcel);

                    //Case 7 //added on 2022-10-31
                    //Get out of stock products from db and check for new out of stock products in excel for insertion
                    List<Mobile> directOutOfStockProductsFromExcel = mobiles.Where(x => x.MobileModel.Status.ToLower().Trim() == "outofstock").ToList();
                    List<MobileProduct> outOfStockProductsFromDb = _repo.GetAllDevicesByStatus(4);
                    newlyAddedOutOfStockProducts = GetNewlyAddedOutOfStockProducts(rumoredProductsFromDb, liveProductsFromDb, comingSoonProductsFromDb, directOutOfStockProductsFromExcel, outOfStockProductsFromDb);

                    //Case 8
                    //Get products with pinpack URL for updation
                    List<Mobile> existingPinapckProductsFromExcel = mobiles.Where(x => !string.IsNullOrEmpty(x.MobileModel.PinpackURL) && x.MobileModel.PinpackURL.Trim().ToLower() != "n/a").ToList();

                    if (existingPinapckProductsFromExcel != null && existingPinapckProductsFromExcel.Count > 0)
                    {
                        updatedProductsByURL = new List<int>();
                        updatedProductsByURL = existingPinapckProductsFromExcel.Select(x => Convert.ToInt32(x.MobileModel.SNo)).ToList();

                        if (updatedProductsByURL != null && updatedProductsByURL.Count > 0)
                        {
                            List<string> productURLs = existingPinapckProductsFromExcel.Select(x => x.MobileModel.PinpackURL).Distinct().ToList();
                            List<string> imagePaths = _repo.GetProductImagePath(productURLs);

                            if (imagePaths != null && imagePaths.Count > 0)
                            {
                                for (int i = 0; i < imagePaths.Count; i++)
                                {
                                    imagePaths[i] = imagesDstFolderPath + "\\" + imagePaths[i];
                                }
                            }
                            if (!isBulk)
                            {
                                DeletedImagesOnServer(imagePaths);
                            }

                        }
                    }

                    finalAddUpdateList = new List<Mobile>();

                    List<Mobile> updatedExcelProducts = mobiles.Where(x => updatedLiveProducts.Contains(x.MobileModel.SNo)).ToList();
                    finalAddUpdateList.AddRange(updatedExcelProducts);

                    List<Mobile> comingSoonToLiveExcelProducts = mobiles.Where(x => comingSoonToLiveProducts.Contains(x.MobileModel.SNo)).ToList();
                    finalAddUpdateList.AddRange(comingSoonToLiveExcelProducts);

                    if (rumoredToLiveProducts != null)
                    {
                        List<Mobile> rumoredToLiveExcelProducts = mobiles.Where(x => rumoredToLiveProducts.Contains(x.MobileModel.SNo)).ToList();
                        finalAddUpdateList.AddRange(rumoredToLiveExcelProducts);
                    }

                    if (newlyAddedComingSoonProducts != null)
                    {
                        List<Mobile> newComingSoonProducts = mobiles.Where(x => newlyAddedComingSoonProducts.Contains(x.MobileModel.SNo)).ToList();
                        finalAddUpdateList.AddRange(newComingSoonProducts);
                    }

                    if (newlyAddedRumoredProducts != null)
                    {
                        List<Mobile> newRumoredProducts = mobiles.Where(x => newlyAddedRumoredProducts.Contains(x.MobileModel.SNo)).ToList();
                        finalAddUpdateList.AddRange(newRumoredProducts);
                    }

                    if (newlyAddedLiveProducts != null)
                    {
                        List<Mobile> newLiveProducts = mobiles.Where(x => newlyAddedLiveProducts.Contains(x.MobileModel.SNo)).ToList();
                        finalAddUpdateList.AddRange(newLiveProducts);
                    }
                    //added on 2022-10-31
                    if (newlyAddedOutOfStockProducts != null)
                    {
                        List<Mobile> newOutOfStockProducts = mobiles.Where(x => newlyAddedOutOfStockProducts.Contains(x.MobileModel.SNo)).ToList();
                        finalAddUpdateList.AddRange(newOutOfStockProducts);
                    }

                    if (updatedProductsByURL != null)
                    {
                        List<Mobile> newUpdatedProducts = mobiles.Where(x => updatedProductsByURL.Contains(x.MobileModel.SNo)).ToList();
                        finalAddUpdateList.AddRange(newUpdatedProducts);
                    }

                    if (finalAddUpdateList.Count > 0)
                    {
                        List<int> addUpdatedProductIds = finalAddUpdateList.Select(x => x.MobileModel.ProductId).ToList();
                        DeleteUnChangedImagesFolders(addUpdatedProductIds);
                    }

                    mobiles = new List<Mobile>();
                    mobiles = finalAddUpdateList;

                }

                #endregion

                List<ProductImage> productImages = null;

                #region Image resize and conversion      
                if (!isBulk)
                {
                    Logger.Log("Creating Final Images");
                    if (mobiles != null && mobiles.Count > 0)
                    {
                        InsertMissingImageInFolders(mobiles);

                        //Rename images according to color and generate cover image

                        mobiles = RenameImagesInOneFolder(mobiles);
                        productImages = new List<ProductImage>();

                        //Change extention to webp
                        for (int i = 0; i < mobiles.Count; i++)
                        {
                            //if (mobiles[i].MobileModel != null && mobiles[i].MobileModel.Images != null && mobiles[i].MobileModel.Images.Count > 0)
                            //{
                            //    for (int j = 0; j < mobiles[i].MobileModel.Images.Count; j++)
                            //    {
                            //        mobiles[i].MobileModel.Images[j] = Path.GetFileNameWithoutExtension(mobiles[i].MobileModel.Images[j]) + ".webp";
                            //    }
                            //}

                            if (mobiles[i].MobileModel != null && mobiles[i].MobileModel.MobileImages != null && mobiles[i].MobileModel.MobileImages.Count > 0)
                            {
                                for (int j = 0; j < mobiles[i].MobileModel.MobileImages.Count; j++)
                                {
                                    mobiles[i].MobileModel.MobileImages[j].ImagePath = Path.GetFileNameWithoutExtension(mobiles[i].MobileModel.MobileImages[j].ImagePath) + ".webp";

                                    // DataLayer.StateLoge("Change extention to webp for img" + (j + 1) + " = " + mobiles[i].MobileModel.MobileImages[j].ImagePath);

                                    //string base64Image = Convert.ToBase64String(byteArray);

                                    if (j == 0)
                                    {
                                        productImages.Add(new ProductImage
                                        {
                                            ByteCode = System.IO.File.ReadAllBytes(imagesDstFolderPath + "//" + mobiles[i].MobileModel.MobileImages[j].ImagePath),
                                            Uri = Path.GetFileNameWithoutExtension(mobiles[i].MobileModel.MobileImages[j].ImagePath) + "_cover",
                                            Extension = Path.GetExtension(mobiles[i].MobileModel.MobileImages[j].ImagePath)
                                        });
                                    }

                                    productImages.Add(new ProductImage
                                    {
                                        ByteCode = System.IO.File.ReadAllBytes(imagesDstFolderPath + "//" + mobiles[i].MobileModel.MobileImages[j].ImagePath),
                                        Uri = Path.GetFileNameWithoutExtension(mobiles[i].MobileModel.MobileImages[j].ImagePath),
                                        Extension = Path.GetExtension(mobiles[i].MobileModel.MobileImages[j].ImagePath)
                                    });
                                }
                            }
                        }

                    }
                }

                #endregion

                #region SEO tags generation

                //Seo tags should only be done for new products
                List<int> newlyAddedProductIds = new List<int>();

                if (newlyAddedComingSoonProducts != null && newlyAddedComingSoonProducts.Count > 0)
                {
                    newlyAddedProductIds.AddRange(newlyAddedComingSoonProducts);
                }

                if (newlyAddedRumoredProducts != null && newlyAddedRumoredProducts.Count > 0)
                {
                    newlyAddedProductIds.AddRange(newlyAddedRumoredProducts);
                }

                if (updatedProductsByURL != null && updatedProductsByURL.Count > 0)
                {
                    newlyAddedProductIds.AddRange(updatedProductsByURL);
                    newlyAddedProductIds = newlyAddedProductIds.Distinct().ToList();
                }

                if (newlyAddedLiveProducts != null && newlyAddedLiveProducts.Count > 0)
                {
                    newlyAddedProductIds.AddRange(newlyAddedLiveProducts);
                    newlyAddedProductIds = newlyAddedProductIds.Distinct().ToList();
                }

                if (newlyAddedProductIds.Count > 0)
                {
                    List<int> newProductIds = mobiles.Where(x => newlyAddedProductIds.Contains(x.MobileModel.SNo)).Select(x => x.MobileModel.ProductId).ToList();
                    mobiles = SetSEODetails(mobiles, newProductIds);
                    Logger.Log("SEO details created for Newly added mobile.");
                }



                //if (newlyAddedProductIds.Count > 0)
                //{
                //    List<int> newProductIds = mobiles.Where(x => newlyAddedProductIds.Contains(x.MobileModel.SNo)).Select(x => x.MobileModel.ProductId).ToList();
                //    mobiles = SetSEODetails(mobiles, newProductIds);
                //}
                //else if (newlyAddedLiveProducts.Count > 0)
                //{
                //    List<int> newProductIds = mobiles.Where(x => newlyAddedLiveProducts.Contains(x.MobileModel.SNo)).Select(x => x.MobileModel.ProductId).ToList();
                //    mobiles = SetSEODetails(mobiles, newProductIds);
                //}

                #endregion

                if (mobiles.Any(x => !string.IsNullOrEmpty(x.MobileModel.PinpackURL) && x.MobileModel.PinpackURL.Trim().ToLower() != "n/a"))
                {
                    List<Mobile> pinpackURLProducts = mobiles.Where(x => !string.IsNullOrEmpty(x.MobileModel.PinpackURL)).ToList();

                    for (int i = 0; i < pinpackURLProducts.Count; i++)
                    {
                        mobiles[i].MobileModel.MobileModelName = pinpackURLProducts[i].MobileModel.PinpackURL
                                                                 .Replace("https://pinpack.pk/", "").Replace("-price-in-pakistan/", "")
                                                                 .Replace("-", " ").Replace("/", "");
                    }
                }

                if (mobiles != null && mobiles.Count > 0)
                {
                    ////DataLayer.StateLoge("before data insertion in Pinpack DB at: " + System.DateTime.Now);
                    ////DataLayer.StateLoge("Image count = " + mobiles[0].MobileModel.MobileImages.Count);

                    //Handle issue of different colors of variants by taking max colors 
                    if (mobiles.Count > 0 && mobiles.Any(x => x.MobileModel.Status.ToLower().Trim() == "instock"))
                    {
                        int maxImages = 0;
                        int index = 0;

                        for (int i = 0; i < mobiles.Count; i++)
                        {
                            if (mobiles[i].MobileModel != null &&
                                mobiles[i].MobileModel.MobileImages != null &&
                                mobiles[i].MobileModel.MobileImages.Count > maxImages)
                            {
                                maxImages = mobiles[i].MobileModel.MobileImages.Count;
                                index = i;
                            }
                        }

                        if (index > 0)
                        {
                            mobiles[0].MobileModel.MobileImages = mobiles[index].MobileModel.MobileImages;
                        }
                    }

                    //DataLayer.InsertMobileDataInDb(mobiles, isBulk);

                    Result result = _repo.InsertMobileDataInDb(mobiles, isBulk);
                    Logger.Log("Mobile Data is inserted in pinpack data base");
                    if (result != null)
                    {
                        if (result.StatusId > 0)
                        {
                            Logger.Log("Data Inserted in pinpack data base.");
                        }
                        else
                        {
                            Logger.Log("Some error has occured while inserting data in Pinpack DB.");
                        }
                    }

                    //DataLayer.StateLoge("Mobile Data Inserted in DB at: " + System.DateTime.Now);


                    //Insert in cello db - aamir
                    foreach (var item in mobiles)
                    {
                        //item.MobileModel.Status = "OutOfStock";
                        //item.MobileModel.ActualPrice = item.MobileModel.ActualPrice * 1.15;

                        double celloPriceIncrement = 1;// Convert.ToDouble(ConfigurationManager.AppSettings["CelloPriceIncrement"]);
                        item.MobileModel.ActualPrice = item.MobileModel.ActualPrice * celloPriceIncrement;
                    }

                    if (newlyAddedProductIds.Count > 0)
                    {
                        List<int> newProductIds = mobiles.Where(x => newlyAddedProductIds.Contains(x.MobileModel.SNo)).Select(x => x.MobileModel.ProductId).ToList();
                        mobiles = SetSEODetails_Cello(mobiles, newProductIds);
                        Logger.Log("SEO details updated for Cello website.");
                    }

                    _repo.InsertCelloMobileDataInDb(mobiles, isBulk);
                    Logger.Log("Mobile Data Inserted in Cello DB");

                    //Uploading Images on Cello Server 

                    if (productImages != null && productImages.Count > 0)
                    {
                        var result_ = UploadImagesOnCelloServer(productImages);
                        Logger.Log("Mobiles Images are uploaded on Cello server");
                    }

                    //End insertion
                }
                else
                {
                    //DataLayer.StateLoge("Mobile Data is null at: " + System.DateTime.Now);
                }
            }
            catch (Exception)
            {
                throw;
            }
        }
        private string GetSlimness(string phoneDmensions)
        {
            string slimness = string.Empty;
            Match matchingWord = Regex.Match(phoneDmensions, @"(mm|inches|in)\b");
            if (matchingWord.Success && matchingWord.Groups.Count > 0)
            {
                string[] matchedArray = phoneDmensions.Split(new[] { matchingWord.Groups[0].Value }, StringSplitOptions.None);
                if (matchedArray.Length > 1)
                {
                    var matchedDimensions = matchedArray[0].Split('x');
                    if (matchedDimensions.Length > 0)
                    {
                        slimness = matchedDimensions[matchedDimensions.Length - 1] + " " + matchingWord.Groups[0].Value;
                    }
                }
            }

            return slimness;
        }
        private bool DeleteDiscontinuedImagesFolder(List<int> productIdList)
        {
            bool status = true;

            try
            {
                DirectoryInfo dirInfo = new DirectoryInfo(imagesSrcFolderPath);
                DirectoryInfo[] folders = dirInfo.GetDirectories();

                foreach (DirectoryInfo folder in folders)
                {
                    if (productIdList.Any(x => x == Convert.ToInt32(folder.Name)))
                    {
                        System.IO.Directory.Delete(folder.FullName, true);
                    }
                }
            }
            catch (Exception ex)
            {
                status = false;
            }

            return status;
        }
        private List<int> GetUpdatedLiveProducts(List<MobileProduct> liveProductsFromDb, List<Mobile> liveProductsFromExcel)
        {
            if (liveProductsFromDb == null || (liveProductsFromDb != null && liveProductsFromDb.Count == 0)) return null;

            List<int> updatedExcelSNo = new List<int>();
            string excelProductName = string.Empty;
            string excelInternalMemory = string.Empty;
            string excelRamMemory = string.Empty;
            string excelProductURL = string.Empty;
            string dbProduct_Url_Slug = string.Empty;
            double excelRetailPrice = 0;

            //Excel 's retail price is used as actual price in db

            try
            {
                foreach (Mobile excelProd in liveProductsFromExcel)
                {
                    if (excelProd.MobileModel != null && !string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName))
                    {
                        if (!string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName.ToLower().Trim()))
                        {
                            excelProductName = excelProd.MobileModel.MobileModelName.ToLower().Trim();
                        }
                        else
                        {
                            excelProductName = "";
                        }

                        if (excelProd.MobileMemory != null)
                        {
                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantInternalMemory))
                            {
                                excelInternalMemory = excelProd.MobileModel.VariantInternalMemory.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelInternalMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantRAM))
                            {
                                excelRamMemory = excelProd.MobileModel.VariantRAM.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelRamMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.ProductURL))
                            {
                                //https://priceoye.pk/mobiles/samsung/samsung-galaxy-s21-fe
                                var temp = excelProd.MobileModel.ProductURL.ToLower().Trim().Split('/').ToList();

                                if (temp.Count > 0)
                                {
                                    excelProductURL = temp[temp.Count - 1].Trim();
                                }
                                else
                                {
                                    excelProductURL = "";
                                }
                            }
                        }
                        excelRetailPrice = excelProd.MobileModel.ActualPrice;

                        var dbProduct = liveProductsFromDb.FirstOrDefault(x => x.URL_Slug.ToLower().Trim().Equals(excelProductURL));
                        if (dbProduct != null)
                        {
                            dbProduct_Url_Slug = dbProduct.URL_Slug;
                        }

                        var updatedDbProducts = liveProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                        (x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName == excelInternalMemory) &&
                        (x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName == excelRamMemory)).ToList();

                        if (updatedDbProducts.Count > 0)
                        {
                            if (updatedDbProducts[0].MobileVariant.ActualPrice != excelRetailPrice)
                            {
                                updatedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }
                        }
                    }
                }//end foreach

                updatedExcelSNo = updatedExcelSNo.Distinct().ToList();
            }
            catch (Exception ex)
            {

            }

            return updatedExcelSNo;
        }
        private List<int> GetStatusUpdateToLiveProducts(List<MobileProduct> comingSoonProductsFromDb, List<Mobile> liveProductsFromExcel)
        {
            if (comingSoonProductsFromDb == null || (comingSoonProductsFromDb != null && comingSoonProductsFromDb.Count == 0)) return null;

            List<int> updatedExcelSNo = new List<int>();
            string excelProductName = string.Empty;
            string excelInternalMemory = string.Empty;
            string excelRamMemory = string.Empty;
            string excelProductURL = string.Empty;
            string excelProductStatus = string.Empty;
            string dbProduct_Url_Slug = string.Empty;
            bool isOtherStatusFound = false;

            try
            {
                foreach (Mobile excelProd in liveProductsFromExcel)
                {
                    isOtherStatusFound = false;

                    if (excelProd.MobileModel != null && !string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName))
                    {
                        if (!string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName.ToLower().Trim()))
                        {
                            excelProductName = excelProd.MobileModel.MobileModelName.ToLower().Trim();
                        }
                        else
                        {
                            excelProductName = "0";
                        }

                        if (excelProd.MobileModel != null)
                        {
                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantInternalMemory))
                            {
                                excelInternalMemory = excelProd.MobileModel.VariantInternalMemory.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelInternalMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantRAM))
                            {
                                excelRamMemory = excelProd.MobileModel.VariantRAM.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelRamMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.ProductURL))
                            {
                                //https://priceoye.pk/mobiles/samsung/samsung-galaxy-s21-fe
                                var temp = excelProd.MobileModel.ProductURL.ToLower().Trim().Split('/').ToList();

                                if (temp.Count > 0)
                                {
                                    excelProductURL = temp[temp.Count - 1].Trim();
                                }
                                else
                                {
                                    excelProductURL = "";
                                }
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.Status))
                            {
                                excelProductStatus = excelProd.MobileModel.Status.ToLower().Trim();
                            }
                            else
                            {
                                excelProductStatus = "";
                            }
                        }

                        //Busines Rules
                        //1. Match products by product name if product name is simple text. 
                        //2. If product name contains comma, bracket etc.. then match by url.
                        //3. Coming soon/rumored product whose status is live now should exists in db with that status.

                        if (ContainSimpleText(excelProductName))
                        {
                            var comingSoon_ByName = comingSoonProductsFromDb.Where(x => x.ProductName.ToLower().Trim().Equals(excelProductName)).ToList();
                            if (comingSoon_ByName.Count > 0)
                            {
                                isOtherStatusFound = true;

                                dbProduct_Url_Slug = comingSoon_ByName[0].URL_Slug;
                            }

                            if (isOtherStatusFound)
                            {
                                var updatedDbProducts = comingSoonProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                               (x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName == excelInternalMemory) &&
                               (x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName == excelRamMemory) &&
                               excelProductStatus.ToLower().Trim().Equals("instock")).ToList();

                                if (updatedDbProducts.Count > 0)
                                {
                                    updatedExcelSNo.Add(excelProd.MobileModel.SNo);
                                }
                            }
                        }
                        else
                        {
                            var comingSoon_ByURL = comingSoonProductsFromDb.Where(x => x.URL_Slug.ToLower().Trim().Equals(excelProductURL)).ToList();
                            if (comingSoon_ByURL.Count > 0)
                            {
                                isOtherStatusFound = true;

                                dbProduct_Url_Slug = comingSoon_ByURL[0].URL_Slug;
                            }

                            if (isOtherStatusFound)
                            {
                                var updatedDbProducts = comingSoonProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                               (x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName == excelInternalMemory) &&
                               (x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName == excelRamMemory) &&
                               excelProductStatus.ToLower().Trim().Equals("instock")).ToList();

                                if (updatedDbProducts.Count > 0)
                                {
                                    updatedExcelSNo.Add(excelProd.MobileModel.SNo);
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {

            }

            return updatedExcelSNo;
        }
        private bool ContainSimpleText(string productName)
        {
            var regexItem = new Regex("^[a-zA-Z0-9 ]*$");
            return regexItem.IsMatch(productName);
        }
        private List<int> GetNewlyAddedComingSoonProducts(List<MobileProduct> comingSoonProductsFromDb, List<MobileProduct> liveProductsFromDb, List<MobileProduct> rumoredProductsFromDb, List<Mobile> comingSoonProductsFromExcel)
        {
            if (comingSoonProductsFromExcel == null || (comingSoonProductsFromExcel != null && comingSoonProductsFromExcel.Count == 0)) return null;

            if (rumoredProductsFromDb == null) rumoredProductsFromDb = new List<MobileProduct>();
            if (comingSoonProductsFromDb == null) comingSoonProductsFromDb = new List<MobileProduct>();
            if (liveProductsFromDb == null) liveProductsFromDb = new List<MobileProduct>();

            List<int> newlyAddedExcelSNo = new List<int>();
            string excelProductName = string.Empty;
            string excelInternalMemory = string.Empty;
            string excelRamMemory = string.Empty;
            string excelProductURL = string.Empty;
            string dbProduct_Url_Slug = string.Empty;
            double excelRetailPrice = 0;

            try
            {
                foreach (Mobile excelProd in comingSoonProductsFromExcel)
                {
                    if (excelProd.MobileModel != null && !string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName))
                    {
                        if (!string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName.ToLower().Trim()))
                        {
                            excelProductName = excelProd.MobileModel.MobileModelName.ToLower().Trim();
                        }
                        else
                        {
                            excelProductName = "";
                        }

                        if (excelProd.MobileMemory != null)
                        {
                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantInternalMemory))
                            {
                                excelInternalMemory = excelProd.MobileModel.VariantInternalMemory.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelInternalMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantRAM))
                            {
                                excelRamMemory = excelProd.MobileModel.VariantRAM.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelRamMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.ProductURL))
                            {
                                //https://priceoye.pk/mobiles/samsung/samsung-galaxy-s21-fe
                                var temp = excelProd.MobileModel.ProductURL.ToLower().Trim().Split('/').ToList();

                                if (temp.Count > 0)
                                {
                                    excelProductURL = temp[temp.Count - 1].Trim();
                                }
                                else
                                {
                                    excelProductURL = "";
                                }
                            }
                        }
                        excelRetailPrice = excelProd.MobileModel.ActualPrice;

                        var dbProduct = comingSoonProductsFromDb.FirstOrDefault(x => x.URL_Slug.ToLower().Trim().Equals(excelProductURL));
                        if (dbProduct != null)
                        {
                            dbProduct_Url_Slug = dbProduct.URL_Slug;
                        }

                        //Busines Rules
                        //1. Match products by product name if product name is simple text. 
                        //2. If product name contains comma, bracket etc... then match by both product Name and url.
                        //3. Coming soon product should not exists in db with any other statuses i.e live, rumored and coming soon.

                        if (ContainSimpleText(excelProductName))
                        {
                            var comingSoon_ByProductName = comingSoonProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon")).ToList();

                            var live_ByProductName = liveProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();

                            var rumored_ByProductName = rumoredProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored")).ToList();

                            if (comingSoon_ByProductName.Count == 0 && live_ByProductName.Count == 0 && rumored_ByProductName.Count == 0)
                            {
                                newlyAddedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }
                        }
                        else
                        {
                            var comingSoon_ByProductName = comingSoonProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                           (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon")).ToList();

                            var live_ByProductName = liveProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();

                            var rumored_ByProductName = rumoredProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored")).ToList();


                            var comingSoon_ByURL = comingSoonProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                                (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon")).ToList();

                            var live_ByURL = liveProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();

                            var rumored_ByURL = rumoredProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored")).ToList();

                            if ((comingSoon_ByProductName.Count == 0 && live_ByProductName.Count == 0 && rumored_ByProductName.Count == 0) &&
                                (comingSoon_ByURL.Count == 0 && live_ByURL.Count == 0 && rumored_ByURL.Count == 0))
                            {
                                newlyAddedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }
                        }
                    }
                }

                newlyAddedExcelSNo = newlyAddedExcelSNo.Distinct().ToList();
            }
            catch (Exception ex)
            {

            }

            return newlyAddedExcelSNo;
        }
        private List<int> GetNewlyAddedRumoredProducts(List<MobileProduct> rumoredProductsFromDb, List<MobileProduct> liveProductsFromDb, List<MobileProduct> comingSoonProductsFromDb, List<Mobile> productsFromExcel)
        {
            if (rumoredProductsFromDb == null || (rumoredProductsFromDb != null && productsFromExcel.Count == 0)) return null;

            List<int> newlyAddedExcelSNo = new List<int>();
            string excelProductName = string.Empty;
            string excelInternalMemory = string.Empty;
            string excelRamMemory = string.Empty;
            string excelProductURL = string.Empty;
            string dbProduct_Url_Slug = string.Empty;
            double excelRetailPrice = 0;

            try
            {
                foreach (Mobile excelProd in productsFromExcel)
                {
                    if (excelProd.MobileModel != null && !string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName))
                    {
                        if (!string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName.ToLower().Trim()))
                        {
                            excelProductName = excelProd.MobileModel.MobileModelName.ToLower().Trim();
                        }
                        else
                        {
                            excelProductName = "";
                        }

                        if (excelProd.MobileMemory != null)
                        {
                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantInternalMemory))
                            {
                                excelInternalMemory = excelProd.MobileModel.VariantInternalMemory.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelInternalMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantRAM))
                            {
                                excelRamMemory = excelProd.MobileModel.VariantRAM.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelRamMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.ProductURL))
                            {
                                //https://priceoye.pk/mobiles/samsung/samsung-galaxy-s21-fe
                                var temp = excelProd.MobileModel.ProductURL.ToLower().Trim().Split('/').ToList();

                                if (temp.Count > 0)
                                {
                                    excelProductURL = temp[temp.Count - 1].Trim();
                                }
                                else
                                {
                                    excelProductURL = "";
                                }
                            }
                        }
                        excelRetailPrice = excelProd.MobileModel.ActualPrice;

                        var dbProduct = rumoredProductsFromDb.FirstOrDefault(x => x.URL_Slug.ToLower().Trim().Equals(excelProductURL));
                        if (dbProduct != null)
                        {
                            dbProduct_Url_Slug = dbProduct.URL_Slug;
                        }

                        //Busines Rules
                        //1. Match products by product name if product name is simple text. 
                        //2. If product name contains comma, bracket etc... then match by both product Name and url.
                        //3. Rumored product should not exists in db with any other statuses i.e live, rumored and coming soon.

                        if (ContainSimpleText(excelProductName))
                        {
                            var comingSoon_ByProductName = comingSoonProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon")).ToList();

                            var live_ByProductName = liveProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();

                            var rumored_ByProductName = rumoredProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored")).ToList();

                            if (comingSoon_ByProductName.Count == 0 && live_ByProductName.Count == 0 && rumored_ByProductName.Count == 0)
                            {
                                newlyAddedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }
                        }
                        else
                        {
                            var comingSoon_ByProductName = comingSoonProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon")).ToList();

                            var live_ByProductName = liveProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();

                            var rumored_ByProductName = rumoredProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored")).ToList();


                            var comingSoon_ByURL = comingSoonProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                               (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon")).ToList();

                            var live_ByURL = liveProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();

                            var rumored_ByURL = rumoredProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored")).ToList();

                            if ((comingSoon_ByProductName.Count == 0 && live_ByProductName.Count == 0 && rumored_ByProductName.Count == 0) &&
                                (comingSoon_ByURL.Count == 0 && live_ByURL.Count == 0 && rumored_ByURL.Count == 0))
                            {
                                newlyAddedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }
                        }
                    }
                }

                newlyAddedExcelSNo = newlyAddedExcelSNo.Distinct().ToList();
            }
            catch (Exception ex)
            {

            }

            return newlyAddedExcelSNo;
        }
        private List<int> GetNewlyAddedLiveProducts(List<MobileProduct> rumoredProductsFromDb, List<MobileProduct> liveProductsFromDb, List<MobileProduct> comingSoonProductsFromDb, List<Mobile> directLiveProductsFromExcel)
        {
            if (directLiveProductsFromExcel.Count == 0) return null;

            List<int> newlyAddedExcelSNo = new List<int>();
            string excelProductName = string.Empty;
            string excelInternalMemory = string.Empty;
            string excelRamMemory = string.Empty;
            string excelProductURL = string.Empty;
            string dbProduct_Url_Slug = string.Empty;
            double excelRetailPrice = 0;

            try
            {
                foreach (Mobile excelProd in directLiveProductsFromExcel)
                {
                    if (excelProd.MobileModel != null && !string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName))
                    {
                        if (!string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName.ToLower().Trim()))
                        {
                            excelProductName = excelProd.MobileModel.MobileModelName.ToLower().Trim();
                        }
                        else
                        {
                            excelProductName = "";
                        }

                        if (excelProd.MobileMemory != null)
                        {
                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantInternalMemory))
                            {
                                excelInternalMemory = excelProd.MobileModel.VariantInternalMemory.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelInternalMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantRAM))
                            {
                                excelRamMemory = excelProd.MobileModel.VariantRAM.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelRamMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.ProductURL))
                            {
                                //https://priceoye.pk/mobiles/samsung/samsung-galaxy-s21-fe
                                var temp = excelProd.MobileModel.ProductURL.ToLower().Trim().Split('/').ToList();

                                if (temp.Count > 0)
                                {
                                    excelProductURL = temp[temp.Count - 1].Trim();
                                }
                                else
                                {
                                    excelProductURL = "";
                                }
                            }
                        }
                        excelRetailPrice = excelProd.MobileModel.ActualPrice;

                        //Busines Rules
                        //1. Match products by product name if product name is simple text. 
                        //2. If product name contains comma, bracket etc... then match by both product Name and url.
                        //3. Rumored product should not exists in db with any other statuses i.e live, rumored and coming soon.

                        List<MobileProduct> comingSoon_ByProductName = null;
                        if (comingSoonProductsFromDb != null && comingSoonProductsFromDb.Count > 0)
                        {
                            comingSoon_ByProductName = comingSoonProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                        (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon")).ToList();
                        }

                        List<MobileProduct> live_ByProductName = null;
                        if (liveProductsFromDb != null && liveProductsFromDb.Count > 0)
                        {
                            live_ByProductName = liveProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();
                        }

                        List<MobileProduct> rumored_ByProductName = null;
                        if (rumoredProductsFromDb != null && rumoredProductsFromDb.Count > 0)
                        {
                            rumored_ByProductName = rumoredProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                        (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored")).ToList();
                        }

                        if (ContainSimpleText(excelProductName))
                        {
                            if ((comingSoon_ByProductName == null || comingSoon_ByProductName != null && comingSoon_ByProductName.Count == 0) &&
                           (live_ByProductName == null || live_ByProductName != null && live_ByProductName.Count == 0) &&
                           (rumored_ByProductName == null || rumored_ByProductName != null && rumored_ByProductName.Count == 0))
                            {
                                newlyAddedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }
                        }
                        else
                        {
                            List<MobileProduct> comingSoon_ByURL = null;
                            if (comingSoonProductsFromDb != null && comingSoonProductsFromDb.Count > 0)
                            {
                                comingSoon_ByURL = comingSoonProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                                (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon")).ToList();
                            }

                            List<MobileProduct> live_ByURL = null;
                            if (liveProductsFromDb != null && liveProductsFromDb.Count > 0)
                            {
                                live_ByURL = liveProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                                (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();
                            }

                            List<MobileProduct> rumored_ByURL = null;
                            if (rumoredProductsFromDb != null && rumoredProductsFromDb.Count > 0)
                            {
                                rumored_ByURL = rumoredProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                                (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored")).ToList();
                            }

                            if ((comingSoon_ByProductName.Count == 0 && live_ByProductName.Count == 0 && rumored_ByProductName.Count == 0) &&
                                (comingSoon_ByURL.Count == 0 && live_ByURL.Count == 0 && rumored_ByURL.Count == 0))
                            {
                                newlyAddedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }

                            if ((comingSoon_ByProductName == null || comingSoon_ByProductName != null && comingSoon_ByProductName.Count == 0) &&
                          (live_ByProductName == null || live_ByProductName != null && live_ByProductName.Count == 0) &&
                          (rumored_ByProductName == null || rumored_ByProductName != null && rumored_ByProductName.Count == 0) &&
                          (comingSoon_ByURL == null || comingSoon_ByURL != null && comingSoon_ByURL.Count == 0) &&
                          (live_ByURL == null || live_ByURL != null && live_ByURL.Count == 0) &&
                          (rumored_ByURL == null || rumored_ByURL != null && rumored_ByURL.Count == 0))
                            {
                                newlyAddedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }
                        }
                    }
                }

                newlyAddedExcelSNo = newlyAddedExcelSNo.Distinct().ToList();
            }
            catch (Exception ex)
            {

            }

            return newlyAddedExcelSNo;
        }
        private List<int> GetNewlyAddedOutOfStockProducts(List<MobileProduct> rumoredProductsFromDb, List<MobileProduct> liveProductsFromDb, List<MobileProduct> comingSoonProductsFromDb, List<Mobile> directOutOfStockProductsFromExcel, List<MobileProduct> outOfStockProductsFromDb)
        {
            if (directOutOfStockProductsFromExcel == null || (directOutOfStockProductsFromExcel != null && directOutOfStockProductsFromExcel.Count == 0)) return null;

            if (rumoredProductsFromDb == null) rumoredProductsFromDb = new List<MobileProduct>();
            if (comingSoonProductsFromDb == null) comingSoonProductsFromDb = new List<MobileProduct>();
            if (liveProductsFromDb == null) liveProductsFromDb = new List<MobileProduct>();

            List<int> newlyAddedExcelSNo = new List<int>();
            string excelProductName = string.Empty;
            string excelInternalMemory = string.Empty;
            string excelRamMemory = string.Empty;
            string excelProductURL = string.Empty;
            string dbProduct_Url_Slug = string.Empty;
            double excelRetailPrice = 0;

            try
            {
                foreach (Mobile excelProd in directOutOfStockProductsFromExcel)
                {
                    if (excelProd.MobileModel != null && !string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName))
                    {
                        if (!string.IsNullOrEmpty(excelProd.MobileModel.MobileModelName.ToLower().Trim()))
                        {
                            excelProductName = excelProd.MobileModel.MobileModelName.ToLower().Trim();
                        }
                        else
                        {
                            excelProductName = "";
                        }

                        if (excelProd.MobileMemory != null)
                        {
                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantInternalMemory))
                            {
                                excelInternalMemory = excelProd.MobileModel.VariantInternalMemory.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelInternalMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.VariantRAM))
                            {
                                excelRamMemory = excelProd.MobileModel.VariantRAM.ToLower().Replace("gb", "").Trim();
                            }
                            else
                            {
                                excelRamMemory = "0";
                            }

                            if (!string.IsNullOrEmpty(excelProd.MobileModel.ProductURL))
                            {
                                //https://priceoye.pk/mobiles/samsung/samsung-galaxy-s21-fe
                                var temp = excelProd.MobileModel.ProductURL.ToLower().Trim().Split('/').ToList();

                                if (temp.Count > 0)
                                {
                                    excelProductURL = temp[temp.Count - 1].Trim();
                                }
                                else
                                {
                                    excelProductURL = "";
                                }
                            }
                        }
                        excelRetailPrice = excelProd.MobileModel.ActualPrice;

                        var dbProduct = rumoredProductsFromDb.FirstOrDefault(x => x.URL_Slug.ToLower().Trim().Equals(excelProductURL));
                        if (dbProduct != null)
                        {
                            dbProduct_Url_Slug = dbProduct.URL_Slug;
                        }

                        //Busines Rules
                        //1. Match products by product name if product name is simple text. 
                        //2. If product name contains comma, bracket etc... then match by both product Name and url.
                        //3. Rumored product should not exists in db with any other statuses i.e live, rumored and coming soon.

                        if (ContainSimpleText(excelProductName))
                        {
                            var comingSoon_ByProductName = comingSoonProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon") &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())).ToList();

                            var live_ByProductName = liveProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock") &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())).ToList();

                            var rumored_ByProductName = rumoredProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored") &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())).ToList();

                            var outOfStock_ByProductName = outOfStockProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "outofstock") &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())).ToList();

                            if (comingSoon_ByProductName.Count == 0 && live_ByProductName.Count == 0 && rumored_ByProductName.Count == 0 &&
                                outOfStock_ByProductName.Count == 0)
                            {
                                newlyAddedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }
                        }
                        else
                        {
                            var comingSoon_ByProductName = comingSoonProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon") &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())).ToList();

                            var live_ByProductName = liveProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName) &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();

                            var rumored_ByProductName = rumoredProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored") &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())).ToList();

                            var outOfStock_ByProductName = rumoredProductsFromDb.Where(x => (x.ProductName.ToLower().Trim().Equals(excelProductName)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "outofstock") &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())).ToList();

                            var comingSoon_ByURL = comingSoonProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                               (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "comingsoon") &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())).ToList();

                            var live_ByURL = liveProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "instock")).ToList();

                            var rumored_ByURL = rumoredProductsFromDb.Where(x => (x.URL_Slug.ToLower().Trim().Equals(excelProductURL)) &&
                            (x.DeviceStatus != null && x.DeviceStatus.DeviceStatusName.ToLower().Trim() == "rumored") &&
                            (x.MobileVariant != null && x.MobileVariant.InternalMemory != null && x.MobileVariant.InternalMemory.InternalMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantInternalMemory.ToLower().Trim()) &&
                            (x.MobileVariant != null && x.MobileVariant.RamMemory != null && x.MobileVariant.RamMemory.RamMemoryName.ToLower().Trim() == excelProd.MobileModel.VariantRAM.ToLower().Trim())).ToList();

                            if ((comingSoon_ByProductName.Count == 0 && live_ByProductName.Count == 0 && rumored_ByProductName.Count == 0 &&
                                outOfStock_ByProductName.Count == 0) &&
                                (comingSoon_ByURL.Count == 0 && live_ByURL.Count == 0 && rumored_ByURL.Count == 0))
                            {
                                newlyAddedExcelSNo.Add(excelProd.MobileModel.SNo);
                            }
                        }
                    }
                }

                newlyAddedExcelSNo = newlyAddedExcelSNo.Distinct().ToList();
            }
            catch (Exception ex)
            {

            }

            return newlyAddedExcelSNo;
        }
        private bool DeletedImagesOnServer(List<string> imagePaths)
        {
            if (imagePaths == null) return false;

            bool status = true;

            try
            {
                foreach (string imgePath in imagePaths)
                {
                    if (!string.IsNullOrEmpty(imgePath) && System.IO.File.Exists(imgePath))
                    {
                        System.IO.File.Delete(imgePath);
                    }
                }
            }
            catch (Exception ex)
            {
                status = false;
            }

            return status;
        }
        private bool DeleteUnChangedImagesFolders(List<int> addUpdatedIds)
        {
            bool status = true;

            try
            {
                DirectoryInfo dirInfo = new DirectoryInfo(imagesSrcFolderPath);
                DirectoryInfo[] folders = dirInfo.GetDirectories();

                foreach (DirectoryInfo folder in folders)
                {
                    if (!addUpdatedIds.Any(x => x == Convert.ToInt32(folder.Name)))
                    {
                        System.IO.Directory.Delete(folder.FullName, true);
                    }
                }
            }
            catch (Exception ex)
            {
                status = false;
            }

            return status;
        }
        private void InsertMissingImageInFolders(List<Mobile> mobileData)
        {
            string[] allImages = null;

            try
            {
                string defaultSourceImagePath = imagesSrcFolderPath + "\\placeholder-product-mobile.jpg";
                string destinationImagePath = "";

                if (mobileData != null && mobileData.Count > 0)
                {
                    foreach (Mobile mobile in mobileData)
                    {
                        if (mobile.MobileModel.ProductId > 0 && Directory.Exists(imagesSrcFolderPath + "\\" + mobile.MobileModel.ProductId + "\\"))
                        {
                            allImages = Directory.GetFiles(imagesSrcFolderPath + "\\" + mobile.MobileModel.ProductId + "\\", "*", SearchOption.AllDirectories);
                            if (allImages != null && allImages.Length == 0)
                            {
                                destinationImagePath = imagesSrcFolderPath + "\\" + mobile.MobileModel.ProductId + "\\" + "1_Color_" + mobile.MobileBrand.MobileBrandName + "_" + mobile.MobileModel.MobileModelName + ".jpg";
                                System.IO.File.Copy(defaultSourceImagePath, destinationImagePath);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {

            }
        }
        private List<Models.Mobile> RenameImagesInOneFolder(List<Mobile> mobileData)
        {
            string[] allImages = null;
            string modelName = string.Empty;
            List<string> mobileColors = null;
            int pageNumber = 0;
            StringBuilder sbImagePath = new StringBuilder();

            try
            {
                bool exists = System.IO.Directory.Exists(imagesDstFolderPath);
                if (!exists) System.IO.Directory.CreateDirectory(imagesDstFolderPath);

                //Assign color ids from db
                List<Models.MobileColor> colorsList = _repo.GetAllMobileColorIds();
                int colorId = 0;
                Models.MobileColor mobileColor = null;

                if (mobileData != null && mobileData.Count > 0)
                {
                    int imageColorNameCounter = 0;

                    //DataLayer.StateLoge("RenameImagesInOneFolder Called");

                    if (string.IsNullOrEmpty(imagesSrcFolderPath))
                    {
                        imagesSrcFolderPath = imagesDir;//Session["SourceImages"].ToString();
                    }

                    foreach (Mobile mobile in mobileData)
                    {
                        imageColorNameCounter = 0;

                        mobile.MobileModel.MobileModelName = RemoveExtraCharacters(mobile.MobileModel.MobileModelName);

                        if (mobile.MobileModel.ProductId > 0 && Directory.Exists(imagesSrcFolderPath + "\\" + mobile.MobileModel.ProductId + "\\"))
                        {
                            //allImages = Directory.GetFiles(imagesSrcFolderPath + "\\" + mobile.MobileModel.ProductId + "\\", "*", SearchOption.AllDirectories);

                            if (mobile.MobileModel.Status.ToLower().Trim() == "instock")
                            {
                                allImages = Directory.GetFiles(imagesSrcFolderPath + "\\" + mobile.MobileModel.ProductId + "\\", "*", SearchOption.AllDirectories);
                            }
                            else if (mobile.MobileModel.Status.ToLower().Trim() == "rumored" ||
                                mobile.MobileModel.Status.ToLower().Trim() == "comingsoon" ||
                                mobile.MobileModel.Status.ToLower().Trim() == "outofstock")
                            {
                                //Take only 1 image for upcoming/rumored mobile
                                allImages = Directory.GetFiles(imagesSrcFolderPath + "\\" + mobile.MobileModel.ProductId + "\\", "*", SearchOption.AllDirectories)
                                        .Take(1).ToArray();
                            }

                            if (allImages == null)
                            {
                                //DataLayer.StateLoge("RenameImagesInOneFolder allImages count = " + 0);
                            }

                            if (allImages != null && allImages.Length > 0)
                            {
                                //DataLayer.StateLoge("RenameImagesInOneFolder allImages count = " + allImages.Length);
                            }

                            if (allImages != null && allImages.Length > 0)
                            {
                                mobileColors = new List<string>();

                                //Get colors list of a mobile
                                for (int i = 0; i < allImages.Length; i++)
                                {
                                    sbImagePath.Clear();

                                    var result = Path.GetFileNameWithoutExtension(allImages[i]).Split('_').Where(x => !string.IsNullOrEmpty(x)).ToList();
                                    if (result.Count > 0)
                                    {
                                        for (int j = 0; j < result.Count; j++)
                                        {
                                            if (j > 0)
                                            {
                                                if (mobile.MobileBrand.MobileBrandName.Trim().ToLower().Replace('-', ' ').Replace('_', ' ') == "jazz digit")
                                                {
                                                    if (!result[j].Trim().ToLower().Replace('-', ' ').Replace('_', ' ').Contains("digit") &&
                                                        !result[j].Trim().ToLower().Replace('-', ' ').Replace('_', ' ').Contains("jazz digit"))
                                                    {
                                                        sbImagePath.Append(result[j].Trim().ToLower() + "_");
                                                    }
                                                    else if (result[j].Trim().ToLower().Contains("digit") || result[j].Trim().ToLower().Contains("jazz digit"))
                                                    {
                                                        break;
                                                    }
                                                }
                                                else
                                                {
                                                    if (!result[j].Trim().ToLower().Replace('-', ' ').Replace('_', ' ')
                                                    .Contains(mobile.MobileBrand.MobileBrandName.Trim().ToLower().Replace('-', ' ').Replace('_', ' ')))
                                                    {
                                                        sbImagePath.Append(result[j].Trim().ToLower() + "_");
                                                    }
                                                    else if (result[j].Trim().ToLower().Contains(mobile.MobileBrand.MobileBrandName.Trim().ToLower()))
                                                    {
                                                        break;
                                                    }
                                                }
                                            }
                                        }
                                        mobileColors.Add(Convert.ToString(sbImagePath).TrimEnd('_'));
                                    }
                                }

                                //mobile.MobileModel.Images = new List<string>();
                                mobile.MobileModel.MobileImages = new List<MobileImage>();

                                if (mobile.MobileModel.Status.ToLower().Trim() == "instock")
                                {
                                    mobileColors = mobileColors.GroupBy(x => x).Select(y => y.FirstOrDefault()).ToList();
                                }
                                else if (mobile.MobileModel.Status.ToLower().Trim() == "rumored" ||
                                    mobile.MobileModel.Status.ToLower().Trim() == "comingsoon" ||
                                    mobile.MobileModel.Status.ToLower().Trim() == "outofstock")
                                {
                                    mobileColors = mobileColors.GroupBy(x => x).Select(y => y.FirstOrDefault()).Take(1).ToList();
                                }

                                var existingMobileImagesFromDb = _repo.GetExistingMobileImages(mobile.MobileModel.MobileModelName);
                                int existingImgCounter = 0;
                                List<string> sameColorMobiles = new List<string>();

                                //DataLayer.StateLoge("mobileColors.Count = " + mobileColors.Count);

                                for (int i = 0; i < mobileColors.Count; i++)
                                {
                                    if (mobile.MobileModel.Status.ToLower().Trim() == "instock")
                                    {
                                        sameColorMobiles = GetSameColorMobileImages(allImages, mobileColors[i], mobile.MobileBrand.MobileBrandName.Trim().ToLower());
                                    }
                                    else if (mobile.MobileModel.Status.ToLower().Trim() == "rumored" ||
                                        mobile.MobileModel.Status.ToLower().Trim() == "comingsoon" ||
                                        mobile.MobileModel.Status.ToLower().Trim() == "outofstock")
                                    {
                                        sameColorMobiles = GetSameColorMobileImages(allImages, mobileColors[i], mobile.MobileBrand.MobileBrandName.Trim().ToLower()).Take(1).ToList();
                                    }

                                    //Get colorId
                                    mobileColor = colorsList.FirstOrDefault(x => x.MobileColorName.Trim().ToLower().Replace("_", " ") == mobileColors[i].Trim().ToLower().Replace("_", " "));
                                    if (mobileColor != null)
                                    {
                                        colorId = mobileColor.MobileColorId;
                                    }
                                    else
                                    {
                                        //Get color id after saving in db
                                        Models.MobileColor colorFromDb = _repo.GetMobileColorId(mobileColors[i].Trim().ToLower());

                                        if (colorFromDb != null)
                                        {
                                            colorId = colorFromDb.MobileColorId;
                                        }
                                    }

                                    for (int k = 0; k < sameColorMobiles.Count; k++)
                                    {
                                        imageColorNameCounter++;

                                        var imageCompletePath = Path.GetFileNameWithoutExtension(sameColorMobiles[k]).Split('_').Where(x => !string.IsNullOrEmpty(x)).ToList();

                                        if (imageCompletePath.Count > 0)
                                        {
                                            pageNumber = Convert.ToInt32(imageCompletePath[0]);
                                        }

                                        modelName = pageNumber + "-c" + (i + 1) + "-" + Regex.Replace(mobile.MobileModel.MobileModelName, @"\s+", "-").Trim().ToLower() + "-" +
                                                    RandomString(8).Trim().ToLower() + Path.GetExtension(sameColorMobiles[k]);

                                        //DataLayer.StateLoge("Img new Name = " + modelName);

                                        if (existingMobileImagesFromDb != null &&
                                            existingMobileImagesFromDb.Count > 0 &&
                                            existingImgCounter < existingMobileImagesFromDb.Count &&
                                            existingImgCounter < allImages.Length)
                                        {
                                            //modelName = existingMobileImagesFromDb[existingImgCounter];
                                            //existingImgCounter++;

                                            if (colorId > 0)
                                            {
                                                var matchedExistingImage = existingMobileImagesFromDb.
                                                    Where(x => x.MobileColorId == colorId &&
                                                    !string.IsNullOrEmpty(x.ImagePath) &&
                                                    Convert.ToInt32(x.ImagePath.Split('-')[0]) == pageNumber &&
                                                    x.ImagePath.Split('-')[1] == "c" + (i + 1)).ToList();

                                                if (matchedExistingImage != null &&
                                                    matchedExistingImage.Count > 0)
                                                {
                                                    modelName = matchedExistingImage[0].ImagePath;
                                                    existingImgCounter++;
                                                }
                                            }
                                        }

                                        if (System.IO.File.Exists(sameColorMobiles[k]))
                                        {
                                            // Logger.Log("Src Img " + (k + 1) + " = " + sameColorMobiles[k] + ", dst = " + imagesDstFolderPath + "\\" + modelName);

                                            try
                                            {
                                                if (System.IO.File.Exists(imagesDstFolderPath + "\\" + modelName))
                                                {
                                                    System.IO.File.Delete(imagesDstFolderPath + "\\" + modelName);
                                                }
                                            }
                                            catch (Exception ex)
                                            {
                                                //DataLayer.StateLoge("Exception in image path = " + imagesDstFolderPath + "\\" + modelName);
                                                //DataLayer.StateLoge("Exception in imag deleting ex.InnerException = " + ex.InnerException + ", ex.Message = " + ex.Message + ", ex.StackTrace = " + ex.StackTrace);
                                            }

                                            System.IO.File.Move(sameColorMobiles[k], imagesDstFolderPath + "\\" + modelName);
                                            //mobile.MobileModel.Images.Add(modelName);

                                            mobile.MobileModel.MobileImages.Add(new MobileImage
                                            {
                                                ColorId = colorId,
                                                ImagePath = modelName
                                            });

                                            //DataLayer.StateLoge("Image name = " + modelName);

                                            if (imageColorNameCounter == 1)
                                            {
                                                GenerateCoverImage(imagesDstFolderPath + "\\" + modelName);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Log("Exception in RenameImagesInOneFolder ex.InnerException = " + ex.InnerException + ", ex.Message = " + ex.Message + ", ex.StackTrace = " + ex.StackTrace);
            }

            return mobileData;
        }
        private bool GenerateCoverImage(string imagePath)
        {
            //Cover Image = 270 × 270 px

            int width = 0;
            int height = 270;
            int quality = 75;

            bool status = true;

            try
            {

                using (var image = new MagickImage(imagePath))
                {
                    var size = new MagickGeometry(width, height);
                    size.IgnoreAspectRatio = false;
                    image.Resize(size);
                    image.Format = MagickFormat.WebP;

                    image.Quality = quality;
                    image.Write(Path.GetDirectoryName(imagePath) + "//" + Path.GetFileNameWithoutExtension(imagePath) + "_cover." + image.Format.ToString());

                    //DataLayer.StateLoge("Cover Img = " + Path.GetDirectoryName(imagePath) + "//" + Path.GetFileNameWithoutExtension(imagePath) + "_cover." + image.Format.ToString());
                }

            }
            catch (Exception ex)
            {
                status = false;
            }

            return status;
        }
        private bool ConvertImagesToWebp()
        {
            //Vertical Image = 500 x 500
            //Horizontal Image = 450 x 600
            //Cover Image = 200 x 250

            int width = 0;
            int height = 500;
            int quality = 75;

            bool status = true;

            try
            {
                //DirectoryInfo dirInfo = new DirectoryInfo(imagesDstFolderPath);
                //FileInfo[] Files = dirInfo.GetFiles();
                //foreach (FileInfo file in Files)
                //{
                //    if (Path.GetExtension(file.FullName).Trim().ToLower() != ".webp")
                //    {
                //        DataLayer.StateLoge("file.FullName != .webp = " + file.FullName);

                //        using (var image = new MagickImage(file.FullName))
                //        {
                //            var size = new MagickGeometry(width, height);

                //            size.IgnoreAspectRatio = false;
                //            image.Resize(size);
                //            image.Format = MagickFormat.WebP;

                //            image.Quality = quality;
                //            image.Write(imagesDstFolderPath + "//" + Path.GetFileNameWithoutExtension(file.FullName) + "." + image.Format.ToString());

                //            DataLayer.StateLoge("path = " + imagesDstFolderPath + "//" + Path.GetFileNameWithoutExtension(file.FullName) + "." + image.Format.ToString());
                //        }
                //    }
                //}

                List<string> imageFiles = Directory.GetFiles(imagesDstFolderPath, "*.*", SearchOption.AllDirectories)
                  .Where(file => new string[] { ".jpg", ".jpeg", ".bmp", ".gif", ".png" }
                  .Contains(Path.GetExtension(file)))
                  .ToList();

                foreach (string file in imageFiles)
                {
                    using (var image = new MagickImage(file))
                    {
                        var size = new MagickGeometry(width, height);

                        size.IgnoreAspectRatio = false;
                        image.Resize(size);
                        image.Format = MagickFormat.WebP;

                        image.Quality = quality;
                        image.Write(imagesDstFolderPath + "//" + Path.GetFileNameWithoutExtension(file) + "." + image.Format.ToString());

                        //DataLayer.StateLoge("path = " + imagesDstFolderPath + "//" + Path.GetFileNameWithoutExtension(file) + "." + image.Format.ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                status = false;
            }

            return status;
        }
        private bool DeleteNoWebpImages()
        {
            bool status = true;

            try
            {
                //DirectoryInfo dirInfo = new DirectoryInfo(imagesDstFolderPath);
                //FileInfo[] Files = dirInfo.GetFiles();
                //foreach (FileInfo file in Files)
                //{
                //    if (Path.GetExtension(file.FullName).Trim().ToLower() != ".webp")
                //    {
                //        DataLayer.StateLoge("DeleteNoWebpImages = " + file.FullName);

                //        System.IO.File.Delete(file.FullName);
                //    }
                //}

                List<string> imageFiles = Directory.GetFiles(imagesDstFolderPath, "*.*", SearchOption.AllDirectories)
                  .Where(file => new string[] { ".jpg", ".jpeg", ".bmp", ".gif", ".png" }
                  .Contains(Path.GetExtension(file)))
                  .ToList();

                foreach (string file in imageFiles)
                {
                    //DataLayer.StateLoge("DeleteNoWebpImages = " + file);
                    System.IO.File.Delete(file);
                }
            }
            catch (Exception ex)
            {
                status = false;
            }

            return status;
        }
        private async Task<Result> UploadImagesOnCelloServer(List<ProductImage> productImages)
        {
            Result result = null;

            // DataLayer.StateLoge("UploadImagesOnCelloServer Called for productImages count = " + productImages.Count);

            try
            {
                using (var client = new HttpClient())
                {
                    client.BaseAddress = new Uri("https://cello.pk/imageupload_api/api/");

                    HttpContent httpContent = new StringContent(JsonConvert.SerializeObject(productImages), Encoding.UTF8, "application/json");

                    var response = await client.PostAsync("upload/UploadImagesOnServer", httpContent);
                    if (response.IsSuccessStatusCode)
                    {
                        var resultJSON = response.Content.ReadAsStringAsync().Result;
                        result = JsonConvert.DeserializeObject<Result>(resultJSON);
                    }
                }
            }
            catch (Exception ex)
            {
                //DataLayer.StateLoge("Exception in UploadImagesOnCelloServer ex.InnerException = " + ex.InnerException + ", ex.Message = " + ex.Message + ", ex.StackTrace = " + ex.StackTrace);
            }

            return result;
        }

        #endregion

        #region Pinpack Seo Tags

        private List<Mobile> SetSEODetails(List<Mobile> mobileData, List<int> newlyAddedProductIds)
        {
            try
            {
                if (mobileData != null && mobileData.Count > 0)
                {
                    List<MemoryVariants> memoryVariants = null;
                    string SEO_Title = string.Empty;
                    string SEO_Description = string.Empty;
                    string SEO_Keywords = string.Empty;
                    string shortDescription = string.Empty;

                    List<int> distinctProductIds = mobileData.GroupBy(x => x.MobileModel.ProductId).Select(y => y.FirstOrDefault().MobileModel.ProductId).OrderBy(x => x).ToList();

                    if (newlyAddedProductIds != null && newlyAddedProductIds.Count > 0)
                    {
                        distinctProductIds = distinctProductIds.Where(x => newlyAddedProductIds.Contains(x)).ToList();
                    }

                    for (int i = 0; i < distinctProductIds.Count; i++)
                    {
                        List<Mobile> modelVariants = mobileData.Where(x => x.MobileModel.ProductId == distinctProductIds[i]).ToList();
                        if (modelVariants.Count > 0)
                        {
                            memoryVariants = new List<MemoryVariants>();
                            foreach (Mobile model in modelVariants)
                            {
                                memoryVariants.Add(new MemoryVariants
                                {
                                    InternalMemory = model.MobileModel.VariantInternalMemory,
                                    RAM = model.MobileModel.VariantRAM
                                });
                            }

                            SEO_Title = "";
                            SEO_Description = "";
                            SEO_Keywords = "";
                            shortDescription = "";

                            for (int j = 0; j < modelVariants.Count; j++)
                            {
                                if (!string.IsNullOrEmpty(SEO_Title))
                                {
                                    modelVariants[j].MobileModel.SEO_Title = SEO_Title;
                                    modelVariants[j].MobileModel.SEO_OgTitle = SEO_Title;
                                }
                                else
                                {
                                    modelVariants[j].MobileModel.SEO_Title = SetTitle(modelVariants[j].MobileModel.MobileModelName);
                                    modelVariants[j].MobileModel.SEO_OgTitle = modelVariants[j].MobileModel.SEO_Title;
                                    SEO_Title = modelVariants[j].MobileModel.SEO_Title;
                                }

                                if (!string.IsNullOrEmpty(SEO_Description))
                                {
                                    modelVariants[j].MobileModel.SEO_Description = SEO_Description;
                                    modelVariants[j].MobileModel.SEO_OgDescription = SEO_Description;
                                }
                                else
                                {
                                    modelVariants[j].MobileModel.SEO_Description = SetDescription(modelVariants[j].MobileModel.SEO_Description, modelVariants[j].MobileModel.MobileModelName, Convert.ToString(modelVariants[j].MobileModel.ActualPrice));
                                    modelVariants[j].MobileModel.SEO_OgDescription = modelVariants[j].MobileModel.SEO_Description;
                                    SEO_Description = modelVariants[j].MobileModel.SEO_Description;
                                }

                                if (!string.IsNullOrEmpty(SEO_Keywords))
                                {
                                    modelVariants[j].MobileModel.SEO_Keywords = SEO_Keywords;
                                }
                                else
                                {
                                    modelVariants[j].MobileModel.SEO_Keywords = SetKeywords(modelVariants[j].MobileModel.MobileModelName);
                                    SEO_Keywords = modelVariants[j].MobileModel.SEO_Keywords;
                                }

                                if (!string.IsNullOrEmpty(shortDescription))
                                {
                                    modelVariants[j].MobileModel.ShortDescription = shortDescription;
                                }
                                else
                                {
                                    if (modelVariants[j].MobileModel.Status.ToLower().Trim() == "instock")
                                    {
                                        modelVariants[j].MobileModel.ShortDescription = SetShortDescription_Live(modelVariants[j], memoryVariants);
                                    }
                                    else if (modelVariants[j].MobileModel.Status.ToLower().Trim() == "comingsoon" ||
                                        modelVariants[j].MobileModel.Status.ToLower().Trim() == "rumored")
                                    {
                                        modelVariants[j].MobileModel.ShortDescription = SetShortDescription_ComingSoon(modelVariants[j], memoryVariants);
                                    }

                                    shortDescription = modelVariants[j].MobileModel.ShortDescription;
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {

            }

            return mobileData;
        }
        private string SetShortDescription(Mobile mobile, List<MemoryVariants> memoryVariants)
        {
            if (mobile.MobileMemory == null ||
                (mobile.MobileMemory != null &&
                (string.IsNullOrEmpty(mobile.MobileModel.MobileModelName) ||
                (mobile.MobileModel.ActualPrice == 0 && mobile.MobileModel.RetailPrice == 0) ||
                string.IsNullOrEmpty(mobile.MobileModel.Colors))) ||
                (memoryVariants == null) ||
                (memoryVariants != null && memoryVariants.Count == 0))
            {
                return "";
            }

            try
            {

                string variantInternalMemory = mobile.MobileModel.VariantInternalMemory;
                string variantRAM = mobile.MobileModel.VariantRAM;
                int colorCount = 0;

                StringBuilder sb_mobileColorText = new StringBuilder();

                List<string> mobileColors = mobile.MobileModel.Colors.Split(',').Where(x => !string.IsNullOrEmpty(x) && !x.ToLower().Trim().Equals("n/a")).ToList();
                if (mobileColors.Count > 0)
                {
                    colorCount = mobileColors.Count;

                    if (mobileColors.Count == 1)
                    {
                        sb_mobileColorText.Append(mobileColors[0].Trim());
                    }
                    else if (mobileColors.Count > 1)
                    {
                        for (int i = 0; i < mobileColors.Count; i++)
                        {
                            if (mobileColors.Count == 2)
                            {
                                if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                            else if (mobileColors.Count > 2)
                            {
                                if (i < mobileColors.Count - 2)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + ", ");
                                }
                                else if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                        }
                    }
                }

                string brandName = string.Empty;
                string productName = string.Empty;
                string price = string.Empty;
                string colors = string.Empty;
                string screenResolutions = string.Empty;
                string screenSize = string.Empty;
                string backCameraFinaltext = string.Empty;
                string frontCameraFinaltext = string.Empty;
                string processor = string.Empty;
                string gpu = string.Empty;
                string batteryTypeFinalText = string.Empty;
                List<string> variants = new List<string>();

                brandName = mobile.MobileBrand.MobileBrandName;
                productName = mobile.MobileModel.MobileModelName;

                //price = Convert.ToString(mobile.MobileModel.ActualPrice == 0 ? mobile.MobileModel.RetailPrice : mobile.MobileModel.ActualPrice);
                price = Convert.ToString(mobile.MobileModel.RetailPrice);
                if (!string.IsNullOrEmpty(price))
                {
                    price = String.Format("{0:n0}", Convert.ToDouble(price));
                }

                screenResolutions = mobile.MobileDisplay.ScreenResolution;

                if (!screenResolutions.Contains("pixels"))
                {
                    screenResolutions = screenResolutions + " pixels";
                }

                if (!string.IsNullOrEmpty(mobile.MobileDisplay.ScreenSize))
                {
                    screenSize = mobile.MobileDisplay.ScreenSize.Trim();
                }

                backCameraFinaltext = mobile.MobileCamera.BackCamera;
                processor = mobile.MobileProcessor.CPU;
                gpu = mobile.MobileProcessor.GPU;

                StringBuilder sbShortDescription = new StringBuilder();
                sbShortDescription.Append("<strong>" + productName + " price in Pakistan</strong>" + " is <strong> Rs. " + price + "</strong>.");

                //It is currently available as a single variant with an 8GB RAM and 128GB internal storage.
                //It is currently available in two variant 2GB/32GB and 4GB/64GB.
                //It is currently available in three variant 2GB/32GB, 4GB/64GB and 6GB/100GB.

                string internalMemoryText = "";
                string ramMemoryText = "";

                if (memoryVariants.Count > 0)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !memoryVariants[0].RAM.Trim().ToLower().Contains("standard") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("mb") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("tb"))
                    {
                        ramMemoryText = memoryVariants[0].RAM.Trim() + "GB";
                    }

                    if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory))
                    {
                        if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("standard") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("mb") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("tb"))
                        {
                            internalMemoryText = memoryVariants[0].InternalMemory.Trim() + "GB";
                        }
                    }
                }

                if (memoryVariants.Count == 1)
                {
                    if (!string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant with " + ramMemoryText + " RAM and " + internalMemoryText + " internal storage.");
                    }
                    else if (string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant with " + internalMemoryText + " internal storage.");
                    }
                    else if (!string.IsNullOrEmpty(ramMemoryText) && string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant with " + ramMemoryText + " RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant.");
                    }
                }
                else if (memoryVariants.Count == 2)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in two variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in two variants " + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].InternalMemory + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in two variants " + memoryVariants[0].RAM + "GB and " + memoryVariants[1].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in two variants.");
                    }
                }
                else if (memoryVariants.Count == 3)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in three variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in three variants " + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].InternalMemory + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in three variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB and " + memoryVariants[2].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in three variants.");
                    }
                }
                else if (memoryVariants.Count == 4)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in four variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB, " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB and " + memoryVariants[3].RAM + "/" + memoryVariants[3].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) || string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in four variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory) || string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in four variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in four variants.");
                    }
                }
                else if (memoryVariants.Count == 5)
                {
                    sbShortDescription.Append(" " + productName + " is available in five variants.");
                }

                sbShortDescription.Append(" " + brandName + "’s" + " latest mobile comes with excellent specs, features, and prices in Pakistan.");

                if (colorCount == 0)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " phone comes in magnificent color.");
                }
                else if (colorCount == 1)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " phone comes in one magnificent color: " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }
                else if (colorCount > 1)
                {
                    string colorCountInWord = string.Empty;
                    if (colorCount == 2) colorCountInWord = "two";
                    else if (colorCount == 3) colorCountInWord = "three";
                    else if (colorCount == 4) colorCountInWord = "four";
                    else if (colorCount == 5) colorCountInWord = "five";
                    else if (colorCount == 6) colorCountInWord = "six";
                    else if (colorCount == 7) colorCountInWord = "seven";
                    else if (colorCount == 8) colorCountInWord = "eight";

                    sbShortDescription.Append(" What’s more, " + productName + " phone comes in " + colorCountInWord + " magnificent colors: " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }

                sbShortDescription.Append(" Fans have been greatly impressed by the crisp camera quality,");
                sbShortDescription.Append(" screen dimensions, battery life, and seamless performance that the " + productName + " mobile brings.");

                backCameraFinaltext = SetBackCameraText(mobile.MobileCamera.BackCamera);
                frontCameraFinaltext = SetFrontCameraText(mobile.MobileCamera.FrontCamera);
                batteryTypeFinalText = SetBatteryText(mobile.MobileBattery.Type);

                if (!string.IsNullOrEmpty(screenSize) && screenSize.Trim().ToLower().Contains("inches"))
                {
                    //screenSize = screenSize.Trim().ToLower().Replace("inches", "\" inches");
                    screenSize = screenSize.Trim().ToLower().Replace("inches", "").Trim();
                    screenSize = screenSize + "\" inches";
                }

                sbShortDescription.Append(" " + productName + " mobile setup with a " + screenResolutions + " resolution, " + screenSize + " screen,");
                sbShortDescription.Append(" " + backCameraFinaltext + ", " + frontCameraFinaltext);

                sbShortDescription.Append(" " + productName + " works without lagging or stalling because its performance is based on ");
                sbShortDescription.Append(processor + " processor and " + gpu + " GPU.");
                sbShortDescription.Append(" Mobile has a battery capacity of " + batteryTypeFinalText + " which promises quick charging with a long life.");
                sbShortDescription.Append(" <br><br> The price of " + productName + " in Pakistan comes under Rs. " + price + ".");
                sbShortDescription.Append(" " + productName + " buy online available on Pinpack.");

                return Convert.ToString(sbShortDescription);
            }
            catch (Exception ex)
            {
                return "";
            }
        }

        private string SetShortDescription_Live(Mobile mobile, List<MemoryVariants> memoryVariants)
        {
            if (mobile.MobileMemory == null ||
                (mobile.MobileMemory != null &&
                (string.IsNullOrEmpty(mobile.MobileModel.MobileModelName) ||
                (mobile.MobileModel.ActualPrice == 0 && mobile.MobileModel.RetailPrice == 0) ||
                string.IsNullOrEmpty(mobile.MobileModel.Colors))) ||
                (memoryVariants == null) ||
                (memoryVariants != null && memoryVariants.Count == 0))
            {
                return "";
            }

            try
            {
                string variantInternalMemory = mobile.MobileModel.VariantInternalMemory;
                string variantRAM = mobile.MobileModel.VariantRAM;
                int colorCount = 0;

                StringBuilder sb_mobileColorText = new StringBuilder();

                List<string> mobileColors = mobile.MobileModel.Colors.Split(',').Where(x => !string.IsNullOrEmpty(x) && !x.ToLower().Trim().Equals("n/a")).ToList();
                if (mobileColors.Count > 0)
                {
                    colorCount = mobileColors.Count;

                    if (mobileColors.Count == 1)
                    {
                        sb_mobileColorText.Append(mobileColors[0].Trim());
                    }
                    else if (mobileColors.Count > 1)
                    {
                        for (int i = 0; i < mobileColors.Count; i++)
                        {
                            if (mobileColors.Count == 2)
                            {
                                if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                            else if (mobileColors.Count > 2)
                            {
                                if (i < mobileColors.Count - 2)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + ", ");
                                }
                                else if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                        }
                    }
                }

                string brandName = string.Empty;
                string productName = string.Empty;
                string price = string.Empty;
                string colors = string.Empty;
                string screenResolutions = string.Empty;
                string screenSize = string.Empty;
                string backCameraFinaltext = string.Empty;
                string frontCameraFinaltext = string.Empty;
                string processor = string.Empty;
                string gpu = string.Empty;
                string batteryTypeFinalText = string.Empty;
                List<string> variants = new List<string>();

                brandName = mobile.MobileBrand.MobileBrandName;
                productName = mobile.MobileModel.MobileModelName;
                //price = Convert.ToString(mobile.MobileModel.ActualPrice == 0 ? mobile.MobileModel.RetailPrice : mobile.MobileModel.ActualPrice);

                price = Convert.ToString(mobile.MobileModel.RetailPrice);

                if (!string.IsNullOrEmpty(price))
                {
                    price = String.Format("{0:n0}", Convert.ToDouble(price));
                }

                screenResolutions = mobile.MobileDisplay.ScreenResolution;

                if (!screenResolutions.Contains("pixels"))
                {
                    screenResolutions = screenResolutions + " pixels";
                }

                if (!string.IsNullOrEmpty(mobile.MobileDisplay.ScreenSize))
                {
                    screenSize = mobile.MobileDisplay.ScreenSize.Trim();
                }

                backCameraFinaltext = mobile.MobileCamera.BackCamera;
                processor = mobile.MobileProcessor.CPU;
                gpu = mobile.MobileProcessor.GPU;

                StringBuilder sbShortDescription = new StringBuilder();
                sbShortDescription.Append("<strong>" + productName + " price in Pakistan</strong>" + " is <strong> Rs. " + price + "</strong>.");

                //It is currently available as a single variant with an 8GB RAM and 128GB internal storage.
                //It is currently available in two variant 2GB/32GB and 4GB/64GB.
                //It is currently available in three variant 2GB/32GB, 4GB/64GB and 6GB/100GB.

                string internalMemoryText = "";
                string ramMemoryText = "";

                if (memoryVariants.Count > 0)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !memoryVariants[0].RAM.Trim().ToLower().Contains("standard") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("mb") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("tb"))
                    {
                        ramMemoryText = memoryVariants[0].RAM.Trim() + "GB";
                    }

                    if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory))
                    {
                        if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("standard") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("mb") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("tb"))
                        {
                            internalMemoryText = memoryVariants[0].InternalMemory.Trim() + "GB";
                        }
                    }
                }

                if (memoryVariants.Count == 1)
                {
                    if (!string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant with " + ramMemoryText + " RAM and " + internalMemoryText + " internal storage.");
                    }
                    else if (string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant with " + internalMemoryText + " internal storage.");
                    }
                    else if (!string.IsNullOrEmpty(ramMemoryText) && string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant with " + ramMemoryText + " RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant.");
                    }
                }
                else if (memoryVariants.Count == 2)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants of " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants of " + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].InternalMemory + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants of " + memoryVariants[0].RAM + "GB and " + memoryVariants[1].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 3)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants of " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants of " + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].InternalMemory + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants of " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB and " + memoryVariants[2].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 4)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants of " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB, " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB and " + memoryVariants[3].RAM + "/" + memoryVariants[3].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) || string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants of " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory) || string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants of " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 5)
                {
                    sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                }

                sbShortDescription.Append(" " + brandName + "’s" + " latest mobile comes with excellent specs, features, and prices in Pakistan.");

                if (colorCount == 0)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " phone is available in magnificent color.");
                }
                else if (colorCount == 1)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " phone is available in magnificent color: " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }
                else if (colorCount > 1)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " phone is available in magnificent colors: " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }

                //sbShortDescription.Append(" Fans are greatly impressed with the camera quality, storage, screen size, battery timing, and seamless performance that the " + productName + " mobile brings.");

                backCameraFinaltext = SetBackCameraText(mobile.MobileCamera.BackCamera);
                frontCameraFinaltext = SetFrontCameraText(mobile.MobileCamera.FrontCamera);
                batteryTypeFinalText = SetBatteryText(mobile.MobileBattery.Type);

                if (!string.IsNullOrEmpty(screenSize) && screenSize.Trim().ToLower().Contains("inches"))
                {
                    screenSize = screenSize.Trim().ToLower().Replace("inches", "").Trim();
                    screenSize = screenSize + "\" inches";
                }

                sbShortDescription.Append(" " + productName + " phone is loaded with great internal specs, camera quality, screen size, battery timing, and seamless performance. ");

                sbShortDescription.Append(" " + productName + " mobile camera setup with " + backCameraFinaltext + " " + frontCameraFinaltext + ".");
                sbShortDescription.Append(" Display of " + productName + " supports up to " + screenResolutions + " resolution and has " + screenSize + " screen.");

                sbShortDescription.Append(" " + productName + " works without lagging or stalling because its performance is based on");
                sbShortDescription.Append(" " + gpu + " GPU and " + processor + " processor.");
                sbShortDescription.Append(" Mobile has a battery capacity of " + batteryTypeFinalText + " which promises quick charging with a long life.");
                sbShortDescription.Append(" The price of " + productName + " in Pakistan comes under Rs. " + price + ".");
                sbShortDescription.Append(" " + productName + " buy online is available on Pinpack.");
                sbShortDescription.Append(" " + productName + " is also available for sale in other renowned mobile shops all over Pakistan.");

                return Convert.ToString(sbShortDescription);
            }
            catch (Exception ex)
            {
                return "";
            }
        }

        private string SetShortDescription_ComingSoon(Mobile mobile, List<MemoryVariants> memoryVariants)
        {
            if (mobile.MobileMemory == null ||
                (mobile.MobileMemory != null &&
                (string.IsNullOrEmpty(mobile.MobileModel.MobileModelName) ||
                (mobile.MobileModel.ActualPrice == 0 && mobile.MobileModel.RetailPrice == 0) ||
                string.IsNullOrEmpty(mobile.MobileModel.Colors))) ||
                (memoryVariants == null) ||
                (memoryVariants != null && memoryVariants.Count == 0))
            {
                return "";
            }

            try
            {

                string variantInternalMemory = mobile.MobileModel.VariantInternalMemory;
                string variantRAM = mobile.MobileModel.VariantRAM;
                int colorCount = 0;

                StringBuilder sb_mobileColorText = new StringBuilder();

                List<string> mobileColors = mobile.MobileModel.Colors.Split(',').Where(x => !string.IsNullOrEmpty(x) && !x.ToLower().Trim().Equals("n/a")).ToList();
                if (mobileColors.Count > 0)
                {
                    colorCount = mobileColors.Count;

                    if (mobileColors.Count == 1)
                    {
                        sb_mobileColorText.Append(mobileColors[0].Trim());
                    }
                    else if (mobileColors.Count > 1)
                    {
                        for (int i = 0; i < mobileColors.Count; i++)
                        {
                            if (mobileColors.Count == 2)
                            {
                                if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                            else if (mobileColors.Count > 2)
                            {
                                if (i < mobileColors.Count - 2)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + ", ");
                                }
                                else if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                        }
                    }
                }

                string brandName = string.Empty;
                string productName = string.Empty;
                string price = string.Empty;
                string colors = string.Empty;
                string screenResolutions = string.Empty;
                string screenSize = string.Empty;
                string backCameraFinaltext = string.Empty;
                string frontCameraFinaltext = string.Empty;
                string processor = string.Empty;
                string gpu = string.Empty;
                string batteryTypeFinalText = string.Empty;
                List<string> variants = new List<string>();

                brandName = mobile.MobileBrand.MobileBrandName;
                productName = mobile.MobileModel.MobileModelName;
                //price = Convert.ToString(mobile.MobileModel.ActualPrice == 0 ? mobile.MobileModel.RetailPrice : mobile.MobileModel.ActualPrice);

                price = Convert.ToString(mobile.MobileModel.RetailPrice);

                if (!string.IsNullOrEmpty(price))
                {
                    price = String.Format("{0:n0}", Convert.ToDouble(price));
                }

                screenResolutions = mobile.MobileDisplay.ScreenResolution;

                if (!screenResolutions.Contains("pixels"))
                {
                    screenResolutions = screenResolutions + " pixels";
                }

                if (!string.IsNullOrEmpty(mobile.MobileDisplay.ScreenSize))
                {
                    screenSize = mobile.MobileDisplay.ScreenSize.Trim();
                }

                backCameraFinaltext = mobile.MobileCamera.BackCamera;
                processor = mobile.MobileProcessor.CPU;
                gpu = mobile.MobileProcessor.GPU;

                StringBuilder sbShortDescription = new StringBuilder();
                sbShortDescription.Append("<strong>" + productName + " price in Pakistan is expected to be around</strong>" + " <strong> Rs. " + price + "</strong>.");

                //It is currently available as a single variant with an 8GB RAM and 128GB internal storage.
                //It is currently available in two variant 2GB/32GB and 4GB/64GB.
                //It is currently available in three variant 2GB/32GB, 4GB/64GB and 6GB/100GB.

                string internalMemoryText = "";
                string ramMemoryText = "";

                if (memoryVariants.Count > 0)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !memoryVariants[0].RAM.Trim().ToLower().Contains("standard") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("mb") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("tb"))
                    {
                        ramMemoryText = memoryVariants[0].RAM.Trim() + "GB";
                    }

                    if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory))
                    {
                        if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("standard") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("mb") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("tb"))
                        {
                            internalMemoryText = memoryVariants[0].InternalMemory.Trim() + "GB";
                        }
                    }
                }

                if (memoryVariants.Count == 1)
                {
                    if (!string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with single variant of " + ramMemoryText + " RAM and " + internalMemoryText + " internal storage.");
                    }
                    else if (string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " will come with single variant of " + internalMemoryText + " internal storage.");
                    }
                    else if (!string.IsNullOrEmpty(ramMemoryText) && string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " will come with single variant of " + ramMemoryText + " RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant.");
                    }
                }
                else if (memoryVariants.Count == 2)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants of " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants of " + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].InternalMemory + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants of " + memoryVariants[0].RAM + "GB and " + memoryVariants[1].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " will come with multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 3)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants of " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants of " + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].InternalMemory + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants of " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB and " + memoryVariants[2].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 4)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants of " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB, " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB and " + memoryVariants[3].RAM + "/" + memoryVariants[3].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) || string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants of " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory) || string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants of " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" The " + productName + " will come with multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 5)
                {
                    sbShortDescription.Append(" The " + productName + " will come with five variants.");
                }

                sbShortDescription.Append(" " + brandName + "’s" + " upcoming mobile " + productName + " is expected to launch soon in Pakistan.");

                if (colorCount == 0)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " will come with single color option.");
                }
                else if (colorCount == 1)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " will come with single color option: " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }
                else if (colorCount > 1)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " will come with multiple colors options: " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }

                sbShortDescription.Append(" The " + productName + " phone is loaded with great internal specs, camera quality, screen size, battery life, and also bring seamless performance.");

                backCameraFinaltext = SetBackCameraText_ComingSoon(mobile.MobileCamera.BackCamera);
                frontCameraFinaltext = SetFrontCameraText_ComingSoon(mobile.MobileCamera.FrontCamera);
                batteryTypeFinalText = SetBatteryText(mobile.MobileBattery.Type);

                if (!string.IsNullOrEmpty(screenSize) && screenSize.Trim().ToLower().Contains("inches"))
                {
                    screenSize = screenSize.Trim().ToLower().Replace("inches", "").Trim();
                    screenSize = screenSize + "\" inches";
                }

                sbShortDescription.Append(" " + productName + " mobile camera setup with " + backCameraFinaltext + " " + frontCameraFinaltext + ".");
                sbShortDescription.Append(" Display of " + productName + " support " + screenResolutions + " resolution and has " + screenSize + " screen.");

                sbShortDescription.Append(" " + productName + " works without lagging or stalling because its performance is based on ");
                sbShortDescription.Append(gpu + " GPU and " + processor + " processor.");

                sbShortDescription.Append(" Mobile has a battery capacity of " + batteryTypeFinalText + " which promises quick charging with a long life.");
                sbShortDescription.Append(" The price of " + productName + " in Pakistan comes under Rs. " + price + ".");
                sbShortDescription.Append(" " + productName + " buy online will be available soon on Pinpack.");
                sbShortDescription.Append(" " + productName + " will also be available for sale on other renowned mobile shops all over the Pakistan.");

                return Convert.ToString(sbShortDescription);
            }
            catch (Exception ex)
            {
                return "";
            }
        }

        private string SetKeywords(string mobileName)
        {
            //, pinpack ==> insert at the end of text and replace Priceoye with pinpack if exists.

            if (!string.IsNullOrEmpty(mobileName))
            {
                StringBuilder keywords = new StringBuilder();

                keywords.Append(mobileName + ", " + mobileName + " price, " + mobileName + " price in Pakistan, Buy " + mobileName + ", Buy " + mobileName + " in Pakistan, Purchase " + mobileName + " at best price, " + mobileName + " features, " + mobileName + " lowest  price in Pakistan, pinpack");

                return Convert.ToString(keywords);
            }
            return "";
        }
        private string SetDescription(string description, string productName, string price)
        {
            //The Lowest Xiaomi Mi Note 10 Pros Price in Pakistan Online is Rs. 89,999. Check specs, features and compare prices from all leading online stores.

            if (!string.IsNullOrEmpty(productName) && !string.IsNullOrEmpty(price))
            {
                return "The Lowest " + productName + " Price in Pakistan Online is Rs. " + price + ". Check specs, features and compare prices from all leading online stores.";
            }
            return "";
        }

        private string SetTitle(string productName)
        {
            //Samsung Galaxy S20 Price in Pakistan and Specifications – PinPack

            if (!string.IsNullOrEmpty(productName))
            {
                return productName + " Price in Pakistan and Specifications – PinPack";
            }
            return "";
        }
        private string SetBackCameraText(string cameraText)
        {
            //13 MP
            //13 MP, f/2.2
            //13 MP + 2 MP
            //VGA
            //13 MP + QVGA
            //50 MP + 2 MP + AI Lens
            //13+ QVGA (Dual AI)
            //13 MP AI Triple Camera
            //1.3 Megapixel
            //48 MP + 8 MP + 2 MP + 2 MP

            //a 48MP triple rear camera

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(cameraText))
            {
                if (cameraText.Trim().Contains("+"))
                {
                    List<string> result = cameraText.Split('+').Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count == 1)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " single rear camera";
                    }

                    else if (result.Count == 2)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " dual rear camera";
                    }
                    else if (result.Count == 3)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " triple rear camera";
                    }
                    else if (result.Count == 4)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " quad rear camera";
                    }
                    else if (result.Count == 5)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " Penta rear camera";
                    }
                }
                else
                {
                    finalText = cameraText.ToLower().Replace("mp", "MegaPixel");
                }
            }
            return finalText.Replace("!", "") + "";
        }

        private string SetBackCameraText_ComingSoon(string cameraText)
        {
            //13 MP
            //13 MP, f/2.2
            //13 MP + 2 MP
            //VGA
            //13 MP + QVGA
            //50 MP + 2 MP + AI Lens
            //13+ QVGA (Dual AI)
            //13 MP AI Triple Camera
            //1.3 Megapixel
            //48 MP + 8 MP + 2 MP + 2 MP

            //a 48MP triple rear camera

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(cameraText))
            {
                if (cameraText.Trim().Contains("+"))
                {
                    List<string> result = cameraText.Split('+').Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count > 0)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " rear camera";
                    }
                }
                else
                {
                    finalText = cameraText.ToLower().Replace("mp", "MegaPixel") + " rear camera";
                }
            }
            return finalText.Replace("!", "") + "";
        }

        private string SetFrontCameraText(string cameraText)
        {
            //Patterns
            //8 MP 
            //16 MP + 2 MP  
            //20 MP, f / 2.2
            //8 MP (Wide)
            //Dual 32 MP + 8 MP
            //Motorized
            //No
            //NO
            //VGA
            //Smart Camera
            //Smart Camera (VGA)
            //20 MP + 16 MP , f/2.0

            //a 16 MP Selfie camera to keep you looking good!

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(cameraText))
            {
                if (cameraText.Trim().Contains("+"))
                {
                    List<string> result = cameraText.Split('+').Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count == 1)
                    {
                        finalText = "and " + result[0].ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                    }

                    else if (result.Count == 2)
                    {
                        finalText = "and " + result[0].ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                    }
                    else if (result.Count == 3)
                    {
                        finalText = "and " + result[0].ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                    }
                }
                else if (cameraText.Trim().ToLower().Contains("mp"))
                {
                    finalText = "and " + cameraText.ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                }
                else if (cameraText.Trim().ToLower().Contains("no"))
                {
                    finalText = " ";
                }
                else
                {
                    finalText = "a" + cameraText.Trim().ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                }
            }
            return finalText.Replace("!", "");
        }
        private string SetFrontCameraText_ComingSoon(string cameraText)
        {
            //Patterns
            //8 MP 
            //16 MP + 2 MP  
            //20 MP, f / 2.2
            //8 MP (Wide)
            //Dual 32 MP + 8 MP
            //Motorized
            //No
            //NO
            //VGA
            //Smart Camera
            //Smart Camera (VGA)
            //20 MP + 16 MP , f/2.0

            //16 MP Selfie camera

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(cameraText))
            {
                if (cameraText.Trim().Contains("+"))
                {
                    List<string> result = cameraText.Split('+').Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count > 0)
                    {
                        finalText = "and " + result[0].ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                    }
                }
                else if (cameraText.Trim().ToLower().Contains("mp"))
                {
                    finalText = "and " + cameraText.ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                }
                else if (cameraText.Trim().ToLower().Contains("no"))
                {
                    finalText = " ";
                }
                else
                {
                    finalText = "a" + cameraText.Trim().ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                }
            }
            return finalText.Replace("!", "");
        }
        private string SetBatteryText(string batteryText)
        {
            //Patterns
            //Li-Po 5000 mAh, non-removable
            //2500 mAh (Li-Ion Battery)
            //Removable Li-Ion 800 mAh battery

            //2500 mAh

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(batteryText))
            {
                if (batteryText.Trim().ToLower().Contains("mah"))
                {
                    List<string> result = batteryText.Trim().ToLower().Split(new string[] { "mah" }, StringSplitOptions.None)
                                          .Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count > 0)
                    {
                        List<string> mahValue = result[0].Split(' ').Where(x => !string.IsNullOrEmpty(x)).ToList();
                        if (mahValue.Count > 0)
                        {
                            finalText = mahValue[mahValue.Count - 1] + " Mah";
                        }
                    }
                }
                else if (batteryText.Trim().Length > 3)
                {
                    finalText = batteryText.Trim();
                }
            }
            return finalText;
        }
        private string SetTitle_MobileAccesories(string productName)
        {
            //Smart Watch Price in Pakistan - PinPack

            if (!string.IsNullOrEmpty(productName))
            {
                return productName + " Price in Pakistan – PinPack";
            }
            return "";
        }

        private string SetKeywords_MobileAccesories(string accessoryName)
        {
            //Huawei Watch GT 2 Pro, Huawei Watch GT 2 Pro price, Huawei Watch GT 2 Pro price in Pakistan,
            //Buy Huawei Watch GT 2 Pro, Buy Huawei Watch GT 2 Pro in Pakistan, Pinpack

            if (!string.IsNullOrEmpty(accessoryName))
            {
                StringBuilder keywords = new StringBuilder();

                keywords.Append(accessoryName + ", " + accessoryName + " price, " + accessoryName + " price in Pakistan, Buy " + accessoryName + ", Buy " + accessoryName + " in Pakistan, pinpack");

                return Convert.ToString(keywords);
            }
            return "";
        }

        private string SetDescription_MobileAccesories(string productName, string price)
        {
            //Huawei Watch GT 2 Pro price in Pakistan is Rs. 4300/-. Check specs, features and compare prices from all leading online stores.

            if (!string.IsNullOrEmpty(productName) && !string.IsNullOrEmpty(price))
            {
                price = String.Format("{0:n0}", Convert.ToDouble(price));

                return productName + " price in Pakistan is Rs. " + price + ". Check specs, features and compare prices from all leading online stores.";
            }
            return "";
        }



        #endregion

        #region Cello Seo Tags

        private List<Mobile> SetSEODetails_Cello(List<Mobile> mobileData, List<int> newlyAddedProductIds)
        {
            try
            {
                if (mobileData != null && mobileData.Count > 0)
                {
                    List<MemoryVariants> memoryVariants = null;
                    string SEO_Title = string.Empty;
                    string SEO_Description = string.Empty;
                    string SEO_Keywords = string.Empty;
                    string shortDescription = string.Empty;

                    List<int> distinctProductIds = mobileData.GroupBy(x => x.MobileModel.ProductId).Select(y => y.FirstOrDefault().MobileModel.ProductId).OrderBy(x => x).ToList();

                    if (newlyAddedProductIds != null && newlyAddedProductIds.Count > 0)
                    {
                        distinctProductIds = distinctProductIds.Where(x => newlyAddedProductIds.Contains(x)).ToList();
                    }

                    for (int i = 0; i < distinctProductIds.Count; i++)
                    {
                        List<Mobile> modelVariants = mobileData.Where(x => x.MobileModel.ProductId == distinctProductIds[i]).ToList();
                        if (modelVariants.Count > 0)
                        {
                            memoryVariants = new List<MemoryVariants>();
                            foreach (Mobile model in modelVariants)
                            {
                                memoryVariants.Add(new MemoryVariants
                                {
                                    InternalMemory = model.MobileModel.VariantInternalMemory,
                                    RAM = model.MobileModel.VariantRAM
                                });
                            }

                            SEO_Title = "";
                            SEO_Description = "";
                            SEO_Keywords = "";
                            shortDescription = "";

                            for (int j = 0; j < modelVariants.Count; j++)
                            {
                                if (!string.IsNullOrEmpty(SEO_Title))
                                {
                                    modelVariants[j].MobileModel.SEO_Title = SEO_Title;
                                    modelVariants[j].MobileModel.SEO_OgTitle = SEO_Title;
                                }
                                else
                                {
                                    modelVariants[j].MobileModel.SEO_Title = SetTitle_Cello(modelVariants[j].MobileModel.MobileModelName);
                                    modelVariants[j].MobileModel.SEO_OgTitle = modelVariants[j].MobileModel.SEO_Title;
                                    SEO_Title = modelVariants[j].MobileModel.SEO_Title;
                                }

                                if (!string.IsNullOrEmpty(SEO_Description))
                                {
                                    modelVariants[j].MobileModel.SEO_Description = SEO_Description;
                                    modelVariants[j].MobileModel.SEO_OgDescription = SEO_Description;
                                }
                                else
                                {
                                    modelVariants[j].MobileModel.SEO_Description = SetDescription_Cello(modelVariants[j].MobileModel.SEO_Description, modelVariants[j].MobileModel.MobileModelName, Convert.ToString(modelVariants[j].MobileModel.ActualPrice), Convert.ToString(modelVariants[j].MobileModel.RetailPrice));
                                    modelVariants[j].MobileModel.SEO_OgDescription = modelVariants[j].MobileModel.SEO_Description;
                                    SEO_Description = modelVariants[j].MobileModel.SEO_Description;
                                }

                                if (!string.IsNullOrEmpty(SEO_Keywords))
                                {
                                    modelVariants[j].MobileModel.SEO_Keywords = SEO_Keywords;
                                }
                                else
                                {
                                    modelVariants[j].MobileModel.SEO_Keywords = SetKeywords_Cello(modelVariants[j].MobileModel.MobileModelName);
                                    SEO_Keywords = modelVariants[j].MobileModel.SEO_Keywords;
                                }

                                if (!string.IsNullOrEmpty(shortDescription))
                                {
                                    modelVariants[j].MobileModel.ShortDescription = shortDescription;
                                }
                                else
                                {
                                    if (modelVariants[j].MobileModel.Status.ToLower().Trim() == "instock" ||
                                        modelVariants[j].MobileModel.Status.ToLower().Trim() == "outofstock")
                                    {
                                        modelVariants[j].MobileModel.ShortDescription = SetShortDescription_Live_Cello(modelVariants[j], memoryVariants);
                                    }
                                    else if (modelVariants[j].MobileModel.Status.ToLower().Trim() == "comingsoon" ||
                                        modelVariants[j].MobileModel.Status.ToLower().Trim() == "rumored")
                                    {
                                        modelVariants[j].MobileModel.ShortDescription = SetShortDescription_ComingSoon_Cello(modelVariants[j], memoryVariants);
                                    }

                                    shortDescription = modelVariants[j].MobileModel.ShortDescription;
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {

            }

            return mobileData;
        }

        private string SetShortDescription_Cello(Mobile mobile, List<MemoryVariants> memoryVariants)
        {
            if (mobile.MobileMemory == null ||
                (mobile.MobileMemory != null &&
                (string.IsNullOrEmpty(mobile.MobileModel.MobileModelName) ||
                (mobile.MobileModel.ActualPrice == 0 && mobile.MobileModel.RetailPrice == 0) ||
                string.IsNullOrEmpty(mobile.MobileModel.Colors))) ||
                (memoryVariants == null) ||
                (memoryVariants != null && memoryVariants.Count == 0))
            {
                return "";
            }

            try
            {

                string variantInternalMemory = mobile.MobileModel.VariantInternalMemory;
                string variantRAM = mobile.MobileModel.VariantRAM;
                int colorCount = 0;

                StringBuilder sb_mobileColorText = new StringBuilder();

                List<string> mobileColors = mobile.MobileModel.Colors.Split(',').Where(x => !string.IsNullOrEmpty(x) && !x.ToLower().Trim().Equals("n/a")).ToList();
                if (mobileColors.Count > 0)
                {
                    colorCount = mobileColors.Count;

                    if (mobileColors.Count == 1)
                    {
                        sb_mobileColorText.Append(mobileColors[0].Trim());
                    }
                    else if (mobileColors.Count > 1)
                    {
                        for (int i = 0; i < mobileColors.Count; i++)
                        {
                            if (mobileColors.Count == 2)
                            {
                                if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                            else if (mobileColors.Count > 2)
                            {
                                if (i < mobileColors.Count - 2)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + ", ");
                                }
                                else if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                        }
                    }
                }

                string brandName = string.Empty;
                string productName = string.Empty;
                string price = string.Empty;
                string colors = string.Empty;
                string screenResolutions = string.Empty;
                string screenSize = string.Empty;
                string backCameraFinaltext = string.Empty;
                string frontCameraFinaltext = string.Empty;
                string processor = string.Empty;
                string gpu = string.Empty;
                string batteryTypeFinalText = string.Empty;
                List<string> variants = new List<string>();

                brandName = mobile.MobileBrand.MobileBrandName;
                productName = mobile.MobileModel.MobileModelName;

                //price = Convert.ToString(mobile.MobileModel.ActualPrice == 0 ? mobile.MobileModel.RetailPrice : mobile.MobileModel.ActualPrice);
                price = Convert.ToString(mobile.MobileModel.RetailPrice);
                if (!string.IsNullOrEmpty(price))
                {
                    price = String.Format("{0:n0}", Convert.ToDouble(price));
                }

                screenResolutions = mobile.MobileDisplay.ScreenResolution;

                if (!screenResolutions.Contains("pixels"))
                {
                    screenResolutions = screenResolutions + " pixels";
                }

                if (!string.IsNullOrEmpty(mobile.MobileDisplay.ScreenSize))
                {
                    screenSize = mobile.MobileDisplay.ScreenSize.Trim();
                }

                backCameraFinaltext = mobile.MobileCamera.BackCamera;
                processor = mobile.MobileProcessor.CPU;
                gpu = mobile.MobileProcessor.GPU;

                StringBuilder sbShortDescription = new StringBuilder();
                sbShortDescription.Append("<strong>" + productName + " price in Pakistan</strong>" + " is <strong> Rs. " + price + "</strong>.");

                //It is currently available as a single variant with an 8GB RAM and 128GB internal storage.
                //It is currently available in two variant 2GB/32GB and 4GB/64GB.
                //It is currently available in three variant 2GB/32GB, 4GB/64GB and 6GB/100GB.

                string internalMemoryText = "";
                string ramMemoryText = "";

                if (memoryVariants.Count > 0)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !memoryVariants[0].RAM.Trim().ToLower().Contains("standard") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("mb") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("tb"))
                    {
                        ramMemoryText = memoryVariants[0].RAM.Trim() + "GB";
                    }

                    if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory))
                    {
                        if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("standard") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("mb") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("tb"))
                        {
                            internalMemoryText = memoryVariants[0].InternalMemory.Trim() + "GB";
                        }
                    }
                }

                if (memoryVariants.Count == 1)
                {
                    if (!string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant with " + ramMemoryText + " RAM and " + internalMemoryText + " internal storage.");
                    }
                    else if (string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant with " + internalMemoryText + " internal storage.");
                    }
                    else if (!string.IsNullOrEmpty(ramMemoryText) && string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant with " + ramMemoryText + " RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available as a single variant.");
                    }
                }
                else if (memoryVariants.Count == 2)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in two variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in two variants " + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].InternalMemory + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in two variants " + memoryVariants[0].RAM + "GB and " + memoryVariants[1].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in two variants.");
                    }
                }
                else if (memoryVariants.Count == 3)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in three variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in three variants " + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].InternalMemory + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in three variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB and " + memoryVariants[2].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in three variants.");
                    }
                }
                else if (memoryVariants.Count == 4)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in four variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB, " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB and " + memoryVariants[3].RAM + "/" + memoryVariants[3].InternalMemory + "GB.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) || string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in four variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB internal memory.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory) || string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in four variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in four variants.");
                    }
                }
                else if (memoryVariants.Count == 5)
                {
                    sbShortDescription.Append(" " + productName + " is available in five variants.");
                }

                sbShortDescription.Append(" " + brandName + "’s" + " latest mobile comes with excellent specs, features, and prices in Pakistan.");

                if (colorCount == 0)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " phone comes in magnificent color.");
                }
                else if (colorCount == 1)
                {
                    sbShortDescription.Append(" What’s more, " + productName + " phone comes in one magnificent color: " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }
                else if (colorCount > 1)
                {
                    string colorCountInWord = string.Empty;
                    if (colorCount == 2) colorCountInWord = "two";
                    else if (colorCount == 3) colorCountInWord = "three";
                    else if (colorCount == 4) colorCountInWord = "four";
                    else if (colorCount == 5) colorCountInWord = "five";
                    else if (colorCount == 6) colorCountInWord = "six";
                    else if (colorCount == 7) colorCountInWord = "seven";
                    else if (colorCount == 8) colorCountInWord = "eight";

                    sbShortDescription.Append(" What’s more, " + productName + " phone comes in " + colorCountInWord + " magnificent colors: " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }

                sbShortDescription.Append(" Fans have been greatly impressed by the crisp camera quality,");
                sbShortDescription.Append(" screen dimensions, battery life, and seamless performance that the " + productName + " mobile brings.");

                backCameraFinaltext = SetBackCameraText_Cello(mobile.MobileCamera.BackCamera);
                frontCameraFinaltext = SetFrontCameraText_Cello(mobile.MobileCamera.FrontCamera);
                batteryTypeFinalText = SetBatteryText_Cello(mobile.MobileBattery.Type);

                if (!string.IsNullOrEmpty(screenSize) && screenSize.Trim().ToLower().Contains("inches"))
                {
                    //screenSize = screenSize.Trim().ToLower().Replace("inches", "\" inches");
                    screenSize = screenSize.Trim().ToLower().Replace("inches", "").Trim();
                    screenSize = screenSize + "\" inches";
                }

                sbShortDescription.Append(" " + productName + " mobile setup with a " + screenResolutions + " resolution, " + screenSize + " screen,");
                sbShortDescription.Append(" " + backCameraFinaltext + ", " + frontCameraFinaltext);

                sbShortDescription.Append(" " + productName + " works without lagging or stalling because its performance is based on ");
                sbShortDescription.Append(processor + " processor and " + gpu + " GPU.");
                sbShortDescription.Append(" Mobile has a battery capacity of " + batteryTypeFinalText + " which promises quick charging with a long life.");
                sbShortDescription.Append(" <br><br> The price of " + productName + " in Pakistan comes under Rs. " + price + ".");
                sbShortDescription.Append(" " + productName + " buy online available on Pinpack.");

                return Convert.ToString(sbShortDescription);
            }
            catch (Exception ex)
            {
                return "";
            }
        }


        private string SetShortDescription_Live_Cello(Mobile mobile, List<MemoryVariants> memoryVariants)
        {
            //Samsung Galaxy A03 price in Pakistan is 29,999 PKR. Samsung produces the best technological devices for a variety of Smartphones.
            //Samsung A03 Price in Pakistan is Rs. 27,999.

            //Samsung Galaxy A03 is available with a variant 8GB Ram &128 GB storage which is enough to save important data.
            //The manufacturer company has launched Samsung Galaxy A03 with Black colour.Perhaps, the choice for this colour is a timeless decision
            //and demanding for all time. The phone weighs 194.9g.Hence, more suitable for those who carry in hand for a long time.The Samsung Galaxy
            //A03 is set up with a 3 Megapixel back camera and 5 Megapixel selfie camera.You can capture photos and record video with a front and back
            //camera.The processor of Samsung Galaxy A03 is Unisoc T606 which is effective for this price range.Performance is one of the important
            //factors for mobiles.The better the performance the better the experience you will get on your phone, browsing the internet, opening apps,
            //and others.The Screen Resolution is 720 x 1600 pixels and  the display Screen Size is 6.4 Inches.Screen is protected with the latest
            //Corning Gorilla Glass 5. Moreover, the width of the mobile is normal and the structure of Samsung Galaxy A03 is enormous.

            //The battery type is Li-Po non removable 6000mah. Because of the flexible Battery timing size Samsung fan’s are highly attractive towards it.
            //It supports Dual SIM. Especially for those who like to keep multiple sims. The Galaxy A03 supports Android 12 operating system.

            //The Smartphone allows you to connect with Bluetooth and share photos, videos and more with others.
            //The Samsung Galaxy A03 is also equipped with 5G latest technology. You can also listen to Radio and connect with Wifi and more.
            //Explore more about Samsung a03 price. 

            if (mobile.MobileMemory == null ||
                (mobile.MobileMemory != null &&
                (string.IsNullOrEmpty(mobile.MobileModel.MobileModelName) ||
                (mobile.MobileModel.ActualPrice == 0 && mobile.MobileModel.RetailPrice == 0) ||
                string.IsNullOrEmpty(mobile.MobileModel.Colors))) ||
                (memoryVariants == null) ||
                (memoryVariants != null && memoryVariants.Count == 0))
            {
                return "";
            }

            try
            {
                string variantInternalMemory = mobile.MobileModel.VariantInternalMemory;
                string variantRAM = mobile.MobileModel.VariantRAM;
                int colorCount = 0;

                StringBuilder sb_mobileColorText = new StringBuilder();

                List<string> mobileColors = mobile.MobileModel.Colors.Split(',').Where(x => !string.IsNullOrEmpty(x) && !x.ToLower().Trim().Equals("n/a")).ToList();
                if (mobileColors.Count > 0)
                {
                    colorCount = mobileColors.Count;

                    if (mobileColors.Count == 1)
                    {
                        sb_mobileColorText.Append(mobileColors[0].Trim());
                    }
                    else if (mobileColors.Count > 1)
                    {
                        for (int i = 0; i < mobileColors.Count; i++)
                        {
                            if (mobileColors.Count == 2)
                            {
                                if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                            else if (mobileColors.Count > 2)
                            {
                                if (i < mobileColors.Count - 2)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + ", ");
                                }
                                else if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                        }
                    }
                }

                string brandName = string.Empty;
                string productName = string.Empty;
                string price = string.Empty;
                string colors = string.Empty;
                string weight = string.Empty;
                string screenResolutions = string.Empty;
                string screenSize = string.Empty;
                string backCameraFinaltext = string.Empty;
                string frontCameraFinaltext = string.Empty;
                string processor = string.Empty;
                string gpu = string.Empty;
                string batteryTypeFinalText = string.Empty;
                List<string> variants = new List<string>();

                brandName = mobile.MobileBrand.MobileBrandName.CapitalizeFirstLetter();
                productName = mobile.MobileModel.MobileModelName.CapitalizeFirstLetter();

                //price = Convert.ToString(mobile.MobileModel.ActualPrice == 0 ? mobile.MobileModel.RetailPrice : mobile.MobileModel.ActualPrice);

                price = Convert.ToString(mobile.MobileModel.RetailPrice);

                if (!string.IsNullOrEmpty(price))
                {
                    price = String.Format("{0:n0}", Convert.ToDouble(price));
                }

                screenResolutions = mobile.MobileDisplay.ScreenResolution;

                if (!screenResolutions.Contains("pixels"))
                {
                    screenResolutions = screenResolutions + " pixels";
                }

                if (!string.IsNullOrEmpty(mobile.MobileDisplay.ScreenSize))
                {
                    screenSize = mobile.MobileDisplay.ScreenSize.Trim();
                }

                backCameraFinaltext = mobile.MobileCamera.BackCamera;
                processor = mobile.MobileProcessor.CPU;
                gpu = mobile.MobileProcessor.GPU;

                StringBuilder sbShortDescription = new StringBuilder();
                /* old ammir
                //Samsung Galaxy A03 price in Pakistan is 29,999 PKR. Samsung produces the best technological devices for a variety of Smartphones.
                //Samsung A03 Price in Pakistan is Rs. 27,999.

                sbShortDescription.Append("<strong>" + productName + " price in Pakistan</strong>" + " is <strong> Rs. " + price + "</strong>.");
                sbShortDescription.Append(" " + brandName + " produces the best technological devices for a variety of Smartphones.");
                sbShortDescription.Append(" " + productName + " Price in Pakistan is Rs. " + price);
                */
                // new rizwan
                sbShortDescription.Append("<strong>" + productName + " price in Pakistan</strong>" + " is <strong>" + price + "</strong> PKR.");

                // end new
                //Samsung Galaxy A03 is available with a variant 8GB Ram &128 GB storage which is enough to save important data.
                //The manufacturer company has launched Samsung Galaxy A03 with Black colour.Perhaps, the choice for this colour is a timeless decision
                //and demanding for all time. The phone weighs 194.9g.Hence, more suitable for those who carry in hand for a long time.The Samsung Galaxy
                //A03 is set up with a 3 Megapixel back camera and 5 Megapixel selfie camera.You can capture photos and record video with a front and back
                //camera.The processor of Samsung Galaxy A03 is Unisoc T606 which is effective for this price range.Performance is one of the important
                //factors for mobiles.The better the performance the better the experience you will get on your phone, browsing the internet, opening apps,
                //and others.The Screen Resolution is 720 x 1600 pixels and  the display Screen Size is 6.4 Inches.Screen is protected with the latest
                //Corning Gorilla Glass 5. Moreover, the width of the mobile is normal and the structure of Samsung Galaxy A03 is enormous.


                //Samsung Galaxy A03 is available with a variant 8GB Ram &128 GB storage 
                //Samsung Galaxy A03 is available in variants 64GB - 4GB RAM & 128GB - 6GB RAM storage

                string internalMemoryText = "";
                string ramMemoryText = "";

                if (memoryVariants.Count > 0)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !memoryVariants[0].RAM.Trim().ToLower().Contains("standard") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("mb") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("tb"))
                    {
                        ramMemoryText = memoryVariants[0].RAM.Trim() + "GB";
                    }

                    if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory))
                    {
                        if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("standard") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("mb") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("tb"))
                        {
                            internalMemoryText = memoryVariants[0].InternalMemory.Trim() + "GB";
                        }
                    }
                }

                if (memoryVariants.Count == 1)
                {
                    if (!string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available with a variant " + ramMemoryText + " RAM and " + internalMemoryText + " storage.");
                    }
                    else if (string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available with a variant " + internalMemoryText + " storage.");
                    }
                    else if (!string.IsNullOrEmpty(ramMemoryText) && string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " is available with a variant " + ramMemoryText + " RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in single variant.");
                    }
                }
                else if (memoryVariants.Count == 2)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB storage.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].InternalMemory + "GB storage.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "GB and " + memoryVariants[1].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 3)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB storage.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].InternalMemory + "GB storage.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB and " + memoryVariants[2].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 4)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB, " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB and " + memoryVariants[3].RAM + "/" + memoryVariants[3].InternalMemory + "GB storage.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) || string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB storage.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory) || string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 5)
                {
                    sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                }

                sbShortDescription.Append(" which is enough to save important data.");

                //The manufacturer company has launched Samsung Galaxy A03 with Black colour.
                // new
                //Oppo a17 launched with impressive color options midnight_black

                if (colorCount == 0)
                {
                    //sbShortDescription.Append(" The manufacturer company has launched " + productName + " in magnificent colors.");
                    sbShortDescription.Append(productName + " launched with impressive color.");
                }
                else if (colorCount == 1)
                {
                    sbShortDescription.Append(productName + " launched with impressive color option " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }
                else if (colorCount > 1)
                {
                    sbShortDescription.Append(productName + " launched with impressive color options " + Convert.ToString(sb_mobileColorText).ToLower() + ".");
                }

                //Perhaps, the choice for this colour is a timeless decision and demanding for all time.
                //sbShortDescription.Append(" Perhaps, the choice for this colour is a timeless decision and demanding for all time.");

                //The phone weighs 194.9g. Hence, more suitable for those who carry in hand for a long time.
                //new
                //
                //sbShortDescription.Append(" The phone weighs " + mobile.MobileModel.Weight + "g. Hence, more suitable for those who carry in hand for a long time.");
                sbShortDescription.Append(productName + "phone weighs only " + mobile.MobileModel.Weight + " which is suitable for those who carry it in hand for a long time.");

                //The Samsung Galaxy A03 is set up with a 3 Megapixel back camera and 5 Megapixel selfie camera
                //You can capture photos and record video with a front and back camera.

                backCameraFinaltext = SetBackCameraText_Cello(mobile.MobileCamera.BackCamera);
                frontCameraFinaltext = SetFrontCameraText_Cello(mobile.MobileCamera.FrontCamera);
                batteryTypeFinalText = SetBatteryText_Cello(mobile.MobileBattery.Type);

                if (!string.IsNullOrEmpty(screenSize) && screenSize.Trim().ToLower().Contains("inches"))
                {
                    screenSize = screenSize.Trim().ToLower().Replace("inches", "").Trim();
                    screenSize = screenSize + "\" inches";
                }

                //sbShortDescription.Append(" " + productName + " is set up with a " + backCameraFinaltext + " and " + frontCameraFinaltext + ".");
                //sbShortDescription.Append(" " + "You can capture photos and record video with a front and back camera.");

                sbShortDescription.Append(" " + productName + " is set up with a " + backCameraFinaltext + " back camera and " + frontCameraFinaltext + "  selfie camera.");

                //The processor of Samsung Galaxy A03 is Unisoc T606 which is effective for this price range.Performance is one of the important
                //factors for mobiles.The better the performance the better the experience you will get on your phone, browsing the internet, opening apps,
                //and others.The Screen Resolution is 720 x 1600 pixels and the display Screen Size is 6.4 Inches.Screen is protected with the latest
                //Corning Gorilla Glass 5. Moreover, the width of the mobile is normal and the structure of Samsung Galaxy A03 is enormous.

                sbShortDescription.Append(" " + "The processor " + processor + " ensure the smooth performance of " + productName + ". ");
                //sbShortDescription.Append(" " + "Performance is one of the important factors for mobiles.");
                //sbShortDescription.Append(" " + "The better the performance the better the experience you will get on your phone, browsing the internet, opening apps and others.");

                sbShortDescription.Append(" " + "The Display of " + productName + " supports Resolution up to " + screenResolutions + "and the screen Size is " + screenSize + " inches.");
                sbShortDescription.Append(" " + "The phone Screen is protected with the latest Corning Gorilla Glass 5.");
                //sbShortDescription.Append(" " + "Moreover, the width of the mobile is normal and the structure of " + productName + " is enormous.");

                //The battery type is Li-Po non removable 6000mah. Because of the flexible Battery timing size Samsung fan’s are highly attractive towards it.
                //It supports Dual SIM. Especially for those who like to keep multiple sims. The Galaxy A03 supports Android 12 operating system.

                //The Smartphone allows you to connect with Bluetooth and share photos, videos and more with others.
                //The Samsung Galaxy A03 is also equipped with 5G latest technology. You can also listen to Radio and connect with Wifi and more.
                //Explore more about Samsung a03 price. 

                //sbShortDescription.Append(" The battery type is " + batteryTypeFinalText + ". Because of the flexible Battery timing size Samsung fan’s are highly attractive towards it.");
                //sbShortDescription.Append(" It supports Dual SIM. Especially for those who like to keep multiple sims. The " + productName + " supports " + mobile.MobileModel.OperatingSystem + " operating system.");

                sbShortDescription.Append(" Mobile battery capacity is " + batteryTypeFinalText + ".");
                sbShortDescription.Append(" This " + productName + " mobile is in high demand because of its camera setup, screen size, battery, internal specifications, and " + productName + " price");

                sbShortDescription.Append(" The Smartphone allows you to connect with Bluetooth and share photos, videos and more with others.");
                sbShortDescription.Append(" The " + productName + " is also equipped with 5G latest technology. You can also listen to Radio and connect with Wifi and more.");
                sbShortDescription.Append(" Explore more about " + productName + " price.");

                return Convert.ToString(sbShortDescription);
            }
            catch (Exception ex)
            {
                return "";
            }
        }
        /*
                public string SetShortDescription_Live_Cello(Mobile mobile, List<MemoryVariants> memoryVariants)
                {
                    //Samsung Galaxy A03 price in Pakistan is 29,999 PKR. Samsung produces the best technological devices for a variety of Smartphones.
                    //Samsung A03 Price in Pakistan is Rs. 27,999.

                    //Samsung Galaxy A03 is available with a variant 8GB Ram &128 GB storage which is enough to save important data.
                    //The manufacturer company has launched Samsung Galaxy A03 with Black colour.Perhaps, the choice for this colour is a timeless decision
                    //and demanding for all time. The phone weighs 194.9g.Hence, more suitable for those who carry in hand for a long time.The Samsung Galaxy
                    //A03 is set up with a 3 Megapixel back camera and 5 Megapixel selfie camera.You can capture photos and record video with a front and back
                    //camera.The processor of Samsung Galaxy A03 is Unisoc T606 which is effective for this price range.Performance is one of the important
                    //factors for mobiles.The better the performance the better the experience you will get on your phone, browsing the internet, opening apps,
                    //and others.The Screen Resolution is 720 x 1600 pixels and  the display Screen Size is 6.4 Inches.Screen is protected with the latest
                    //Corning Gorilla Glass 5. Moreover, the width of the mobile is normal and the structure of Samsung Galaxy A03 is enormous.

                    //The battery type is Li-Po non removable 6000mah. Because of the flexible Battery timing size Samsung fan’s are highly attractive towards it.
                    //It supports Dual SIM. Especially for those who like to keep multiple sims. The Galaxy A03 supports Android 12 operating system.

                    //The Smartphone allows you to connect with Bluetooth and share photos, videos and more with others.
                    //The Samsung Galaxy A03 is also equipped with 5G latest technology. You can also listen to Radio and connect with Wifi and more.
                    //Explore more about Samsung a03 price. 

                    if (mobile.MobileMemory == null ||
                        (mobile.MobileMemory != null &&
                        (string.IsNullOrEmpty(mobile.MobileModel.MobileModelName) ||
                        (mobile.MobileModel.ActualPrice == 0 && mobile.MobileModel.RetailPrice == 0) ||
                        string.IsNullOrEmpty(mobile.MobileModel.Colors))) ||
                        (memoryVariants == null) ||
                        (memoryVariants != null && memoryVariants.Count == 0))
                    {
                        return "";
                    }

                    try
                    {
                        string variantInternalMemory = mobile.MobileModel.VariantInternalMemory;
                        string variantRAM = mobile.MobileModel.VariantRAM;
                        int colorCount = 0;

                        StringBuilder sb_mobileColorText = new StringBuilder();

                        List<string> mobileColors = mobile.MobileModel.Colors.Split(',').Where(x => !string.IsNullOrEmpty(x) && !x.ToLower().Trim().Equals("n/a")).ToList();
                        if (mobileColors.Count > 0)
                        {
                            colorCount = mobileColors.Count;

                            if (mobileColors.Count == 1)
                            {
                                sb_mobileColorText.Append(mobileColors[0].Trim());
                            }
                            else if (mobileColors.Count > 1)
                            {
                                for (int i = 0; i < mobileColors.Count; i++)
                                {
                                    if (mobileColors.Count == 2)
                                    {
                                        if (i < mobileColors.Count - 1)
                                        {
                                            sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                        }
                                        else if (i == mobileColors.Count - 1)
                                        {
                                            sb_mobileColorText.Append(mobileColors[i].Trim());
                                        }
                                    }
                                    else if (mobileColors.Count > 2)
                                    {
                                        if (i < mobileColors.Count - 2)
                                        {
                                            sb_mobileColorText.Append(mobileColors[i].Trim() + ", ");
                                        }
                                        else if (i < mobileColors.Count - 1)
                                        {
                                            sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                        }
                                        else if (i == mobileColors.Count - 1)
                                        {
                                            sb_mobileColorText.Append(mobileColors[i].Trim());
                                        }
                                    }
                                }
                            }
                        }

                        string brandName = string.Empty;
                        string productName = string.Empty;
                        string price = string.Empty;
                        string colors = string.Empty;
                        string weight = string.Empty;
                        string screenResolutions = string.Empty;
                        string screenSize = string.Empty;
                        string backCameraFinaltext = string.Empty;
                        string frontCameraFinaltext = string.Empty;
                        string processor = string.Empty;
                        string gpu = string.Empty;
                        string batteryTypeFinalText = string.Empty;
                        List<string> variants = new List<string>();

                        brandName = mobile.MobileBrand.MobileBrandName.CapitalizeFirstLetter();
                        productName = mobile.MobileModel.MobileModelName.CapitalizeFirstLetter();

                        //price = Convert.ToString(mobile.MobileModel.ActualPrice == 0 ? mobile.MobileModel.RetailPrice : mobile.MobileModel.ActualPrice);

                        price = Convert.ToString(mobile.MobileModel.RetailPrice);

                        if (!string.IsNullOrEmpty(price))
                        {
                            price = String.Format("{0:n0}", Convert.ToDouble(price));
                        }

                        screenResolutions = mobile.MobileDisplay.ScreenResolution;

                        if (!screenResolutions.Contains("pixels"))
                        {
                            screenResolutions = screenResolutions + " pixels";
                        }

                        if (!string.IsNullOrEmpty(mobile.MobileDisplay.ScreenSize))
                        {
                            screenSize = mobile.MobileDisplay.ScreenSize.Trim();
                        }

                        backCameraFinaltext = mobile.MobileCamera.BackCamera;
                        processor = mobile.MobileProcessor.CPU;
                        gpu = mobile.MobileProcessor.GPU;

                        StringBuilder sbShortDescription = new StringBuilder();

                        //Samsung Galaxy A03 price in Pakistan is 29,999 PKR. Samsung produces the best technological devices for a variety of Smartphones.
                        //Samsung A03 Price in Pakistan is Rs. 27,999.

                        sbShortDescription.Append("<strong>" + productName + " price in Pakistan</strong>" + " is <strong> Rs. " + price + "</strong>.");
                        sbShortDescription.Append(" " + brandName + " produces the best technological devices for a variety of Smartphones.");
                        sbShortDescription.Append(" " + productName + " Price in Pakistan is Rs. " + price);


                        //Samsung Galaxy A03 is available with a variant 8GB Ram &128 GB storage which is enough to save important data.
                        //The manufacturer company has launched Samsung Galaxy A03 with Black colour.Perhaps, the choice for this colour is a timeless decision
                        //and demanding for all time. The phone weighs 194.9g.Hence, more suitable for those who carry in hand for a long time.The Samsung Galaxy
                        //A03 is set up with a 3 Megapixel back camera and 5 Megapixel selfie camera.You can capture photos and record video with a front and back
                        //camera.The processor of Samsung Galaxy A03 is Unisoc T606 which is effective for this price range.Performance is one of the important
                        //factors for mobiles.The better the performance the better the experience you will get on your phone, browsing the internet, opening apps,
                        //and others.The Screen Resolution is 720 x 1600 pixels and  the display Screen Size is 6.4 Inches.Screen is protected with the latest
                        //Corning Gorilla Glass 5. Moreover, the width of the mobile is normal and the structure of Samsung Galaxy A03 is enormous.


                        //Samsung Galaxy A03 is available with a variant 8GB Ram &128 GB storage 
                        //Samsung Galaxy A03 is available in variants 64GB - 4GB RAM & 128GB - 6GB RAM storage

                        string internalMemoryText = "";
                        string ramMemoryText = "";

                        if (memoryVariants.Count > 0)
                        {
                            if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !memoryVariants[0].RAM.Trim().ToLower().Contains("standard") &&
                               !memoryVariants[0].RAM.Trim().ToLower().Contains("mb") &&
                               !memoryVariants[0].RAM.Trim().ToLower().Contains("tb"))
                            {
                                ramMemoryText = memoryVariants[0].RAM.Trim() + "GB";
                            }

                            if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory))
                            {
                                if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("standard") &&
                                    !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("mb") &&
                                    !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("tb"))
                                {
                                    internalMemoryText = memoryVariants[0].InternalMemory.Trim() + "GB";
                                }
                            }
                        }

                        if (memoryVariants.Count == 1)
                        {
                            if (!string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                            {
                                sbShortDescription.Append(" " + productName + " is available with a variant " + ramMemoryText + " RAM and " + internalMemoryText + " storage.");
                            }
                            else if (string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                            {
                                sbShortDescription.Append(" " + productName + " is available with a variant " + internalMemoryText + " storage.");
                            }
                            else if (!string.IsNullOrEmpty(ramMemoryText) && string.IsNullOrEmpty(internalMemoryText))
                            {
                                sbShortDescription.Append(" " + productName + " is available with a variant " + ramMemoryText + " RAM.");
                            }
                            else
                            {
                                sbShortDescription.Append(" " + productName + " is available in single variant.");
                            }
                        }
                        else if (memoryVariants.Count == 2)
                        {
                            if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                                !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                            {
                                sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB storage.");
                            }
                            else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                                !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                            {
                                sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].InternalMemory + "GB storage.");
                            }
                            else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                               string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                            {
                                sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "GB and " + memoryVariants[1].RAM + "GB RAM.");
                            }
                            else
                            {
                                sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                            }
                        }
                        else if (memoryVariants.Count == 3)
                        {
                            if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                                !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                            {
                                sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB storage.");
                            }
                            else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                               !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                            {
                                sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].InternalMemory + "GB storage.");
                            }
                            else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                               string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                            {
                                sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB and " + memoryVariants[2].RAM + "GB RAM.");
                            }
                            else
                            {
                                sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                            }
                        }
                        else if (memoryVariants.Count == 4)
                        {
                            if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                                !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                            {
                                sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB, " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB and " + memoryVariants[3].RAM + "/" + memoryVariants[3].InternalMemory + "GB storage.");
                            }
                            else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) || string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                                !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                            {
                                sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB storage.");
                            }
                            else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                                string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory) || string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                            {
                                sbShortDescription.Append(" " + productName + " is available in variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB RAM.");
                            }
                            else
                            {
                                sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                            }
                        }
                        else if (memoryVariants.Count == 5)
                        {
                            sbShortDescription.Append(" " + productName + " is available in multiple variants.");
                        }

                        sbShortDescription.Append(" which is enough to save important data.");

                        //The manufacturer company has launched Samsung Galaxy A03 with Black colour.

                        if (colorCount == 0)
                        {
                            sbShortDescription.Append(" The manufacturer company has launched " + productName + " in magnificent colors.");
                        }
                        else if (colorCount == 1)
                        {
                            sbShortDescription.Append(" The manufacturer company has launched " + productName + " with " + Convert.ToString(sb_mobileColorText).ToLower() + " color.");
                        }
                        else if (colorCount > 1)
                        {
                            sbShortDescription.Append(" The manufacturer company has launched " + productName + " with " + Convert.ToString(sb_mobileColorText).ToLower() + " colors.");
                        }

                        //Perhaps, the choice for this colour is a timeless decision and demanding for all time.
                        sbShortDescription.Append(" Perhaps, the choice for this colour is a timeless decision and demanding for all time.");

                        //The phone weighs 194.9g. Hence, more suitable for those who carry in hand for a long time.
                        sbShortDescription.Append(" The phone weighs " + mobile.MobileModel.Weight + "g. Hence, more suitable for those who carry in hand for a long time.");

                        //The Samsung Galaxy A03 is set up with a 3 Megapixel back camera and 5 Megapixel selfie camera
                        //You can capture photos and record video with a front and back camera.

                        backCameraFinaltext = SetBackCameraText_Cello(mobile.MobileCamera.BackCamera);
                        frontCameraFinaltext = SetFrontCameraText_Cello(mobile.MobileCamera.FrontCamera);
                        batteryTypeFinalText = SetBatteryText_Cello(mobile.MobileBattery.Type);

                        if (!string.IsNullOrEmpty(screenSize) && screenSize.Trim().ToLower().Contains("inches"))
                        {
                            screenSize = screenSize.Trim().ToLower().Replace("inches", "").Trim();
                            screenSize = screenSize + "\" inches";
                        }

                        sbShortDescription.Append(" " + productName + " is set up with a " + backCameraFinaltext + " and " + frontCameraFinaltext + ".");
                        sbShortDescription.Append(" " + "You can capture photos and record video with a front and back camera.");

                        //The processor of Samsung Galaxy A03 is Unisoc T606 which is effective for this price range.Performance is one of the important
                        //factors for mobiles.The better the performance the better the experience you will get on your phone, browsing the internet, opening apps,
                        //and others.The Screen Resolution is 720 x 1600 pixels and the display Screen Size is 6.4 Inches.Screen is protected with the latest
                        //Corning Gorilla Glass 5. Moreover, the width of the mobile is normal and the structure of Samsung Galaxy A03 is enormous.

                        sbShortDescription.Append(" " + "The processor of " + productName + " is " + processor + " which is effective for this price range.");
                        sbShortDescription.Append(" " + "Performance is one of the important factors for mobiles.");
                        sbShortDescription.Append(" " + "The better the performance the better the experience you will get on your phone, browsing the internet, opening apps and others.");

                        sbShortDescription.Append(" " + "The Screen Resolution is " + screenResolutions + " and the display Screen Size is " + screenSize + ".");
                        sbShortDescription.Append(" " + "Screen is protected with the latest Corning Gorilla Glass 5.");
                        sbShortDescription.Append(" " + "Moreover, the width of the mobile is normal and the structure of " + productName + " is enormous.");

                        //The battery type is Li-Po non removable 6000mah. Because of the flexible Battery timing size Samsung fan’s are highly attractive towards it.
                        //It supports Dual SIM. Especially for those who like to keep multiple sims. The Galaxy A03 supports Android 12 operating system.

                        //The Smartphone allows you to connect with Bluetooth and share photos, videos and more with others.
                        //The Samsung Galaxy A03 is also equipped with 5G latest technology. You can also listen to Radio and connect with Wifi and more.
                        //Explore more about Samsung a03 price. 

                        sbShortDescription.Append(" The battery type is " + batteryTypeFinalText + ". Because of the flexible Battery timing size Samsung fan’s are highly attractive towards it.");
                        sbShortDescription.Append(" It supports Dual SIM. Especially for those who like to keep multiple sims. The " + productName + " supports " + mobile.MobileModel.OperatingSystem + " operating system.");

                        sbShortDescription.Append(" The Smartphone allows you to connect with Bluetooth and share photos, videos and more with others.");
                        sbShortDescription.Append(" The " + productName + " is also equipped with 5G latest technology. You can also listen to Radio and connect with Wifi and more.");
                        sbShortDescription.Append(" Explore more about " + productName + " price.");

                        return Convert.ToString(sbShortDescription);
                    }
                    catch (Exception ex)
                    {
                        return "";
                    }
                }
        */
        private string SetShortDescription_ComingSoon_Cello(Mobile mobile, List<MemoryVariants> memoryVariants)
        {
            //Samsung Galaxy A03 price in Pakistan is 29,999 PKR.Samsung produces the best technological devices for a variety of Smartphones.
            //Samsung Galaxy A03 Price in Pakistan is Rs. 27, 999.

            //Samsung Galaxy A03 price in Pakistan is starting from 29,999 PKR. Samsung Galaxy A03 will come with a variant 8GB Ram & 128 GB
            //storage which is enough to save important data. The manufacturer company launches Samsung Galaxy A03 with Black colour.
            //Perhaps, the choice for this colour is a timeless decision and demanding for all time. The phone weighs 194.9g. Hence,
            //more suitable for those who carry in hand for a long time. The upcoming Samsung Galaxy A03 is set up with a 3 Megapixel back
            //camera and 5 Megapixel selfie camera. You can capture photos and record video with a front and back camera. The processor of
            //Samsung Galaxy A03 is Unisoc T606 which is effective for this price range. Performance is one of the important factors for mobiles.
            //The better the performance the better the experience you will get on your phone, browsing the internet, opening apps, and others.
            //The Screen Resolution is 720 x 1600 pixels and  the display Screen Size is 6.4 Inches. Screen is protected with the latest Corning
            //Gorilla Glass 5. Moreover, the width of the mobile is normal and the structure of Samsung Galaxy A03 is enormous. 

            //The battery type is Li-Po non removable 6000mah. Because of the flexible Battery timing size Samsung fan’s are highly attractive towards it.
            //It supports Dual SIM. Specially for those who like to keep multiple sims. The Galaxy A03 supports Android 12 operating system.

            //The Smartphone allows you to connect with Bluetooth and share photos, videos and more with others. The Samsung Galaxy A03 is also equipped
            //with 5G latest technology. You can also listen to Radio and connect with Wifi and more.
            //Explore more about Samsung a03 price. 

            if (mobile.MobileMemory == null ||
                (mobile.MobileMemory != null &&
                (string.IsNullOrEmpty(mobile.MobileModel.MobileModelName) ||
                (mobile.MobileModel.ActualPrice == 0 && mobile.MobileModel.RetailPrice == 0) ||
                string.IsNullOrEmpty(mobile.MobileModel.Colors))) ||
                (memoryVariants == null) ||
                (memoryVariants != null && memoryVariants.Count == 0))
            {
                return "";
            }

            try
            {
                string variantInternalMemory = mobile.MobileModel.VariantInternalMemory;
                string variantRAM = mobile.MobileModel.VariantRAM;
                int colorCount = 0;

                StringBuilder sb_mobileColorText = new StringBuilder();

                List<string> mobileColors = mobile.MobileModel.Colors.Split(',').Where(x => !string.IsNullOrEmpty(x) && !x.ToLower().Trim().Equals("n/a")).ToList();
                if (mobileColors.Count > 0)
                {
                    colorCount = mobileColors.Count;

                    if (mobileColors.Count == 1)
                    {
                        sb_mobileColorText.Append(mobileColors[0].Trim());
                    }
                    else if (mobileColors.Count > 1)
                    {
                        for (int i = 0; i < mobileColors.Count; i++)
                        {
                            if (mobileColors.Count == 2)
                            {
                                if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                            else if (mobileColors.Count > 2)
                            {
                                if (i < mobileColors.Count - 2)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + ", ");
                                }
                                else if (i < mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim() + " and ");
                                }
                                else if (i == mobileColors.Count - 1)
                                {
                                    sb_mobileColorText.Append(mobileColors[i].Trim());
                                }
                            }
                        }
                    }
                }

                string brandName = string.Empty;
                string productName = string.Empty;
                string price = string.Empty;
                string colors = string.Empty;
                string weight = string.Empty;
                string screenResolutions = string.Empty;
                string screenSize = string.Empty;
                string backCameraFinaltext = string.Empty;
                string frontCameraFinaltext = string.Empty;
                string processor = string.Empty;
                string gpu = string.Empty;
                string batteryTypeFinalText = string.Empty;
                List<string> variants = new List<string>();

                brandName = mobile.MobileBrand.MobileBrandName;
                productName = mobile.MobileModel.MobileModelName;
                //price = Convert.ToString(mobile.MobileModel.ActualPrice == 0 ? mobile.MobileModel.RetailPrice : mobile.MobileModel.ActualPrice);

                price = Convert.ToString(mobile.MobileModel.RetailPrice);

                if (!string.IsNullOrEmpty(price))
                {
                    price = String.Format("{0:n0}", Convert.ToDouble(price));
                }

                screenResolutions = mobile.MobileDisplay.ScreenResolution;

                if (!screenResolutions.Contains("pixels"))
                {
                    screenResolutions = screenResolutions + " pixels";
                }

                if (!string.IsNullOrEmpty(mobile.MobileDisplay.ScreenSize))
                {
                    screenSize = mobile.MobileDisplay.ScreenSize.Trim();
                }

                backCameraFinaltext = mobile.MobileCamera.BackCamera;
                processor = mobile.MobileProcessor.CPU;
                gpu = mobile.MobileProcessor.GPU;

                StringBuilder sbShortDescription = new StringBuilder();

                //Samsung Galaxy A03 price in Pakistan is 29,999 PKR.Samsung produces the best technological devices for a variety of Smartphones.
                //Samsung Galaxy A03 Price in Pakistan is Rs. 27, 999.

                sbShortDescription.Append("<strong>" + productName + " price in Pakistan</strong>" + " is <strong> Rs. " + price + "</strong>.");
                sbShortDescription.Append(" " + brandName + " produces the best technological devices for a variety of Smartphones.");
                sbShortDescription.Append(" " + productName + " Price in Pakistan is Rs. " + price);

                sbShortDescription.Append(" " + productName + " Price in Pakistan is starting from Rs. " + price + ".");

                //Samsung Galaxy A03 will come with a variant 8GB Ram &128 GB storage 
                //Samsung Galaxy A03 will come with variants 64GB - 4GB RAM & 128GB - 6GB RAM storage

                string internalMemoryText = "";
                string ramMemoryText = "";

                if (memoryVariants.Count > 0)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !memoryVariants[0].RAM.Trim().ToLower().Contains("standard") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("mb") &&
                       !memoryVariants[0].RAM.Trim().ToLower().Contains("tb"))
                    {
                        ramMemoryText = memoryVariants[0].RAM.Trim() + "GB";
                    }

                    if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory))
                    {
                        if (!string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("standard") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("mb") &&
                            !memoryVariants[0].InternalMemory.Trim().ToLower().Contains("tb"))
                        {
                            internalMemoryText = memoryVariants[0].InternalMemory.Trim() + "GB";
                        }
                    }
                }

                if (memoryVariants.Count == 1)
                {
                    if (!string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " will come with a variant " + ramMemoryText + " RAM and " + internalMemoryText + " storage.");
                    }
                    else if (string.IsNullOrEmpty(ramMemoryText) && !string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " will come with a variant " + internalMemoryText + " storage.");
                    }
                    else if (!string.IsNullOrEmpty(ramMemoryText) && string.IsNullOrEmpty(internalMemoryText))
                    {
                        sbShortDescription.Append(" " + productName + " will come with a variant " + ramMemoryText + " RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " will come in single variant.");
                    }
                }
                else if (memoryVariants.Count == 2)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " will come with variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB storage.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " will come with variants " + memoryVariants[0].InternalMemory + "GB and " + memoryVariants[1].InternalMemory + "GB storage.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " will come with variants " + memoryVariants[0].RAM + "GB and " + memoryVariants[1].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " will come in multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 3)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " will come with variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB storage.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " will come with variants " + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].InternalMemory + "GB and " + memoryVariants[2].InternalMemory + "GB storage.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) &&
                       string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " will come with variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB and " + memoryVariants[2].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " will come in multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 4)
                {
                    if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " will come with variants " + memoryVariants[0].RAM + "/" + memoryVariants[0].InternalMemory + "GB, " + memoryVariants[1].RAM + "/" + memoryVariants[1].InternalMemory + "GB, " + memoryVariants[2].RAM + "/" + memoryVariants[2].InternalMemory + "GB and " + memoryVariants[3].RAM + "/" + memoryVariants[3].InternalMemory + "GB storage.");
                    }
                    else if (string.IsNullOrEmpty(memoryVariants[0].RAM) || string.IsNullOrEmpty(memoryVariants[1].RAM) || string.IsNullOrEmpty(memoryVariants[2].RAM) || string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        !string.IsNullOrEmpty(memoryVariants[0].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[1].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[2].InternalMemory) && !string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " will come with variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB storage.");
                    }
                    else if (!string.IsNullOrEmpty(memoryVariants[0].RAM) && !string.IsNullOrEmpty(memoryVariants[1].RAM) && !string.IsNullOrEmpty(memoryVariants[2].RAM) && !string.IsNullOrEmpty(memoryVariants[3].RAM) &&
                        string.IsNullOrEmpty(memoryVariants[0].InternalMemory) || string.IsNullOrEmpty(memoryVariants[1].InternalMemory) || string.IsNullOrEmpty(memoryVariants[2].InternalMemory) || string.IsNullOrEmpty(memoryVariants[3].InternalMemory))
                    {
                        sbShortDescription.Append(" " + productName + " will come with variants " + memoryVariants[0].RAM + "GB, " + memoryVariants[1].RAM + "GB, " + memoryVariants[2].RAM + "GB and " + memoryVariants[3].RAM + "GB RAM.");
                    }
                    else
                    {
                        sbShortDescription.Append(" " + productName + " will come in multiple variants.");
                    }
                }
                else if (memoryVariants.Count == 5)
                {
                    sbShortDescription.Append(" " + productName + " will come in multiple variants.");
                }

                sbShortDescription.Append(" which is enough to save important data.");

                //The manufacturer company launches Samsung Galaxy A03 with Black colour.
                //Perhaps, the choice for this colour is a timeless decision and demanding for all time. The phone weighs 194.9g. Hence,
                //more suitable for those who carry in hand for a long time.

                if (colorCount == 0)
                {
                    sbShortDescription.Append(" The manufacturer company launches " + productName + " in magnificent colors.");
                }
                else if (colorCount == 1)
                {
                    sbShortDescription.Append(" The manufacturer company launches " + productName + " with " + Convert.ToString(sb_mobileColorText).ToLower() + " color.");
                }
                else if (colorCount > 1)
                {
                    sbShortDescription.Append(" The manufacturer company launches " + productName + " with " + Convert.ToString(sb_mobileColorText).ToLower() + " colors.");
                }

                //Perhaps, the choice for this colour is a timeless decision and demanding for all time.
                sbShortDescription.Append(" Perhaps, the choice for this colour is a timeless decision and demanding for all time.");

                //The phone weighs 194.9g. Hence, more suitable for those who carry in hand for a long time.
                sbShortDescription.Append(" The phone weighs " + mobile.MobileModel.Weight + "g. Hence, more suitable for those who carry in hand for a long time.");

                //The upcoming Samsung Galaxy A03 is set up with a 3 Megapixel back
                //camera and 5 Megapixel selfie camera. You can capture photos and record video with a front and back camera.

                //The Samsung Galaxy A03 is set up with a 3 Megapixel back camera and 5 Megapixel selfie camera
                //You can capture photos and record video with a front and back camera.

                backCameraFinaltext = SetBackCameraText_Cello(mobile.MobileCamera.BackCamera);
                frontCameraFinaltext = SetFrontCameraText_Cello(mobile.MobileCamera.FrontCamera);
                batteryTypeFinalText = SetBatteryText_Cello(mobile.MobileBattery.Type);

                if (!string.IsNullOrEmpty(screenSize) && screenSize.Trim().ToLower().Contains("inches"))
                {
                    screenSize = screenSize.Trim().ToLower().Replace("inches", "").Trim();
                    screenSize = screenSize + "\" inches";
                }

                sbShortDescription.Append(" The upcoming " + productName + " is set up with a " + backCameraFinaltext + " and " + frontCameraFinaltext + ".");
                sbShortDescription.Append(" " + "You can capture photos and record video with a front and back camera.");

                //The processor of
                //Samsung Galaxy A03 is Unisoc T606 which is effective for this price range. Performance is one of the important factors for mobiles.
                //The better the performance the better the experience you will get on your phone, browsing the internet, opening apps, and others.
                //The Screen Resolution is 720 x 1600 pixels and  the display Screen Size is 6.4 Inches. Screen is protected with the latest Corning
                //Gorilla Glass 5. Moreover, the width of the mobile is normal and the structure of Samsung Galaxy A03 is enormous.

                sbShortDescription.Append(" " + "The processor of " + productName + " is " + processor + " which is effective for this price range.");
                sbShortDescription.Append(" " + "Performance is one of the important factors for mobiles.");
                sbShortDescription.Append(" " + "The better the performance the better the experience you will get on your phone, browsing the internet, opening apps and others.");

                sbShortDescription.Append(" " + "The Screen Resolution is " + screenResolutions + " and the display Screen Size is " + screenSize + ".");
                sbShortDescription.Append(" " + "Screen is protected with the latest Corning Gorilla Glass 5.");
                sbShortDescription.Append(" " + "Moreover, the width of the mobile is normal and the structure of " + productName + " is enormous.");

                //The battery type is Li-Po non removable 6000mah. Because of the flexible Battery timing size Samsung fan’s are highly attractive towards it.
                //It supports Dual SIM. Specially for those who like to keep multiple sims. The Galaxy A03 supports Android 12 operating system.

                //The Smartphone allows you to connect with Bluetooth and share photos, videos and more with others. The Samsung Galaxy A03 is also equipped
                //with 5G latest technology. You can also listen to Radio and connect with Wifi and more. Explore more about Samsung a03 price. 

                sbShortDescription.Append(" The battery type is " + batteryTypeFinalText + ". Because of the flexible Battery timing size Samsung fan’s are highly attractive towards it.");
                sbShortDescription.Append(" It supports Dual SIM. Especially for those who like to keep multiple sims. The " + productName + " supports " + mobile.MobileModel.OperatingSystem + " operating system.");

                sbShortDescription.Append(" The Smartphone allows you to connect with Bluetooth and share photos, videos and more with others.");
                sbShortDescription.Append(" " + productName + " is also equipped with 5G latest technology. You can also listen to Radio and connect with Wifi and more.");
                sbShortDescription.Append(" Explore more about " + productName + " price.");

                return Convert.ToString(sbShortDescription);
            }
            catch (Exception ex)
            {
                return "";
            }
        }

        private string SetKeywords_Cello(string mobileName)
        {
            //, pinpack ==> insert at the end of text and replace Priceoye with pinpack if exists.
            //Samsung Galaxy A23 Price in Pakistan, Cello

            if (!string.IsNullOrEmpty(mobileName))
            {
                StringBuilder keywords = new StringBuilder();

                //keywords.Append(mobileName + " Price in Pakistan, Cello");
                keywords.Append(mobileName + ", ");
                keywords.Append(mobileName + " Price, ");
                keywords.Append(mobileName + " Price in Pakistan, ");
                keywords.Append(mobileName + " in Pakistan, ");
                keywords.Append(mobileName + " Pakistan, ");
                keywords.Append(mobileName + " specifications, ");
                keywords.Append(mobileName + " review ");

                return Convert.ToString(keywords);
            }
            return "";
        }
        /*
        public string SetDescription_Cello(string description, string productName, string actualPrice, string retailPrice)
        {
            //The Lowest Xiaomi Mi Note 10 Pros Price in Pakistan Online is Rs. 89,999. Check specs, features and compare prices from all leading online stores.
            //Get Samsung Galaxy A23 Price in Pakistan is Rs. 89,999. Check actualPrice, specification, pictures and reviews in one place. | Cello

            string price = "";
            if(!string.IsNullOrEmpty(actualPrice) && actualPrice == "0")
            {
                price = retailPrice;
            }
           
            if (!string.IsNullOrEmpty(productName) && !string.IsNullOrEmpty(actualPrice))
            {
                return "Get " + productName.Trim() + " Price in Pakistan is Rs." + price + ". Check price, specification, pictures and reviews in one place. | Cello";
            }
            return "";
        }
*/
        private string SetDescription_Cello(string description, string productName, string actualPrice, string retailPrice)
        {
            //The Lowest Xiaomi Mi Note 10 Pros Price in Pakistan Online is Rs. 89,999. Check specs, features and compare prices from all leading online stores.
            //Get Samsung Galaxy A23 Price in Pakistan is Rs. 89,999. Check actualPrice, specification, pictures and reviews in one place. | Cello

            string price = "";
            if (!string.IsNullOrEmpty(actualPrice) && actualPrice == "0")
            {
                price = retailPrice;
            }

            if (!string.IsNullOrEmpty(productName) && !string.IsNullOrEmpty(actualPrice))
            {
                //return "Get " + productName.Trim() + " Price in Pakistan is Rs." + price + ". Check price, specification, pictures and reviews in one place. | Cello";
                return productName.Trim() + " price in Pakistan is Rs." + price + "/ -.Check latest price and specs.";
            }
            return "";
        }


        private string SetTitle_Cello(string productName)
        {
            //Samsung Galaxy S20 Price in Pakistan and Specifications – PinPack
            //Discover Samsung Galaxy A23 Price in Pakistan 2023 | Cello

            if (!string.IsNullOrEmpty(productName))
            {
                //return "Discover " + productName.Trim() + " Price in Pakistan " + DateTime.Now.Year.ToString() + " | Cello";
                return "< title > " + productName.Trim() + " Price in Pakistan 2023 </ title >";
            }
            return "";
        }
        private string SetBackCameraText_Cello(string cameraText)
        {
            //13 MP
            //13 MP, f/2.2
            //13 MP + 2 MP
            //VGA
            //13 MP + QVGA
            //50 MP + 2 MP + AI Lens
            //13+ QVGA (Dual AI)
            //13 MP AI Triple Camera
            //1.3 Megapixel
            //48 MP + 8 MP + 2 MP + 2 MP

            //a 48MP triple rear camera

            //3 Megapixel back camera

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(cameraText))
            {
                if (cameraText.Trim().Contains("+"))
                {
                    List<string> result = cameraText.Split('+').Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count == 1)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " back camera";
                    }

                    else if (result.Count == 2)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " dual back camera";
                    }
                    else if (result.Count == 3)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " triple back camera";
                    }
                    else if (result.Count == 4)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " quad back camera";
                    }
                    else if (result.Count == 5)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " Penta back camera";
                    }
                }
                else
                {
                    finalText = cameraText.ToLower().Replace("mp", "MegaPixel");
                }
            }
            return finalText.Replace("!", "") + "";
        }

        private string SetBackCameraText_ComingSoon_Cello(string cameraText)
        {
            //13 MP
            //13 MP, f/2.2
            //13 MP + 2 MP
            //VGA
            //13 MP + QVGA
            //50 MP + 2 MP + AI Lens
            //13+ QVGA (Dual AI)
            //13 MP AI Triple Camera
            //1.3 Megapixel
            //48 MP + 8 MP + 2 MP + 2 MP

            //a 48MP triple rear camera

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(cameraText))
            {
                if (cameraText.Trim().Contains("+"))
                {
                    List<string> result = cameraText.Split('+').Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count > 0)
                    {
                        finalText = result[0].ToLower().Replace("mp", "MegaPixel") + " rear camera";
                    }
                }
                else
                {
                    finalText = cameraText.ToLower().Replace("mp", "MegaPixel") + " rear camera";
                }
            }
            return finalText.Replace("!", "") + "";
        }

        private string SetFrontCameraText_Cello(string cameraText)
        {
            //Patterns
            //8 MP 
            //16 MP + 2 MP  
            //20 MP, f / 2.2
            //8 MP (Wide)
            //Dual 32 MP + 8 MP
            //Motorized
            //No
            //NO
            //VGA
            //Smart Camera
            //Smart Camera (VGA)
            //20 MP + 16 MP , f/2.0

            //a 16 MP Selfie camera to keep you looking good!

            // 5 Megapixel selfie camera

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(cameraText))
            {
                if (cameraText.Trim().Contains("+"))
                {
                    List<string> result = cameraText.Split('+').Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count > 0)
                    {
                        finalText = " " + result[0].ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                    }
                }
                else if (cameraText.Trim().ToLower().Contains("mp"))
                {
                    finalText = " " + cameraText.ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                }
                else if (cameraText.Trim().ToLower().Contains("no"))
                {
                    finalText = " ";
                }
                else
                {
                    finalText = "and a " + cameraText.Trim().ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                }
            }
            return finalText.Replace("!", "");
        }
        private string SetFrontCameraText_ComingSoon_Cello(string cameraText)
        {
            //Patterns
            //8 MP 
            //16 MP + 2 MP  
            //20 MP, f / 2.2
            //8 MP (Wide)
            //Dual 32 MP + 8 MP
            //Motorized
            //No
            //NO
            //VGA
            //Smart Camera
            //Smart Camera (VGA)
            //20 MP + 16 MP , f/2.0

            //16 MP Selfie camera

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(cameraText))
            {
                if (cameraText.Trim().Contains("+"))
                {
                    List<string> result = cameraText.Split('+').Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count > 0)
                    {
                        finalText = "and " + result[0].ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                    }
                }
                else if (cameraText.Trim().ToLower().Contains("mp"))
                {
                    finalText = "and " + cameraText.ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                }
                else if (cameraText.Trim().ToLower().Contains("no"))
                {
                    finalText = " ";
                }
                else
                {
                    finalText = "a" + cameraText.Trim().ToLower().Replace("mp", "MegaPixel") + " selfie camera";
                }
            }
            return finalText.Replace("!", "");
        }
        private string SetBatteryText_Cello(string batteryText)
        {
            //Patterns
            //Li-Po 5000 mAh, non-removable
            //2500 mAh (Li-Ion Battery)
            //Removable Li-Ion 800 mAh battery

            //2500 mAh

            string finalText = string.Empty;

            if (!string.IsNullOrEmpty(batteryText))
            {
                if (batteryText.Trim().ToLower().Contains("mah"))
                {
                    List<string> result = batteryText.Trim().ToLower().Split(new string[] { "mah" }, StringSplitOptions.None)
                                          .Where(x => !string.IsNullOrEmpty(x)).ToList();

                    if (result.Count > 0)
                    {
                        List<string> mahValue = result[0].Split(' ').Where(x => !string.IsNullOrEmpty(x)).ToList();
                        if (mahValue.Count > 0)
                        {
                            finalText = mahValue[mahValue.Count - 1] + " Mah";
                        }
                    }
                }
                else if (batteryText.Trim().Length > 3)
                {
                    finalText = batteryText.Trim();
                }
            }
            return finalText;
        }

        #endregion

        private string RemoveExtraCharacters(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";

            return name.Replace("+", "");
        }
        private List<string> GetSameColorMobileImages(string[] allImages, string mobileColor, string brandName)
        {
            if (allImages == null || (allImages != null && mobileColor.Length == 0) || string.IsNullOrEmpty(mobileColor)) return null;

            //Handle extra match results by other colors e.g. black, jet_black, black_red, black_blue
            List<string> finalList = null;
            int colorSizeByUnderscore = 0;

            List<string> colorUnderScoresList = mobileColor.Split('_').Where(x => !string.IsNullOrEmpty(x)).ToList();
            colorSizeByUnderscore = colorUnderScoresList.Count;

            List<string> sameColorMobiles = allImages.Where(x => Path.GetFileNameWithoutExtension(x).Trim().ToLower().Contains(mobileColor.Trim().ToLower())).ToList();
            if (sameColorMobiles.Count > 0)
            {
                finalList = new List<string>();

                int result;
                string pattern = @"\w*_" + mobileColor + "_" + brandName;
                Regex rg = new Regex(pattern, RegexOptions.IgnoreCase);

                for (int i = 0; i < sameColorMobiles.Count; i++)
                {
                    MatchCollection matchCollection = rg.Matches(sameColorMobiles[i]);

                    if (matchCollection != null && matchCollection.Count > 0)
                    {
                        for (int count = 0; count < matchCollection.Count; count++)
                        {
                            var imageCompletePath = Path.GetFileNameWithoutExtension(matchCollection[count].Value).Split('_').Where(x => !string.IsNullOrEmpty(x)).ToList();

                            if (imageCompletePath != null && imageCompletePath.Count > 0)
                            {
                                if (int.TryParse(imageCompletePath[imageCompletePath.Count - colorSizeByUnderscore - 2], out result))
                                {
                                    finalList.Add(sameColorMobiles[i]);
                                }
                            }
                        }
                    }
                }
            }

            return finalList;
        }

        private string RandomString(int length)
        {
            Random random = new Random();
            const string chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789";
            return new string(Enumerable.Repeat(chars, length)
              .Select(s => s[random.Next(s.Length)]).ToArray());
        }
        private void getColorImages(MobileDetailsPayload dto, string imagePath)
        {
            if (dto == null)
            {
                Logger.Log("dto is null, skipping image save.");
                return;
            }
            string baseDir = imagePath;
            // ✅ Ensure main directory exists
            // Directory.CreateDirectory(baseDir);

            // ✅ Process image groups
            if (dto.productData1?.product_color_images != null)
            {

                foreach (var color in dto.productData1.product_color_images)
                {
                    int i = 0;
                    // Sanitize color name
                    string safeColor = string.Join("_", color.Key.Split(Path.GetInvalidFileNameChars()));
                    // Note: Use correct property name (Large)
                    var largeImages = color.Value?.large;
                    if (largeImages == null) continue;

                    foreach (var img in largeImages)
                    {
                        try
                        {
                            if (string.IsNullOrWhiteSpace(img.Base64))
                            {
                                //Logger.Log($"⚠ Skipping empty image for {dto.Name}");
                                continue;
                            }

                            // Extract filename
                            string fileName = dto.Name;
                            string name = (i + 1) + "_" + color.Key + "_" + fileName + ".webp";
                            dto.Images.Add(img.Url);
                            //string fileName = Path.GetFileName(new Uri(img.Url).LocalPath);
                            string filePath = Path.Combine(baseDir, name);

                            // Decode Base64 and save
                            // byte[] imageBytes = Convert.FromBase64String(img.Base64);
                            byte[] imageBytes;

                            if (!string.IsNullOrEmpty(img.Base64))
                            {
                                imageBytes = Convert.FromBase64String(img.Base64);
                            }
                            else
                            {
                                //using (var httpClient = new HttpClient())
                                //{
                                //    httpClient.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0");

                                //    var response = httpClient.GetAsync(img.Url).GetAwaiter().GetResult();
                                //    response.EnsureSuccessStatusCode();

                                //    imageBytes = response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
                                //}
                                var handler = new HttpClientHandler()
                                {
                                    SslProtocols = System.Security.Authentication.SslProtocols.Tls12 |
                   System.Security.Authentication.SslProtocols.Tls13
                                };

                                using (var httpClient = new HttpClient(handler))
                                {
                                    httpClient.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0");
                                    httpClient.DefaultRequestHeaders.Add("Accept", "*/*");

                                    var response = httpClient.GetAsync(img.Url).GetAwaiter().GetResult();
                                    response.EnsureSuccessStatusCode();

                                    imageBytes = response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
                                }
                            }

                            System.IO.File.WriteAllBytes(filePath, imageBytes);
                            i++;
                            //Logger.Log($"✅ Saved: {filePath}");
                        }
                        catch (Exception ex)
                        {
                            Logger.Log($"⚠️ Error saving image for {dto.Name}: {ex.Message}");
                        }
                    }
                }
                Logger.Log("Mobile Images saved to Temp Folder.");
            }

        }
    }
}

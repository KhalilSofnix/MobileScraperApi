using System;
using System.Data;
using Microsoft.Data.SqlClient;
using System.Collections.Generic;

using System.Threading.Tasks;
using Microsoft.Extensions.Configuration;
using MobileScraperApi.Models;
using System.IO;

namespace MobileScraperApi.Data
{
    public class MobileRepository
    {
        private readonly string _connString;
        public MobileRepository(IConfiguration configuration)
        {
            _connString = configuration.GetConnectionString("DefaultConnection")
            ?? throw new InvalidOperationException("Connection string not found.");
        }

        // Get list of URLs (only those marked ToBeScraped = 1)

        public List<MobileListItem> GetLiveProductsToCrawl()
        {
            var list = new List<MobileListItem>();
            var connectionString = _connString;

            using (var conn = new SqlConnection(connectionString))
            using (var cmd = new SqlCommand("spGetLiveProductstoCrawle", conn))
            {
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.CommandTimeout = 0;

                conn.Open();
                using (var reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        var item = new MobileListItem
                        {
                            Id = reader["ProductId"] != DBNull.Value ? Convert.ToInt32(reader["ProductId"]) : 0,
                            ProductName = reader["ProductName"]?.ToString() ?? string.Empty,
                            PriceOyeeUrl = reader["PriceOyeUrl"]?.ToString() ?? string.Empty,
                            PinpackUrl = reader["PinPack-URL"]?.ToString() ?? string.Empty
                        };
                        list.Add(item);
                    }
                }
            }

            return list;
        }


        public List<MobileProduct> GetAllDevicesByStatus(int deviceStatusId)
        {
            SqlConnection dbCon = new SqlConnection();
            dbCon.ConnectionString = _connString;// ConfigurationManager.AppSettings["connectionString"];
            try
            {
                List<MobileProduct> mobilesList = null;

                using (SqlCommand command = new SqlCommand("uspGetAllDevicesByStatus", dbCon))
                {
                    command.CommandType = CommandType.StoredProcedure;
                    command.Parameters.AddWithValue("@DeviceStatusId", deviceStatusId);

                    if (dbCon.State == ConnectionState.Closed)
                    {
                        dbCon.Open();
                    }

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            mobilesList = new List<MobileProduct>();
                            MobileProduct mobileProduct = null;

                            while (reader.Read())
                            {
                                mobileProduct = new MobileProduct();
                                mobileProduct.ProductId = Convert.ToInt32(reader["ProductId"]);
                                mobileProduct.ProductName = Convert.ToString(reader["ProductName"]);

                                mobileProduct.MobileVariant = new MobileVariant();
                                mobileProduct.MobileVariant.ActualPrice = Convert.ToDouble(reader["ActualPrice"]);
                                mobileProduct.MobileVariant.RetailPrice = Convert.ToDouble(reader["RetailPrice"]);
                                mobileProduct.MobileVariant.InternalMemory = new InternalMemory
                                {
                                    InternalMemoryId = Convert.ToInt32(reader["InternalMemoryId"]),
                                    InternalMemoryName = Convert.ToString(reader["InternalMemoryName"])
                                };
                                mobileProduct.MobileVariant.RamMemory = new RamMemory
                                {
                                    RamMemoryId = Convert.ToInt32(reader["RamMemoryId"]),
                                    RamMemoryName = Convert.ToString(reader["RamMemoryName"])
                                };

                                mobileProduct.DeviceStatus = new DeviceStatus
                                {
                                    DeviceStatusId = Convert.ToInt32(reader["DeviceStatusId"]),
                                    DeviceStatusName = Convert.ToString(reader["DeviceStatusName"])
                                };

                                mobileProduct.URL_Slug = Convert.ToString(reader["URL_Slug"]);

                                mobilesList.Add(mobileProduct);
                            }
                        }
                        else
                            return null;
                    }
                }
                return mobilesList;
            }
            catch (Exception ex)
            {
                throw;
            }
            finally
            {
                if (dbCon.State == ConnectionState.Open)
                    dbCon.Close();
            }
        }

        public List<string> GetProductImagePath(List<string> productNames)
        {
            //https://pinpack.pk/vivo-y15s-price-in-pakistan/
            //https://pinpack.pk/PinPackProductImages/54/
            SqlConnection dbCon = new SqlConnection();
            dbCon.ConnectionString = _connString;// ConfigurationManager.AppSettings["connectionString"];

            List<string> imagePaths = null;

            List<string> productURL_Slugs = new List<string>();

            for (int i = 0; i < productNames.Count; i++)
            {
                productURL_Slugs.Add(productNames[i].Replace("https://pinpack.pk/", "").Replace("/", "").Replace("-price-in-pakistan", ""));
            }

            DataTable dt_URL_Slug = null;

            try
            {
                if (productURL_Slugs != null && productURL_Slugs.Count > 0)
                {
                    dt_URL_Slug = new DataTable();
                    dt_URL_Slug.Columns.Add("URL_Slug", typeof(string));

                    foreach (string imagePath in productURL_Slugs)
                    {
                        dt_URL_Slug.Rows.Add(new Object[]
                        {
                            Convert.ToString(imagePath.ToLower().Trim())
                        });
                    }
                }

                using (SqlCommand cmd = new SqlCommand("uspGetProductImagePath", dbCon))
                {
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandTimeout = 0;

                    SqlParameter sqlParam_Md = cmd.Parameters.AddWithValue("@ProductURLSlug", dt_URL_Slug);
                    sqlParam_Md.SqlDbType = SqlDbType.Structured;

                    if (dbCon.State == ConnectionState.Closed)
                    {
                        dbCon.Open();
                    }

                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            imagePaths = new List<string>();

                            while (reader.Read())
                            {
                                imagePaths.Add(Convert.ToString(reader["ImagePath"]));
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                return null;
            }
            finally
            {
                if (dbCon.State == ConnectionState.Open)
                    dbCon.Close();
            }

            return imagePaths;
        }

        public Result InsertMobileDataInDb(List<Mobile> mobileData, bool isBulk = false)
        {
            DataTable dt_MobileData = null;
            DataTable dt_MobileImages = null;
            List<int> dublicateIdsCheck = new List<int>();
            SqlConnection dbCon = new SqlConnection();
            dbCon.ConnectionString = _connString;// ConfigurationManager.AppSettings["connectionString"];

            Result resultStatus = null;

            try
            {
                if (mobileData != null && mobileData.Count > 0)
                {
                    dt_MobileData = new DataTable();
                    dt_MobileData.Columns.Add("SNo", typeof(int));
                    dt_MobileData.Columns.Add("ProductId", typeof(int));
                    dt_MobileData.Columns.Add("MobileModelName", typeof(string));
                    dt_MobileData.Columns.Add("MobileBrandName", typeof(string));
                    dt_MobileData.Columns.Add("VariantInternalMemory", typeof(string));
                    dt_MobileData.Columns.Add("VariantRAM", typeof(string));
                    dt_MobileData.Columns.Add("RetailPrice", typeof(decimal));
                    dt_MobileData.Columns.Add("ActualPrice", typeof(decimal));
                    dt_MobileData.Columns.Add("DiscountPercentage", typeof(decimal));
                    dt_MobileData.Columns.Add("Colors", typeof(string));
                    dt_MobileData.Columns.Add("ReleaseDate", typeof(DateTime));
                    dt_MobileData.Columns.Add("SimSupportName", typeof(string));
                    dt_MobileData.Columns.Add("PhoneDimensions", typeof(string));
                    dt_MobileData.Columns.Add("Slimness", typeof(string));
                    dt_MobileData.Columns.Add("Weight", typeof(string));
                    dt_MobileData.Columns.Add("OperatingSystemName", typeof(string));
                    dt_MobileData.Columns.Add("ScreenSize", typeof(string));
                    dt_MobileData.Columns.Add("ScreenResolution", typeof(string));
                    dt_MobileData.Columns.Add("ScreenType", typeof(string));
                    dt_MobileData.Columns.Add("ScreenProtection", typeof(string));
                    dt_MobileData.Columns.Add("InternalMemory", typeof(string));
                    dt_MobileData.Columns.Add("RAM", typeof(string));
                    dt_MobileData.Columns.Add("CardSlot", typeof(string));
                    dt_MobileData.Columns.Add("CPU", typeof(string));
                    dt_MobileData.Columns.Add("Chipset", typeof(string));
                    dt_MobileData.Columns.Add("GPU", typeof(string));
                    dt_MobileData.Columns.Add("Type", typeof(string));
                    dt_MobileData.Columns.Add("Charging", typeof(string));
                    dt_MobileData.Columns.Add("FrontCamera", typeof(string));
                    dt_MobileData.Columns.Add("FrontFlashLight", typeof(string));
                    dt_MobileData.Columns.Add("FrontVideoRecording", typeof(string));
                    dt_MobileData.Columns.Add("BackCamera", typeof(string));
                    dt_MobileData.Columns.Add("BackFlashLight", typeof(string));
                    dt_MobileData.Columns.Add("BackVideoRecording", typeof(string));
                    dt_MobileData.Columns.Add("Bluetooth", typeof(string));
                    dt_MobileData.Columns.Add("ThreeG", typeof(string));
                    dt_MobileData.Columns.Add("FourG", typeof(string));
                    dt_MobileData.Columns.Add("FiveG", typeof(string));
                    dt_MobileData.Columns.Add("Radio", typeof(string));
                    dt_MobileData.Columns.Add("WiFi", typeof(string));
                    dt_MobileData.Columns.Add("NFC", typeof(string));
                    dt_MobileData.Columns.Add("SEO_Title", typeof(string));
                    dt_MobileData.Columns.Add("SEO_Description", typeof(string));
                    dt_MobileData.Columns.Add("SEO_Keywords", typeof(string));
                    dt_MobileData.Columns.Add("SEO_OgTitle", typeof(string));
                    dt_MobileData.Columns.Add("SEO_OgDescription", typeof(string));
                    dt_MobileData.Columns.Add("ShortDescription", typeof(string));
                    dt_MobileData.Columns.Add("Status", typeof(string));
                    dt_MobileData.Columns.Add("SourceURL", typeof(string));

                    dt_MobileData.Columns.Add("Gtin", typeof(string));
                    dt_MobileData.Columns.Add("Gtin13", typeof(string));

                    dt_MobileImages = new DataTable();
                    dt_MobileImages.Columns.Add("ProdId", typeof(int));
                    dt_MobileImages.Columns.Add("ImageTypeId", typeof(string));
                    dt_MobileImages.Columns.Add("ImagePath", typeof(string));
                    dt_MobileImages.Columns.Add("MobileColorId", typeof(int));
                    dt_MobileImages.Columns.Add("DateCreated", typeof(DateTime));

                    foreach (Mobile mobile in mobileData)
                    {
                        dt_MobileData.Rows.Add(new Object[]
                        {
                        Convert.ToInt32(mobile.MobileModel.SNo),
                        Convert.ToInt32(mobile.MobileModel.ProductId),
                        mobile.MobileModel.MobileModelName,
                        mobile.MobileBrand.MobileBrandName,
                        mobile.MobileModel.VariantInternalMemory,
                        mobile.MobileModel.VariantRAM,
                        Convert.ToDecimal(mobile.MobileModel.RetailPrice),
                        Convert.ToDecimal(mobile.MobileModel.ActualPrice),
                        Convert.ToDecimal(mobile.MobileModel.DiscountPercentage.Replace("%","")),
                        mobile.MobileModel.Colors,
                        mobile.MobileModel.ReleaseDate,
                        mobile.MobileModel.SimSupport,
                        mobile.MobileModel.PhoneDimensions,
                        mobile.MobileModel.Slimness ,
                        mobile.MobileModel.Weight,
                        mobile.MobileModel.OperatingSystem,
                        mobile.MobileDisplay.ScreenSize,
                        mobile.MobileDisplay.ScreenResolution,
                        mobile.MobileDisplay.ScreenType,
                        mobile.MobileDisplay.ScreenProtection,
                        mobile.MobileMemory.InternalMemory,
                        mobile.MobileMemory.RAM,
                        mobile.MobileMemory.CardSlot,
                        mobile.MobileProcessor.CPU,
                        mobile.MobileProcessor.Chipset,
                        mobile.MobileProcessor.GPU,
                        mobile.MobileBattery.Type,
                        mobile.MobileBattery.Charging,
                        mobile.MobileCamera.FrontCamera,
                        mobile.MobileCamera.FrontFlashLight,
                        mobile.MobileCamera.FrontVideoRecording,
                        mobile.MobileCamera.BackCamera,
                        mobile.MobileCamera.BackFlashLight,
                        mobile.MobileCamera.BackVideoRecording,
                        mobile.MobileModel.Bluetooth,
                        mobile.MobileModel.ThreeG,
                        mobile.MobileModel.FourG,
                        mobile.MobileModel.FiveG,
                        mobile.MobileModel.Radio,
                        mobile.MobileModel.WiFi,
                        mobile.MobileModel.NFC,
                        mobile.MobileModel.SEO_Title,
                        mobile.MobileModel.SEO_Description,
                        mobile.MobileModel.SEO_Keywords,
                        mobile.MobileModel.SEO_OgTitle,
                        mobile.MobileModel.SEO_OgDescription,
                        mobile.MobileModel.ShortDescription,
                        mobile.MobileModel.Status,
                        mobile.MobileModel.ProductURL,
                        mobile.MobileModel.Gtin,
                        mobile.MobileModel.Gtin13
                        });

                        if (!dublicateIdsCheck.Contains(mobile.MobileModel.ProductId))
                        {
                            //if (mobile.MobileModel != null && mobile.MobileModel.Images != null && mobile.MobileModel.Images.Count > 0)
                            //{
                            //    for (int j = 0; j < mobile.MobileModel.Images.Count; j++)
                            //    {
                            //        dt_MobileImages.Rows.Add(new Object[]
                            //        {
                            //            mobile.MobileModel.ProductId,
                            //            1,
                            //            Convert.ToString(mobile.MobileModel.Images[j]) ,
                            //            DateTime.Now.AddHours(5).ToString("dddd, dd MMMM yyyy hh:mm tt")
                            //        });
                            //    }

                            //    dublicateIdsCheck.Add(mobile.MobileModel.ProductId);
                            //}

                            // DataLayer.StateLoge("Image path before db insertion");

                            if (mobile.MobileModel != null && mobile.MobileModel.MobileImages != null && mobile.MobileModel.MobileImages.Count > 0)
                            {
                                for (int j = 0; j < mobile.MobileModel.MobileImages.Count; j++)
                                {
                                    dt_MobileImages.Rows.Add(new Object[]
                                    {
                                        mobile.MobileModel.ProductId,
                                        1,
                                        Convert.ToString(mobile.MobileModel.MobileImages[j].ImagePath),
                                        mobile.MobileModel.MobileImages[j].ColorId,
                                        DateTime.Now.AddHours(5).ToString("dddd, dd MMMM yyyy hh:mm tt")
                                    });

                                    //DataLayer.StateLoge("Img " + (j + 1) + " path = " + Convert.ToString(mobile.MobileModel.MobileImages[j].ImagePath));
                                }

                                dublicateIdsCheck.Add(mobile.MobileModel.ProductId);
                            }
                        }
                    }
                }

                using (SqlCommand cmd = new SqlCommand("uspAddMobileData", dbCon))
                {
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandTimeout = 0;

                    SqlParameter sqlParam_Md = cmd.Parameters.AddWithValue("@MobileData", dt_MobileData);
                    sqlParam_Md.SqlDbType = SqlDbType.Structured;

                    SqlParameter sqlParam_mi = cmd.Parameters.AddWithValue("@MobileImages", dt_MobileImages);
                    sqlParam_mi.SqlDbType = SqlDbType.Structured;
                    SqlParameter sqlParam_ib = cmd.Parameters.AddWithValue("@isBulk", isBulk);

                    if (dbCon.State == ConnectionState.Closed)
                    {
                        dbCon.Open();
                    }

                    //cmd.ExecuteScalar();

                    resultStatus = new Result();
                    resultStatus.StatusId = Convert.ToInt32(cmd.ExecuteScalar());

                    return resultStatus;
                }
            }
            catch (Exception ex)
            {
                throw;
            }
            finally
            {
                if (dbCon.State == ConnectionState.Open)
                    dbCon.Close();
            }

        }
        public void InsertCelloMobileDataInDb(List<Mobile> mobileData, bool isBulk = false)
        {
            DataTable dt_MobileData = null;
            DataTable dt_MobileImages = null;
            List<int> dublicateIdsCheck = new List<int>();
            SqlConnection dbCon = new SqlConnection();
            dbCon.ConnectionString = Startup.dbCelloConnectionString;

            try
            {
                if (mobileData != null && mobileData.Count > 0)
                {
                    dt_MobileData = new DataTable();
                    dt_MobileData.Columns.Add("SNo", typeof(int));
                    dt_MobileData.Columns.Add("ProductId", typeof(int));
                    dt_MobileData.Columns.Add("MobileModelName", typeof(string));
                    dt_MobileData.Columns.Add("MobileBrandName", typeof(string));
                    dt_MobileData.Columns.Add("VariantInternalMemory", typeof(string));
                    dt_MobileData.Columns.Add("VariantRAM", typeof(string));
                    dt_MobileData.Columns.Add("RetailPrice", typeof(decimal));
                    dt_MobileData.Columns.Add("ActualPrice", typeof(decimal));
                    dt_MobileData.Columns.Add("DiscountPercentage", typeof(decimal));
                    dt_MobileData.Columns.Add("Colors", typeof(string));
                    dt_MobileData.Columns.Add("ReleaseDate", typeof(DateTime));
                    dt_MobileData.Columns.Add("SimSupportName", typeof(string));
                    dt_MobileData.Columns.Add("PhoneDimensions", typeof(string));
                    dt_MobileData.Columns.Add("Slimness", typeof(string));
                    dt_MobileData.Columns.Add("Weight", typeof(string));
                    dt_MobileData.Columns.Add("OperatingSystemName", typeof(string));
                    dt_MobileData.Columns.Add("ScreenSize", typeof(string));
                    dt_MobileData.Columns.Add("ScreenResolution", typeof(string));
                    dt_MobileData.Columns.Add("ScreenType", typeof(string));
                    dt_MobileData.Columns.Add("ScreenProtection", typeof(string));
                    dt_MobileData.Columns.Add("InternalMemory", typeof(string));
                    dt_MobileData.Columns.Add("RAM", typeof(string));
                    dt_MobileData.Columns.Add("CardSlot", typeof(string));
                    dt_MobileData.Columns.Add("CPU", typeof(string));
                    dt_MobileData.Columns.Add("Chipset", typeof(string));
                    dt_MobileData.Columns.Add("GPU", typeof(string));
                    dt_MobileData.Columns.Add("Type", typeof(string));
                    dt_MobileData.Columns.Add("Charging", typeof(string));
                    dt_MobileData.Columns.Add("FrontCamera", typeof(string));
                    dt_MobileData.Columns.Add("FrontFlashLight", typeof(string));
                    dt_MobileData.Columns.Add("FrontVideoRecording", typeof(string));
                    dt_MobileData.Columns.Add("BackCamera", typeof(string));
                    dt_MobileData.Columns.Add("BackFlashLight", typeof(string));
                    dt_MobileData.Columns.Add("BackVideoRecording", typeof(string));
                    dt_MobileData.Columns.Add("Bluetooth", typeof(string));
                    dt_MobileData.Columns.Add("ThreeG", typeof(string));
                    dt_MobileData.Columns.Add("FourG", typeof(string));
                    dt_MobileData.Columns.Add("FiveG", typeof(string));
                    dt_MobileData.Columns.Add("Radio", typeof(string));
                    dt_MobileData.Columns.Add("WiFi", typeof(string));
                    dt_MobileData.Columns.Add("NFC", typeof(string));
                    dt_MobileData.Columns.Add("SEO_Title", typeof(string));
                    dt_MobileData.Columns.Add("SEO_Description", typeof(string));
                    dt_MobileData.Columns.Add("SEO_Keywords", typeof(string));
                    dt_MobileData.Columns.Add("SEO_OgTitle", typeof(string));
                    dt_MobileData.Columns.Add("SEO_OgDescription", typeof(string));
                    dt_MobileData.Columns.Add("ShortDescription", typeof(string));
                    dt_MobileData.Columns.Add("Status", typeof(string));
                    dt_MobileData.Columns.Add("SourceURL", typeof(string));
                    dt_MobileData.Columns.Add("Gtin", typeof(string));
                    dt_MobileData.Columns.Add("Gtin13", typeof(string));

                    dt_MobileImages = new DataTable();
                    dt_MobileImages.Columns.Add("ProdId", typeof(int));
                    dt_MobileImages.Columns.Add("ImageTypeId", typeof(string));
                    dt_MobileImages.Columns.Add("ImagePath", typeof(string));
                    dt_MobileImages.Columns.Add("MobileColorId", typeof(int));
                    dt_MobileImages.Columns.Add("DateCreated", typeof(DateTime));

                    foreach (Mobile mobile in mobileData)
                    {
                        dt_MobileData.Rows.Add(new Object[]
                        {
                        Convert.ToInt32(mobile.MobileModel.SNo),
                        Convert.ToInt32(mobile.MobileModel.ProductId),
                        mobile.MobileModel.MobileModelName,
                        mobile.MobileBrand.MobileBrandName,
                        mobile.MobileModel.VariantInternalMemory,
                        mobile.MobileModel.VariantRAM,
                        Convert.ToDecimal(mobile.MobileModel.RetailPrice),
                        Convert.ToDecimal(mobile.MobileModel.ActualPrice),
                        Convert.ToDecimal(mobile.MobileModel.DiscountPercentage.Replace("%","")),
                        mobile.MobileModel.Colors,
                        mobile.MobileModel.ReleaseDate,
                        mobile.MobileModel.SimSupport,
                        mobile.MobileModel.PhoneDimensions,
                        mobile.MobileModel.Slimness ,
                        mobile.MobileModel.Weight,
                        mobile.MobileModel.OperatingSystem,
                        mobile.MobileDisplay.ScreenSize,
                        mobile.MobileDisplay.ScreenResolution,
                        mobile.MobileDisplay.ScreenType,
                        mobile.MobileDisplay.ScreenProtection,
                        mobile.MobileMemory.InternalMemory,
                        mobile.MobileMemory.RAM,
                        mobile.MobileMemory.CardSlot,
                        mobile.MobileProcessor.CPU,
                        mobile.MobileProcessor.Chipset,
                        mobile.MobileProcessor.GPU,
                        mobile.MobileBattery.Type,
                        mobile.MobileBattery.Charging,
                        mobile.MobileCamera.FrontCamera,
                        mobile.MobileCamera.FrontFlashLight,
                        mobile.MobileCamera.FrontVideoRecording,
                        mobile.MobileCamera.BackCamera,
                        mobile.MobileCamera.BackFlashLight,
                        mobile.MobileCamera.BackVideoRecording,
                        mobile.MobileModel.Bluetooth,
                        mobile.MobileModel.ThreeG,
                        mobile.MobileModel.FourG,
                        mobile.MobileModel.FiveG,
                        mobile.MobileModel.Radio,
                        mobile.MobileModel.WiFi,
                        mobile.MobileModel.NFC,
                        mobile.MobileModel.SEO_Title,
                        mobile.MobileModel.SEO_Description,
                        mobile.MobileModel.SEO_Keywords,
                        mobile.MobileModel.SEO_OgTitle,
                        mobile.MobileModel.SEO_OgDescription,
                        mobile.MobileModel.ShortDescription,
                        mobile.MobileModel.Status,
                        mobile.MobileModel.ProductURL,
                        mobile.MobileModel.Gtin,
                        mobile.MobileModel.Gtin13
                        });

                        if (!dublicateIdsCheck.Contains(mobile.MobileModel.ProductId))
                        {
                            //if (mobile.MobileModel != null && mobile.MobileModel.Images != null && mobile.MobileModel.Images.Count > 0)
                            //{
                            //    for (int j = 0; j < mobile.MobileModel.Images.Count; j++)
                            //    {
                            //        dt_MobileImages.Rows.Add(new Object[]
                            //        {
                            //            mobile.MobileModel.ProductId,
                            //            1,
                            //            Convert.ToString(mobile.MobileModel.Images[j]) ,
                            //            DateTime.Now.AddHours(5).ToString("dddd, dd MMMM yyyy hh:mm tt")
                            //        });
                            //    }

                            //    dublicateIdsCheck.Add(mobile.MobileModel.ProductId);
                            //}

                            //DataLayer.StateLoge("Image path before db insertion");

                            if (mobile.MobileModel != null && mobile.MobileModel.MobileImages != null && mobile.MobileModel.MobileImages.Count > 0)
                            {
                                for (int j = 0; j < mobile.MobileModel.MobileImages.Count; j++)
                                {
                                    dt_MobileImages.Rows.Add(new Object[]
                                    {
                                        mobile.MobileModel.ProductId,
                                        1,
                                        Convert.ToString(mobile.MobileModel.MobileImages[j].ImagePath),
                                        mobile.MobileModel.MobileImages[j].ColorId,
                                        DateTime.Now.AddHours(5).ToString("dddd, dd MMMM yyyy hh:mm tt")
                                    });

                                    // DataLayer.StateLoge("Img " + (j + 1) + " path = " + Convert.ToString(mobile.MobileModel.MobileImages[j].ImagePath));
                                }

                                dublicateIdsCheck.Add(mobile.MobileModel.ProductId);
                            }
                        }
                    }
                }

                using (SqlCommand cmd = new SqlCommand("uspAddMobileData", dbCon))
                {
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandTimeout = 0;

                    SqlParameter sqlParam_Md = cmd.Parameters.AddWithValue("@MobileData", dt_MobileData);
                    sqlParam_Md.SqlDbType = SqlDbType.Structured;

                    SqlParameter sqlParam_mi = cmd.Parameters.AddWithValue("@MobileImages", dt_MobileImages);
                    sqlParam_mi.SqlDbType = SqlDbType.Structured;
                    SqlParameter sqlParam_ib = cmd.Parameters.AddWithValue("@isBulk", isBulk);

                    if (dbCon.State == ConnectionState.Closed)
                    {
                        dbCon.Open();
                    }


                    cmd.ExecuteScalar();
                }
            }
            catch (Exception ex)
            {
                throw;
            }
            finally
            {
                if (dbCon.State == ConnectionState.Open)
                    dbCon.Close();
            }

        }

        public List<MobileColor> GetAllMobileColorIds()
        {
            SqlConnection dbCon = new SqlConnection();
            dbCon.ConnectionString = _connString;// ConfigurationManager.AppSettings["connectionString"];

            List<Models.MobileColor> colorList = null;

            try
            {
                using (SqlCommand cmd = new SqlCommand("uspGetAllMobileColorIds", dbCon))
                {
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandTimeout = 0;

                    if (dbCon.State == ConnectionState.Closed)
                    {
                        dbCon.Open();
                    }

                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            colorList = new List<Models.MobileColor>();

                            while (reader.Read())
                            {
                                colorList.Add(new Models.MobileColor
                                {
                                    MobileColorId = Convert.ToInt32(reader["MobileColorId"]),
                                    MobileColorName = Convert.ToString(reader["MobileColorName"])
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                return null;
            }
            finally
            {
                if (dbCon.State == ConnectionState.Open)
                    dbCon.Close();
            }

            return colorList;
        }

        public List<MobileColor> GetExistingMobileImages(string productName)
        {
            SqlConnection dbCon = new SqlConnection();
            try
            {
                List<MobileColor> imagesList = null;

                dbCon.ConnectionString = _connString;// ConfigurationManager.AppSettings["connectionString"];
                using (SqlCommand command = new SqlCommand("uspGetExistingMobileImages", dbCon))
                {
                    command.CommandType = CommandType.StoredProcedure;
                    command.Parameters.AddWithValue("@ProductName", productName);

                    if (dbCon.State == ConnectionState.Closed)
                    {
                        dbCon.Open();
                    }

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        if (reader.HasRows)
                        {
                            imagesList = new List<MobileColor>();

                            while (reader.Read())
                            {
                                imagesList.Add(new MobileColor
                                {
                                    ImagePath = Convert.ToString(reader["ImagePath"]),
                                    MobileColorId = Convert.ToInt32(reader["MobileColorId"]),
                                    MobileColorName = Convert.ToString(reader["MobileColorName"])
                                });
                            }
                        }
                        else
                            return null;
                    }
                }
                return imagesList;
            }
            catch (Exception ex)
            {
                throw;
            }
            finally
            {
                if (dbCon.State == ConnectionState.Open)
                    dbCon.Close();
            }
        }

        public Models.MobileColor GetMobileColorId(string colorName)
        {
            SqlConnection dbCon = new SqlConnection();
            dbCon.ConnectionString = _connString;// ConfigurationManager.AppSettings["connectionString"];

            Models.MobileColor color = new Models.MobileColor();

            try
            {
                using (SqlCommand command = new SqlCommand("uspGetMobileColorId", dbCon))
                {
                    command.CommandType = CommandType.StoredProcedure;
                    command.Parameters.AddWithValue("@MobileColorName", colorName);
                    command.CommandTimeout = 120;

                    if (dbCon.State == ConnectionState.Closed)
                    {
                        dbCon.Open();
                    }

                    color.MobileColorId = Convert.ToInt32(command.ExecuteScalar());
                    color.MobileColorName = colorName;
                }
            }
            catch (Exception ex)
            {
                throw;
            }
            finally
            {
                if (dbCon.State == ConnectionState.Open)
                    dbCon.Close();
            }

            return color;
        }

        public static void StateLoge(string message)
        {
            File.AppendAllText("Loge File here", message + System.Environment.NewLine);

        }
    }
}

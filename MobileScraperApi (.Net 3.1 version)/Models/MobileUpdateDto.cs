using MobileScraperApi.Helper;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json.Serialization;
using System.Threading.Tasks;

namespace MobileScraperApi.Models
{

    #region |Payload|
    public class MobileUpdateDto
    {
        public int? Id { get; set; }        // optional: prefer Id for update
        public string Url { get; set; }     // or identify by Url
        public string Name { get; set; }
        public string Price { get; set; }
    }
    public class PhonePrice
    {
        public string SalePrice { get; set; }
        public string MarketPrice { get; set; }
        public string DiscountPercentage { get; set; }
    }
    public class MobileDetailsPayload
    {
        public int ProductId { get; set; }
        public string Make { get; set; }
        public string Name { get; set; }
        public string Variant { get; set; }
        public PhonePrice pPrice { get; set; }
        public List<String> Colors { get; set; }
        public List<String> Images { get; set; }
        public string Battery { get; set; }
        public string PriceOyeURL { get; set; }
        public string Status { get; set; }
        public string Gtin { get; set; }
        public string Gtin13 { get; set; }
        public Root productData1 { get; set; }
        public string PinpackUrl { get; set; }
    }

    public class Root
    {
        public ProductConfig product_config { get; set; }
        public DataSet dataSet { get; set; }
        public Dictionary<string, ProductColorImages> product_color_images { get; set; }
    }

    public class ProductConfig
    {
        public Dictionary<string, Dictionary<string, List<ProductPrice>>> dataPrices { get; set; }
        public Dictionary<string, List<string>> aColorSize { get; set; }
        public int selectedIndex { get; set; }
        public string base_url { get; set; }
        public string po_api_url { get; set; }
        public string selectedColor { get; set; }
        public string selectedSize { get; set; }
        public string selectedStoreLink { get; set; }
        public string selectedStorePrice { get; set; }
        public string selectedStoreName { get; set; }
        public int selectedStoreId { get; set; }
        public int selectedFlavorId { get; set; }
        public string selectedProductGift { get; set; }
        public int productStockQuantity { get; set; }
        public bool selectedWaitList { get; set; }
        public int selectedProductId { get; set; }
        public List<ProductPrice> selectedDataprice { get; set; }
    }

    public class ProductPrice
    {
        public int product_id { get; set; }
        public int flavor_id { get; set; }
        public string product_price { get; set; }
        public string gift { get; set; }
        public string product_warranty { get; set; }
        public string product_availability { get; set; }
        public int store_id { get; set; }
        public string store_name { get; set; }
        public string store_link { get; set; }
        public string retail_price { get; set; }
        public int stock_qty { get; set; }
        public int saving_percent { get; set; }
        public AddonPrice addon_price { get; set; }
        public string product_size { get; set; }
        public string product_color { get; set; }
    }

    public class AddonPrice
    {
        public AddonItem extended_warranty { get; set; }
        public AddonItem waada { get; set; }
        public AddonItem gift_wrap { get; set; }
    }

    public class AddonItem
    {
        public int price { get; set; }
        public int coverage { get; set; }
        public string name { get; set; }
    }

    public class SidebarLink
    {
        public Category category { get; set; }
    }

    public class Category
    {
        public string name { get; set; }
        public string slug { get; set; }
        public object id { get; set; }
        public List<SubCategory> subCategory { get; set; }
        public List<DataSetItem> dataSet { get; set; }
    }

    public class SubCategory
    {
        public string url { get; set; }
        public string name { get; set; }
        public string slug { get; set; }
        public object id { get; set; }
        public List<DataSetItem> dataSet { get; set; }
    }

    public class DataSetItem
    {
        public int id { get; set; }
        public string name { get; set; }
        public string slug { get; set; }
        public string brand_img { get; set; }
        public int? ProductCategory_id { get; set; }
        public int? nav_rank { get; set; }
    }

    public class PriceList
    {
        public int id { get; set; }
        public int ProductCategory_id { get; set; }
        public string title { get; set; }
        public string slug { get; set; }
        public string category { get; set; }
        public string category_slug { get; set; }
    }

    public class DataSet
    {
        public int id { get; set; }
        public int ProductCategory_id { get; set; }
        public int store_id { get; set; }
        public string badge { get; set; }
        public string accessories { get; set; }
        public string title { get; set; }
        [JsonConverter(typeof(ObjectToStringConverter))]
        public string specification { get; set; }
        public string slug { get; set; }
        public string product_status { get; set; }
        public int care_pack_status { get; set; }
        public int sheenpay_status { get; set; }
        public int expected_price { get; set; }
        public string warranty { get; set; }
        public string brand_name { get; set; }
        public string category_name { get; set; }
        public string brand_slug { get; set; }
        public string category_slug { get; set; }
        public string least_price { get; set; }
    }

    public class Size : ProductPrice { }

    public class Bank
    {
        public int id { get; set; }
        public string name { get; set; }
        public int status { get; set; }
        public string description { get; set; }
    }

    public class SummaryAttributes
    {
        public AttributeItem approved { get; set; }
        public AttributeItem shipping { get; set; }
        public AttributeItem delivery { get; set; }
        public AttributeItem screen_size { get; set; }
        public AttributeItem ram { get; set; }
        public AttributeItem type { get; set; }
        public AttributeItem back_camera { get; set; }
    }

    public class AttributeItem
    {
        public string title { get; set; }
        public string key { get; set; }
        public string icon { get; set; }
        public string sub_titles { get; set; }
    }

    public class ProductColorImages
    {
        public List<ImageData> large { get; set; }
    }
    public class ImageData
    {
        public string Url { get; set; }
        public string Base64 { get; set; }
    }

    public class Addon
    {
        public int id { get; set; }
        public string addon_id { get; set; }
        public string name { get; set; }
        public AddonOptions options { get; set; }
    }

    public class AddonOptions
    {
        public string title { get; set; }
        public string coverage { get; set; }
        public string insurance { get; set; }
        public string terms { get; set; }
        public string title_display_text { get; set; }
        public string maxprice { get; set; }
    }
    public class DataAdapter
    {
        public List<ProductCard> similar_product { get; set; }
        public List<ProductCard> upgrade_premium { get; set; }
        public List<ProductCard> top_seller { get; set; }
        public List<ProductCard> go_together_product { get; set; }
        public List<ProductCard> popular_among_customer { get; set; }
        public List<ProductCard> similar_brand_product { get; set; }
    }
    public class ProductCard
    {
        public string product_title { get; set; }
        public string product_image { get; set; }
        public string product_slug { get; set; }
        public string product_status { get; set; }
        public double average_rating { get; set; }
        public int total_reviews { get; set; }
        public string product_brand_name { get; set; }
        public string product_category_slug { get; set; }
        public string product_brand_slug { get; set; }
        public double lowest_price { get; set; }
        public string retail_price { get; set; }
    }
    public class RatingsData
    {
        public int total { get; set; }
        public List<object> data { get; set; }
    }

    #endregion

    #region |MobileDetails to be maped with payload|

    public class PhoneDisplay
    {
        public string screenSize { get; set; }
        public string screenResolution { get; set; }
        public string screenType { get; set; }
        public string screenProtection { get; set; }
    }
    public class PhoneMemory
    {
        public string internalMemory { get; set; }
        public string ram { get; set; }
        public string cardSlot { get; set; }
    }
    public class PhonePerformance
    {
        public string Processor { get; set; }
        public string GPU { get; set; }
    }
    public class PhoneCamera
    {
        public string FrontCamera { get; set; }
        public string FrontFlashLight { get; set; }
        public string FrontVideoRecording { get; set; }
        public string BackFlashLight { get; set; }
        public string BackCamera { get; set; }
        public string BackVideoRecording { get; set; }
    }
    public class PhoneConnectivity
    {
        public string Bluetooth { get; set; }
        public string threeG { get; set; }
        public string FourGLTE { get; set; }
        public string FiveG { get; set; }
        public string Radio { get; set; }
        public string WiFi { get; set; }
        public string NFC { get; set; }
    }
    public class SeoTags
    {
        public string metaTitle { get; set; }
        public string metaDescription { get; set; }
        public string metaKeywords { get; set; }
        public string ogTitle { get; set; }
        public string ogDescription { get; set; }
    }
    public class PhoneGeneralFeatures
    {
        public string ReleaseDate { get; set; }
        public string SimSupport { get; set; }
        public string PhoneDimensions { get; set; }
        public string PhoneWeight { get; set; }
        public string OperatingSystem { get; set; }
    }
    public class MobileDetails
    {
        public int ProductId { get; set; }
        public string Make { get; set; }
        public string Name { get; set; }
        public string Variant { get; set; }
        public PhonePrice pPrice { get; set; }
        public List<String> Colors { get; set; }
        public List<String> Images { get; set; }
        public PhoneGeneralFeatures gFeatures { get; set; }
        public PhoneDisplay pDisplay { get; set; }
        public PhoneMemory pMemory { get; set; }
        public PhonePerformance pPerformance { get; set; }
        public string Battery { get; set; }
        public PhoneCamera pCamera { get; set; }
        public PhoneConnectivity pConnectivity { get; set; }
        public SeoTags pSeoTags { get; set; }
        public string URL { get; set; }
        public string Status { get; set; }
        public string Gtin { get; set; }
        public string Gtin13 { get; set; }
    }

    #endregion

    #region |Mobile|

    public class Mobile
    {
        public MobileBrand MobileBrand { get; set; }
        public MobileModel MobileModel { get; set; }
        public MobileDisplay MobileDisplay { get; set; }
        public MobileMemory MobileMemory { get; set; }
        public MobileProcessor MobileProcessor { get; set; }
        public MobileBattery MobileBattery { get; set; }
        public MobileCamera MobileCamera { get; set; }
        public MobileFeatures MobileFeatures { get; set; }
    }
    public class MobileFeatures
    {
        public int MobileModelId { get; set; }
        public string Sensors { get; set; }
        public string Audio { get; set; }
        public string Torch { get; set; }
        public string Extra { get; set; }
    }
    public class MobileCamera
    {
        public int MobileModelId { get; set; }
        public string FrontCamera { get; set; }
        public string FrontFlashLight { get; set; }
        public string FrontVideoRecording { get; set; }
        public string BackCamera { get; set; }
        public string BackFlashLight { get; set; }
        public string BackVideoRecording { get; set; }
    }
    public class MobileBattery
    {
        public int MobileModelId { get; set; }
        public string Type { get; set; }
        public string Charging { get; set; }
    }
    public class MobileProcessor
    {
        public int MobileModelId { get; set; }
        public string CPU { get; set; }
        public string Chipset { get; set; }
        public string GPU { get; set; }
    }
    public class MobileMemory
    {
        public int MobileModelId { get; set; }
        public string InternalMemory { get; set; }
        public string RAM { get; set; }
        public string CardSlot { get; set; }
    }
    public class MobileDisplay
    {
        public int MobileModelId { get; set; }
        public string ScreenSize { get; set; }
        public string ScreenResolution { get; set; }
        public string ScreenType { get; set; }
        public string ScreenProtection { get; set; }
    }
    public class MobileImage
    {
        public int ColorId { get; set; }
        public string ImagePath { get; set; }
    }

    public class MobileModel
    {
        public int SNo { get; set; }
        public int MobileModelId { get; set; }
        public int MobileId { get; set; }
        public string MobileModelName { get; set; }
        public string VariantInternalMemory { get; set; }
        public string VariantRAM { get; set; }
        public int MobileBrandId { get; set; }
        public int ProductId { get; set; }
        public double ActualPrice { get; set; }
        public double RetailPrice { get; set; }
        public string DiscountPercentage { get; set; }
        public DateTime ReleaseDate { get; set; }
        public string SimSupport { get; set; }
        public string PhoneDimensions { get; set; }
        public string Slimness { get; set; }
        public string Weight { get; set; }
        public string OperatingSystem { get; set; }
        public string Colors { get; set; }
        public string WLAN { get; set; }
        public string TwoG { get; set; }
        public string ThreeG { get; set; }
        public string FourG { get; set; }
        public string FiveG { get; set; }
        public string Bluetooth { get; set; }
        public string GPS { get; set; }
        public string Radio { get; set; }
        public string WiFi { get; set; }
        public string NFC { get; set; }
        public List<string> Images { get; set; }
        public List<MobileImage> MobileImages { get; set; }
        public string ProductURL { get; set; }
        public string SEO_Title { get; set; }
        public string SEO_Description { get; set; }
        public string SEO_Keywords { get; set; }
        public string SEO_OgTitle { get; set; }
        public string SEO_OgDescription { get; set; }
        public string ShortDescription { get; set; }
        public string Status { get; set; }
        public string PinpackURL { get; set; }
        public string Gtin { get; set; }
        public string Gtin13 { get; set; }
    }
    public class MobileBrand
    {
        public int MobileBrandId { get; set; }
        public string MobileBrandName { get; set; }
    }

    #endregion

    #region |Database Mobile Product Model|
    public class ProductStatus
    {
        public int ProductStatusID { get; set; }
        public ProductStatusType ProductStatusType { get; set; }
    }

    public enum ProductStatusType
    {
        AvailableForRent = 1,
        AwaitingRentApproval = 2,
        Approved = 3,
        Rejected = 4,
        DeliveredToRenter = 5,
        ReceivedByRenter = 6,
        DeliveredToOwner = 7,
        ReceivedByOwner = 8,
        Archived = 9,
        Deleted = 10,
        Offline = 11,
        ImagesBeforeRentByOwner = 12,
        ImagesBeforeRentByRenter = 13,
        ImagesAfterRentByRenter = 14,
        ImagesAfterRentByOwnerOnDispute = 15,
        TransactionCompletedByOwner = 16,
        TransactionCompletedByRenter = 17,
        RequestCancelledByRenter = 18,
        RenterImageBeforeRentByOwner = 19,
        OfflineOnFacilitatorBusy = 20,
        ProductRejected = 21
    }
    public class InternalMemory
    {
        public int InternalMemoryId { get; set; }
        public string InternalMemoryName { get; set; }
    }
    public class RamMemory
    {
        public int RamMemoryId { get; set; }
        public string RamMemoryName { get; set; }
    }
    public class MobileVariant
    {
        public double ActualPrice { get; set; }
        public double RetailPrice { get; set; }
        public InternalMemory InternalMemory { get; set; }
        public RamMemory RamMemory { get; set; }
    }
    public class ProductTransactionType
    {
        public int ProductTransactionTypeId { get; set; }
        public ProductTransactionTypeName ProductTransactionTypeName { get; set; }
    }

    public enum ProductTransactionTypeName
    {
        Rent = 1,
        RentoToOwn = 2,
        Both = 3,
        Sell = 4
    }
    public class DeviceStatus
    {
        public int DeviceStatusId { get; set; }
        public string DeviceStatusName { get; set; }
    }

    public class ProductImage
    {
        //public int ProdImageId { get; set; }
        //public string ImagePath { get; set; }
        //public byte[] ImageBytes { get; set; }
        //public string Extension { get; set; }
        //public DateTime DateCreated { get; set; }
        //public DateTime DateModified { get; set; }
        //public ImageStatus ImageStatus { get; set; }

        public byte[] ByteCode { get; set; }
        public string Extension { get; set; }
        public bool IsCover { get; set; }
        public string Uri { get; set; }
    }
    public class MobileProduct
    {
        public int OrderId { get; set; }
        public int ProductId { get; set; }
        public string ProductName { get; set; }
        public int Quantity { get; set; }
        public int OwnerID { get; set; }
        public Category Category { get; set; }
        public ProductStatus ProductStatus { get; set; }
        public MobileBrand MobileBrand { get; set; }
        public MobileModel MobileModel { get; set; }
        public MobileVariant MobileVariant { get; set; }
        public int MinimumQuantity { get; set; } = 1;
        public string Description { get; set; }
        public float DepositRequired { get; set; }
        public double ActualPrice { get; set; }
        public double RetailPrice { get; set; }
        public ProductTransactionType ProductTransactionType { get; set; }
        public DateTime DateCreated { get; set; }
        public DateTime DateUpdated { get; set; }
        public DeviceStatus DeviceStatus { get; set; }
        public List<ProductImage> ProductImages { get; set; }
        public string CoverImage { get; set; }
        public int TotalRecords { get; set; }
        public string SEO_Title { get; set; }
        public string SEO_Description { get; set; }
        public string SEO_Keywords { get; set; }
        public string SEO_OgTitle { get; set; }
        public string SEO_OgDescription { get; set; }
        public string Video_URL { get; set; }
        public string ShortDescription { get; set; }
        public string LongDescription { get; set; }
        public bool IsPopular { get; set; }
        public bool IsLatest { get; set; }
        public bool IsUpcoming { get; set; }
        public string PostedOn { get; set; }
        public string URL_Slug { get; set; }
    }

    #endregion

    #region |SEO tags modesl|
    public class MemoryVariants
    {
        public string InternalMemory { get; set; }
        public string RAM { get; set; }
    }

    #endregion

    public class Result
    {
        public int Id { get; set; }
        public int StatusId { get; set; }
        public string Message { get; set; }
    }

    public class MobileColor
    {
        public int MobileColorId { get; set; }
        public string MobileColorName { get; set; }
        public string ImagePath { get; set; }
    }

    public static class ExtensionMethods
    {
        public static string CapitalizeFirstLetter(this string s)
        {
            if (String.IsNullOrEmpty(s))
                return s;
            if (s.Length == 1)
                return s.ToUpper();
            return s.Remove(1).ToUpper() + s.Substring(1);
        }
    }
}

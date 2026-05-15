using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace MobileScraperApi.Models
{
    public class MobileListItem
    {
        public int Id { get; set; }
        public string ProductName { get; set; }
        public string PriceOyeeUrl { get; set; }
        public string PinpackUrl { get; set; }
    }
}

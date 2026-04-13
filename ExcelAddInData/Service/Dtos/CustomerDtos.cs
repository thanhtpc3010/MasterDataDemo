using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelAddInData.Service.Dtos
{
    public class CustomerDtos
    {
        [ExcelColumn("Mã Khách Hàng")]
        public string CustomerId { get; set; }
        [ExcelColumn("Tên Khách Hàng")]
        public string CustomerName { get; set; }
        [ExcelColumn("Quốc gia")]
        public string Nation {  get; set; }
        [ExcelColumn("Email")]
        public string Email {  get; set; }
        [ExcelColumn("Hạn mức tín dụng")]
        public decimal CreditLimit { get; set; }
        [ExcelColumn("Thông báo lỗi")]
        public string ImportError   { get; set; }
    }
}

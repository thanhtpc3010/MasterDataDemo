using MasterDataDemo.Domain.Attribution;

namespace MasterDataDemo.Application.Dtos
{
    public class CustomerDtos
    {
        public int Id { get; set; }
        [ExcelColumn("Mã Khách Hàng", isRequired: true)]
        public required string CustomerId {  get; set; }
        [ExcelColumn("Tên Khách Hàng", isRequired: true)]
        public required string CustomerName { get; set; }
        [ExcelColumn("Quốc gia")]
        public string Nation { get; set; }
        [ExcelColumn("Email")]
        public string Email { get; set; }
        [ExcelColumn("Hạn mức tín dụng")]
        public decimal CreditLimit { get; set; }
        [ExcelColumn("Thông báo lỗi")]
        public string? ImportError {  get; set; }

        public List<string> ErrorFields { get; set; } = new List<string>();
    }
}

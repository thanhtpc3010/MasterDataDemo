using MasterDataDemo.Application.Dtos;

namespace MasterDataDemo.Domain.Constant
{
    public class ExcelMappingConfig
    {
        public static readonly Dictionary<string, string> CustomerImport = new() 
        {
            {"Mã Khách Hàng" , nameof (CustomerDtos.CustomerId) },
            {"Tên Khách Hàng" , nameof(CustomerDtos.CustomerName)  },
            {"Quốc gia" , nameof(CustomerDtos.Nation) },
            {"Email" , nameof(CustomerDtos.Email) },
            {"Hạn mức tín dụng" , nameof(CustomerDtos.CreditLimit) }
        };
        public static readonly Dictionary<string, string> PortImport = new()
        {
            {"Mã Cảng" , nameof (PortDtos.PortId) },
            {"Tên Cảng", nameof(PortDtos.PortName) },
            {"Quốc gia" , nameof(PortDtos.Nation) },
            {"Trạng thái hoạt động" , nameof(PortDtos.IsActive) },
            {"Ngày mở" , nameof(PortDtos.OpenDay) }
        };

    }
}

using MasterDataDemo.Domain.Attribution;

namespace MasterDataDemo.Application.Dtos
{
    public class PortDtos
    {
        public int Id { get; set; }
        [ExcelColumn("Mã Cảng")]
        public required string PortId {  get; set; }
        [ExcelColumn("Tên Cảng")]
        public required string PortName { get; set; }
        [ExcelColumn("Quốc gia")]
        public string Nation { get; set; }
        [ExcelColumn("Trạng thái hoạt động")]
        public bool IsActive { get; set; }
        [ExcelColumn("Ngày mở")]
        public DateTime OpenDay { get; set; }
        [ExcelColumn("Thông báo lỗi")]
        public string? ImportError   { get; set; }
        public List<string> ErrorFields { get; set; } = new List<string>();
    }
}

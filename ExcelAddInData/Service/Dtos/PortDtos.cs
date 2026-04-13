using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelAddInData.Service.Dtos
{
    public class PortDtos
    {
        [ExcelColumn("Mã Cảng")]
        public string PortId { get; set; }
        [ExcelColumn("Tên Cảng")]
        public string PortName { get; set; }
        [ExcelColumn("Quốc gia")]
        public string Nation {  get; set; }
        [ExcelColumn("Trạng thái hoạt động")]
        public bool IsActive { get; set; }
        [ExcelColumn("Ngày mở")]
        public DateTime OpenDay { get; set; }
        [ExcelColumn("Thông báo lỗi")]
        public string ImportError { get; set; }
    }
}

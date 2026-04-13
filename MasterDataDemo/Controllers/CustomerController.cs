using MasterDataDemo.Application.Dtos;
using MasterDataDemo.Application.Service.Command;
using MasterDataDemo.Application.Service.Query;
using Microsoft.AspNetCore.Http.HttpResults;
using Microsoft.AspNetCore.Mvc;
using static Microsoft.EntityFrameworkCore.DbLoggerCategory;

namespace MasterDataDemo.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class CustomerController : ControllerBase
    {
        private readonly CustomerCommand command;
        private readonly CustomerQuery query;

        public CustomerController(CustomerCommand com, CustomerQuery querry)
        {
            command = com;
            query = querry;
        }
        [HttpGet("customer")]
        public async Task<IActionResult> GetAll()
        {
            var result = await query.GetAllAsync();
            return Ok(result);
        }
        [HttpGet("{id}")]
        public async Task<IActionResult> GetById(int id)
        {
            var result = await query.GetByIdAsync(id);
            if (result == null) return NotFound("Không tìm thấy khách hàng");
            return Ok(result);
        }
        [HttpPost]
        public async Task<IActionResult> Create([FromBody] CustomerDtos dto)
        {
            if (dto == null) return BadRequest("Dữ liệu không hợp lệ");
            await command.CreateAsync(dto);
            return Ok(new { message = "Thêm mới thành công" });
        }
        [HttpPost("bulk")]
        public async Task<IActionResult> CreateBulk([FromBody] List<CustomerDtos> dtos)
        {
            var result = await command.CreateRangeAsync(dtos);
            if (result.Any(x => !string.IsNullOrEmpty(x.ImportError)))
            {
                return BadRequest(new { success = false, data = result, message = "Lỗi dữ liệu" });
            }
            return Ok(new { success = false,data=result, message = "Thành công" });
        }
        [HttpPut("{id}")]
        public async Task<IActionResult> Update(int id, [FromBody] CustomerDtos dto)
        {
            await command.UpdateAsync(id, dto);
            return Ok(new { message = "Cập nhật thành công" });
        }
        [HttpDelete("{id}")]
        public async Task<IActionResult> Delete(int id)
        {
            await command.DeleteAsync(id);
            return Ok(new { message = "Đã xóa khách hàng" });
        }
    }
}

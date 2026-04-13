using MasterDataDemo.Application.Dtos;

namespace MasterDataDemo.Application.Service.Command.Interface
{
    public interface ICustomerCommand : IBaseCommand<CustomerDtos>
    {
        Task<List<CustomerDtos>> CreateRangeAsync(List<CustomerDtos> dtos);
    }
}

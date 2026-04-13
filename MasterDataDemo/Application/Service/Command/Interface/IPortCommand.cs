using MasterDataDemo.Application.Dtos;

namespace MasterDataDemo.Application.Service.Command.Interface
{
    public interface IPortCommand : IBaseCommand<PortDtos>
    {
        Task<List<PortDtos>> CreateRangeAsync(List<PortDtos> dtos);
    }
}

using MasterDataDemo.Application.Dtos;
using Microsoft.ApplicationInsights.Extensibility.Implementation;

namespace MasterDataDemo.Application.Service.Command.Interface
{
    public interface IBaseCommand<TDtos>
    {
        Task CreateAsync(TDtos dto);
        Task<List<TDtos>> CreateRangeAsync(List<TDtos> dtos);
        Task UpdateAsync(int id, TDtos dto);
        Task DeleteAsync(int id);
    }
}

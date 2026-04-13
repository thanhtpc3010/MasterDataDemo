namespace MasterDataDemo.Application.Service.Query.Interface
{
    public interface IBaseQuery<TDtos>
    {
        Task<TDtos> GetByIdAsync(int id);
        Task<List<TDtos>> GetAllAsync();
    }
}

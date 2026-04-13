using MasterDataDemo.Application.Dtos;
using MasterDataDemo.Application.Service.Query.Interface;
using MasterDataDemo.Infrastructure;
using Microsoft.EntityFrameworkCore;

namespace MasterDataDemo.Application.Service.Query
{
    public class PortQuery : IBaseQuery<PortDtos>
    {
        private readonly ApplicationDbContext context;
        public PortQuery(ApplicationDbContext port) => context = port;

        public async Task<PortDtos?> GetByIdAsync(int id)
        {
            return await context.Ports
                .Where(x => x.Id == id)
                .Select(x => new PortDtos
                {
                    Id = x.Id,
                    PortId = x.PortCode,
                    PortName = x.PortName,
                    Nation=x.Nation,
                    IsActive = x.IsActive ?? true,
                    OpenDay = x.OpenDay,
                })
                .FirstOrDefaultAsync();
        }

        public async Task<List<PortDtos>> GetAllAsync()
        {
            return await context.Ports
                .AsNoTracking()
                .Select(x => new PortDtos
                {
                    Id = x.Id,
                    PortId = x.PortCode,
                    PortName = x.PortName,
                    Nation=x.Nation,
                    IsActive = x.IsActive ?? true,
                    OpenDay = x.OpenDay,
                })
                .ToListAsync();
        }
    }
}

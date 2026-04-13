using MasterDataDemo.Application.Dtos;
using MasterDataDemo.Application.Service.Query.Interface;
using MasterDataDemo.Infrastructure;
using Microsoft.EntityFrameworkCore;

namespace MasterDataDemo.Application.Service.Query
{
    public class CustomerQuery : IBaseQuery<CustomerDtos>
    {
        private readonly ApplicationDbContext context;
        public CustomerQuery(ApplicationDbContext cus) => context = cus;

        public async Task<CustomerDtos?> GetByIdAsync(int id)
        {
            return await context.Customers
                .Where(x => x.Id == id)
                .Select(x => new CustomerDtos
                {
                    Id = x.Id,
                    CustomerId = x.CustomerCode,
                    CustomerName = x.CustomerName,
                    Nation=x.Nation,
                    Email = x.Email,
                    CreditLimit = x.CreditLimit
                })
                .FirstOrDefaultAsync();
        }

        public async Task<List<CustomerDtos>> GetAllAsync()
        {
            return await context.Customers
                .AsNoTracking()
                .Select(x => new CustomerDtos
                {
                    Id = x.Id,
                    CustomerId = x.CustomerCode,
                    CustomerName = x.CustomerName,
                    Nation = x.Nation,
                    Email = x.Email,
                    CreditLimit = x.CreditLimit
                })
                .ToListAsync();
        }
    }
}

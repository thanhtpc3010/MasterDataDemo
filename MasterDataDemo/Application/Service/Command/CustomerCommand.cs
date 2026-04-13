using MasterDataDemo.Application.Dtos;
using MasterDataDemo.Application.Service.Command.Interface;
using MasterDataDemo.Domain;
using MasterDataDemo.Infrastructure;
using Microsoft.EntityFrameworkCore;
using Microsoft.VisualBasic;

namespace MasterDataDemo.Application.Service.Command
{
    public class CustomerCommand : ICustomerCommand
    {
        private readonly ApplicationDbContext context;
        public CustomerCommand(ApplicationDbContext cus) => context =cus ;

        public async Task CreateAsync(CustomerDtos dto)
        {
            var entity = new Customer
            {
                CustomerCode = dto.CustomerId,
                CustomerName = dto.CustomerName,
                Nation = dto.Nation,
                Email = dto.Email,
                CreditLimit = dto.CreditLimit,
            };
            context.Customers.Add(entity);
            await context.SaveChangesAsync();
        }

        public async Task<List<CustomerDtos>> CreateRangeAsync(List<CustomerDtos> dtos)
        {
            if (dtos == null || !dtos.Any()) throw new Exception("Danh sách dữ liệu trống");

            var incomingCodes = dtos.Select(d => d.CustomerId).Where(id => !string.IsNullOrEmpty(id)).ToList();

            var existingCustomers = await context.Customers
                .Where(c => incomingCodes.Contains(c.CustomerCode))
                .ToListAsync();

            var entitiesToAdd = new List<Customer>();
            var entitiesToUpdate = new List<Customer>();

            foreach (var dto in dtos)
            {
                dto.ErrorFields = dto.ErrorFields ?? new List<string>();
                var errorMessages = new List<string>();

                if (string.IsNullOrWhiteSpace(dto.CustomerId))
                {
                    errorMessages.Add("Mã Khách Hàng không được để trống.");
                    dto.ErrorFields.Add(nameof(dto.CustomerId));
                }
                if (string.IsNullOrWhiteSpace(dto.CustomerName))
                {
                    errorMessages.Add("Tên Khách Hàng không được để trống.");
                    dto.ErrorFields.Add(nameof(dto.CustomerName));
                }

                if (dtos.Count(x => x.CustomerId == dto.CustomerId) > 1)
                {
                    errorMessages.Add($"Mã {dto.CustomerId} bị lặp lại trong file.");
                    dto.ErrorFields.Add(nameof(dto.CustomerId));
                }

                if (!string.IsNullOrEmpty(dto.Email) && !IsValidEmail(dto.Email))
                {
                    errorMessages.Add("Email không hợp lệ.");
                    dto.ErrorFields.Add(nameof(dto.Email));
                }

                if (errorMessages.Any())
                {
                    dto.ImportError = string.Join(" | ", errorMessages);
                    continue;
                }
                dto.ImportError = null;

                var existingEntity = existingCustomers.FirstOrDefault(c => c.CustomerCode == dto.CustomerId);

                if (existingEntity != null)
                {
                    existingEntity.CustomerName = dto.CustomerName;
                    existingEntity.Nation = dto.Nation;
                    existingEntity.Email = dto.Email;
                    existingEntity.CreditLimit = dto.CreditLimit;

                    entitiesToUpdate.Add(existingEntity);
                }
                else
                {
                    entitiesToAdd.Add(new Customer
                    {
                        CustomerCode = dto.CustomerId,
                        CustomerName = dto.CustomerName,
                        Nation = dto.Nation,
                        Email = dto.Email,
                        CreditLimit = dto.CreditLimit,
                    });
                }

                dto.ImportError = null; 
            }

            if (entitiesToUpdate.Any())
            {
                context.Customers.UpdateRange(entitiesToUpdate);
            }

            if (entitiesToAdd.Any())
            {
                await context.Customers.AddRangeAsync(entitiesToAdd);
            }

            if (entitiesToUpdate.Any() || entitiesToAdd.Any())
            {
                await context.SaveChangesAsync();
            }

            return dtos;
        }
        private bool IsValidEmail(string email)
        {
            if (string.IsNullOrWhiteSpace(email))
            {
                return true;
            }
            try
            {
                var adds = new System.Net.Mail.MailAddress(email);
                return adds.Address == email;
            }
            catch
            {
                return false;
            }
        }

        public async Task UpdateAsync(int id ,CustomerDtos dtos)
        {
            var entity = await context.Customers.FindAsync(id);
            if(entity != null)
            {
                entity.CustomerName = dtos.CustomerName;
                entity.Nation = dtos.Nation;
                entity.Email = dtos.Email;
                entity.CreditLimit = dtos.CreditLimit;
                await context.SaveChangesAsync();
            }
        }
        public async Task DeleteAsync(int id)
        {
            var entity = await context.Customers.FindAsync(id);
            if (entity != null)
            {
                context.Customers.Remove(entity);
                await context.SaveChangesAsync();
            }
        }
    }
}

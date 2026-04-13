using MasterDataDemo.Application.Dtos;
using MasterDataDemo.Application.Service.Command.Interface;
using MasterDataDemo.Domain;
using MasterDataDemo.Infrastructure;
using Microsoft.EntityFrameworkCore;

namespace MasterDataDemo.Application.Service.Command
{
    public class PortCommand : IPortCommand
    {
        private readonly ApplicationDbContext _context;

        private readonly List<string> _validNations = new() { "Vietnam", "USA", "Japan", "China", "Singapore", "Thailand" };

        public PortCommand(ApplicationDbContext context) => _context = context;

        public async Task<List<PortDtos>> CreateRangeAsync(List<PortDtos> dtos)
        {
            if (dtos == null || !dtos.Any()) throw new Exception("Danh sách dữ liệu trống");

            var incomingCodes = dtos.Select(d => d.PortId).Where(id => !string.IsNullOrEmpty(id)).ToList();

            var existingPorts = await _context.Ports
                .Where(p => incomingCodes.Contains(p.PortCode))
                .ToListAsync();

            var entitiesToAdd = new List<Port>();
            var entitiesToUpdate = new List<Port>();

            foreach (var dto in dtos)
            {
                dto.ErrorFields = dto.ErrorFields ?? new List<string>();
                var errors = new List<string>();

                if (string.IsNullOrWhiteSpace(dto.PortId))
                {
                    errors.Add("Mã cảng không được để trống.");
                    dto.ErrorFields.Add(nameof(dto.PortId));
                }

                if (string.IsNullOrWhiteSpace(dto.PortName))
                {
                    errors.Add("Tên cảng không được để trống.");
                    dto.ErrorFields.Add(nameof(dto.PortName));
                }

                if (dtos.Count(x => x.PortId == dto.PortId) > 1)
                {
                    errors.Add($"Mã cảng '{dto.PortId}' bị lặp lại trong file.");
                    dto.ErrorFields.Add(nameof(dto.PortId));
                }

                if (!string.IsNullOrWhiteSpace(dto.Nation) && !_validNations.Contains(dto.Nation))
                {
                    errors.Add($"Quốc gia '{dto.Nation}' không hợp lệ.");
                    dto.ErrorFields.Add(nameof(dto.Nation));
                }

                if (errors.Any())
                {
                    dto.ImportError = string.Join(" | ", errors);
                    continue;
                }

                dto.ImportError = null; 

                var existingEntity = existingPorts.FirstOrDefault(p => p.PortCode == dto.PortId);

                if (existingEntity != null)
                {
                    existingEntity.PortName = dto.PortName;
                    existingEntity.Nation = dto.Nation;
                    existingEntity.IsActive = dto.IsActive;
                    existingEntity.OpenDay = dto.OpenDay;

                    entitiesToUpdate.Add(existingEntity);
                }
                else
                {
                    entitiesToAdd.Add(new Port
                    {
                        PortCode = dto.PortId,
                        PortName = dto.PortName,
                        Nation = dto.Nation,
                        IsActive = dto.IsActive,
                        OpenDay = dto.OpenDay
                    });
                }
            }

            if (entitiesToUpdate.Any())
            {
                _context.Ports.UpdateRange(entitiesToUpdate);
            }

            if (entitiesToAdd.Any())
            {
                await _context.Ports.AddRangeAsync(entitiesToAdd);
            }

            if (entitiesToUpdate.Any() || entitiesToAdd.Any())
            {
                await _context.SaveChangesAsync();
            }

            return dtos;
        }

        public async Task CreateAsync(PortDtos dtos)
        {
            var entity = new Port
            {
                PortCode = dtos.PortId,
                PortName = dtos.PortName,
                Nation = dtos.Nation,
                IsActive = dtos.IsActive,
                OpenDay = dtos.OpenDay,
            };
            _context.Ports.Add(entity);
            await _context.SaveChangesAsync();
        }

        public async Task UpdateAsync(int id, PortDtos dtos)
        {
            var entity = await _context.Ports.FindAsync(id);
            if (entity != null)
            {
                entity.PortName = dtos.PortName;
                entity.Nation = dtos.Nation;
                entity.IsActive = dtos.IsActive;
                entity.OpenDay = dtos.OpenDay;
                await _context.SaveChangesAsync();
            }
        }

        public async Task DeleteAsync(int id)
        {
            var entity = await _context.Ports.FindAsync(id);
            if (entity != null)
            {
                _context.Ports.Remove(entity);
                await _context.SaveChangesAsync();
            }
        }
    }
}
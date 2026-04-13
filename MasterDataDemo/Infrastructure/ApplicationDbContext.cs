using MasterDataDemo.Domain;
using Microsoft.EntityFrameworkCore;

namespace MasterDataDemo.Infrastructure
{
    public class ApplicationDbContext : DbContext
    {
        public ApplicationDbContext(DbContextOptions<ApplicationDbContext> options) : base(options){ }
        public DbSet<Customer> Customers { get; set; }
        public DbSet<Port> Ports { get; set; }

        protected override void OnModelCreating(ModelBuilder modelBuilder)
        {
            modelBuilder.Entity<Customer>().HasIndex(c => c.CustomerCode).IsUnique();
            modelBuilder.Entity<Port>().HasIndex(p=> p.PortCode).IsUnique();
            modelBuilder.Entity<Customer>()
            .Property(c => c.CreditLimit)
            .HasColumnType("decimal(18,2)");
        }

            
    }
}

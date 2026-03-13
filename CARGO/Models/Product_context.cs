using Microsoft.EntityFrameworkCore;

namespace CARGO.Models
{
    public class Product_context:DbContext
    {
        public Product_context()
        {

        }
        public Product_context(DbContextOptions<Product_context> options):base(options)
        {
            Database.EnsureCreated();   // создаем бд с новой схемой
        }
        public DbSet<Product> Products { get; set; }
        public DbSet<Consumption> Consumptions { get; set; }

        protected override void OnConfiguring(DbContextOptionsBuilder options)
        {
            options.UseSqlite("Filename = Product.db");
        }
    }
}

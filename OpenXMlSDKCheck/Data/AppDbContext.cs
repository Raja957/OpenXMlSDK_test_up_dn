using System.Data.Entity;
using OpenXMlSDKCheck.Models;

namespace OpenXMlSDKCheck.Data
{
    public class AppDbContext : DbContext
    {
        public AppDbContext() : base("name=DefaultConnection")
        {
        }

        public DbSet<Product> Products { get; set; }
    }
}
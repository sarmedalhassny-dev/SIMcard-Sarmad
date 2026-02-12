using Microsoft.EntityFrameworkCore;
using ZainSimTracker.Web.Models;

namespace ZainSimTracker.Web.Data;

public sealed class AppDbContext : DbContext
{
    public AppDbContext(DbContextOptions<AppDbContext> options) : base(options)
    {
    }

    public DbSet<SimCard> SimCards => Set<SimCard>();
    public DbSet<Renewal> Renewals => Set<Renewal>();

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
        modelBuilder.Entity<SimCard>(entity =>
        {
            entity.ToTable("SimCard");
            entity.HasKey(x => x.Msisdn);
            entity.Property(x => x.SubscriptionValue).HasConversion<double>();
        });

        modelBuilder.Entity<Renewal>(entity =>
        {
            entity.ToTable("Renewal");
            entity.HasKey(x => x.Id);
            entity.Property(x => x.SubscriptionValue).HasConversion<double>();
            entity.Property(x => x.RenewalDate).HasColumnType("TEXT");
        });
    }
}

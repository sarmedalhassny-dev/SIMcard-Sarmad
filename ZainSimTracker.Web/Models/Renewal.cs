using System.ComponentModel.DataAnnotations;

namespace ZainSimTracker.Web.Models;

public sealed class Renewal
{
    [Key]
    public Guid Id { get; set; } = Guid.NewGuid();

    [MaxLength(20)]
    public string Msisdn { get; set; } = "";

    [MaxLength(120)]
    public string ServiceType { get; set; } = "";

    public decimal SubscriptionValue { get; set; }

    public int SubscriptionDuration { get; set; }

    public DateTime RenewalDate { get; set; } = DateTime.Today;
}

using System.ComponentModel.DataAnnotations;

namespace ZainSimTracker.Web.Models;

public sealed class SimCard
{
    [Key]
    [MaxLength(20)]
    public string Msisdn { get; set; } = "";

    [MaxLength(120)]
    public string OwnerName { get; set; } = "";

    [MaxLength(120)]
    public string WorkLocation { get; set; } = "";

    [MaxLength(120)]
    public string ServiceType { get; set; } = "";

    public decimal SubscriptionValue { get; set; }

    public int SubscriptionDuration { get; set; }

    [MaxLength(20)]
    public string Status { get; set; } = "Active";

    [MaxLength(600)]
    public string Notes { get; set; } = "";

    [MaxLength(20)]
    public string DateAdded { get; set; } = "";
}

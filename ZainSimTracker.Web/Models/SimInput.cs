using System.ComponentModel.DataAnnotations;

namespace ZainSimTracker.Web.Models;

public sealed class SimInput
{
    [Required]
    public string Msisdn { get; set; } = "";

    public string? OwnerName { get; set; }

    public string? WorkLocation { get; set; }

    public string? ServiceType { get; set; }

    public decimal? SubscriptionValue { get; set; }

    public int? SubscriptionDuration { get; set; }

    public string? Status { get; set; }

    public string? Notes { get; set; }
}

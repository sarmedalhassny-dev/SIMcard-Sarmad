using System.ComponentModel.DataAnnotations;

namespace ZainSimTracker.Web.Models;

public sealed class RenewalInput
{
    [Required]
    public string Msisdn { get; set; } = "";

    public string? ServiceType { get; set; }

    public decimal? SubscriptionValue { get; set; }

    public int? SubscriptionDuration { get; set; }

    [DataType(DataType.Date)]
    public DateTime? RenewalDate { get; set; }
}

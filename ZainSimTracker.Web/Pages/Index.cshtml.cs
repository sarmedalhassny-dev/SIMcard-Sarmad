using System.Globalization;
using ClosedXML.Excel;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using Microsoft.EntityFrameworkCore;
using ZainSimTracker.Web.Data;
using ZainSimTracker.Web.Models;
using ZainSimTracker.Web.Services;

namespace ZainSimTracker.Web.Pages;

public sealed class IndexModel : PageModel
{
    private readonly AppDbContext _db;

    public IndexModel(AppDbContext db)
    {
        _db = db;
    }

    [BindProperty(SupportsGet = true)]
    public string? Q { get; set; }

    [BindProperty(SupportsGet = true)]
    public string? Status { get; set; }

    [TempData]
    public string? Flash { get; set; }

    [BindProperty]
    public SimInput Sim { get; set; } = new();

    [BindProperty]
    public RenewalInput Renewal { get; set; } = new();

    public List<SimCard> Sims { get; private set; } = new();
    public List<Renewal> Renewals { get; private set; } = new();
    public List<AlertRow> Alerts { get; private set; } = new();
    public DashboardStats Stats { get; private set; } = new();
    public string LastRefresh { get; private set; } = "";
    public string TodayDate { get; } = DateTime.Today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    public string ActiveTab => string.IsNullOrWhiteSpace(Tab) ? "inventory" : Tab;

    [BindProperty(SupportsGet = true)]
    public string? Tab { get; set; }

    public IReadOnlyList<string> StatusOptions { get; } =
    [
        "Active",
        "Stopped",
        "Disabled",
        "Renew"
    ];

    public string CurrentStatus =>
        string.IsNullOrWhiteSpace(Sim.Status) ? "Active" : Sim.Status;

    public async Task OnGetAsync()
    {
        await LoadAsync();
    }

    public async Task<IActionResult> OnPostSaveSimAsync()
    {
        var normalized = MsisdnHelper.Normalize(Sim.Msisdn);
        if (normalized == null)
        {
            Flash = "Invalid MSISDN. Use 07xxxxxxxxx, 7xxxxxxxxx, or 9647xxxxxxxxx.";
            await LoadAsync();
            return Page();
        }

        var entity = await _db.SimCards.FindAsync(normalized);
        if (entity == null)
        {
            entity = new SimCard
            {
                Msisdn = normalized,
                DateAdded = DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            };
            _db.SimCards.Add(entity);
        }

        entity.OwnerName = (Sim.OwnerName ?? "").Trim();
        entity.WorkLocation = (Sim.WorkLocation ?? "").Trim();
        entity.ServiceType = (Sim.ServiceType ?? "").Trim();
        entity.SubscriptionValue = Sim.SubscriptionValue ?? 0;
        entity.SubscriptionDuration = Sim.SubscriptionDuration ?? 0;
        entity.Status = string.IsNullOrWhiteSpace(Sim.Status) ? "Active" : Sim.Status.Trim();
        entity.Notes = (Sim.Notes ?? "").Trim();
        if (string.IsNullOrWhiteSpace(entity.DateAdded))
        {
            entity.DateAdded = DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        await _db.SaveChangesAsync();
        Flash = "SIM saved successfully.";
        return RedirectWithFilters();
    }

    public async Task<IActionResult> OnPostDeleteSimAsync(string msisdn)
    {
        var normalized = MsisdnHelper.Normalize(msisdn) ?? msisdn;
        if (string.IsNullOrWhiteSpace(normalized))
        {
            Flash = "Select a SIM before deleting.";
            return RedirectWithFilters();
        }

        var sim = await _db.SimCards.FindAsync(normalized);
        if (sim == null)
        {
            Flash = "SIM not found.";
            return RedirectWithFilters();
        }

        var renewals = _db.Renewals.Where(r => r.Msisdn == sim.Msisdn);
        _db.Renewals.RemoveRange(renewals);
        _db.SimCards.Remove(sim);
        await _db.SaveChangesAsync();

        Flash = "SIM deleted.";
        return RedirectWithFilters();
    }

    public async Task<IActionResult> OnPostAddRenewalAsync()
    {
        var normalized = MsisdnHelper.Normalize(Renewal.Msisdn);
        if (normalized == null)
        {
            Flash = "Invalid MSISDN.";
            await LoadAsync();
            return Page();
        }

        var sim = await _db.SimCards.FindAsync(normalized);
        if (sim == null)
        {
            Flash = "SIM not found in inventory.";
            await LoadAsync();
            return Page();
        }

        var entity = new Renewal
        {
            Id = Guid.NewGuid(),
            Msisdn = normalized,
            ServiceType = string.IsNullOrWhiteSpace(Renewal.ServiceType) ? sim.ServiceType : Renewal.ServiceType.Trim(),
            SubscriptionValue = Renewal.SubscriptionValue ?? sim.SubscriptionValue,
            SubscriptionDuration = Renewal.SubscriptionDuration ?? sim.SubscriptionDuration,
            RenewalDate = Renewal.RenewalDate ?? DateTime.Today
        };

        _db.Renewals.Add(entity);
        await _db.SaveChangesAsync();

        Flash = "Renewal added.";
        return RedirectWithFilters();
    }

    public async Task<IActionResult> OnPostImportInventoryAsync(IFormFile inventoryFile)
    {
        if (inventoryFile == null || inventoryFile.Length == 0)
        {
            Flash = "Please select an inventory Excel file.";
            return RedirectWithFilters();
        }

        if (!IsExcelFile(inventoryFile.FileName))
        {
            Flash = "Unsupported file type. Please use .xlsx";
            return RedirectWithFilters();
        }

        var aliases = new Dictionary<string, string[]>
        {
            ["Msisdn"] = ["msisdn", "mobilenumber", "phonenumber", "phone", "mobile", "number", "رقم", "الهاتف", "الجوال"],
            ["OwnerName"] = ["owner", "person", "employee", "name", "المستلم", "الاسم", "الشخص", "المالك"],
            ["WorkLocation"] = ["department", "location", "site", "worklocation", "القسم", "الموقع", "موقع"],
            ["ServiceType"] = ["service", "plan", "subscriptiontype", "type", "package", "نوع", "خدمة", "الاشتراك"],
            ["SubscriptionValue"] = ["value", "amount", "cost", "fee", "monthly", "قيمة", "المبلغ"],
            ["SubscriptionDuration"] = ["duration", "months", "period", "مدة"],
            ["Status"] = ["status", "state", "الحالة", "فعال", "متوقف", "معطل", "تجدد"],
            ["Notes"] = ["notes", "note", "ملاحظات"],
            ["DateAdded"] = ["dateadded", "date", "added", "تاريخ"]
        };

        var inserted = 0;
        var updated = 0;
        var skipped = 0;
        var processed = 0;

        try
        {
            using var stream = inventoryFile.OpenReadStream();
            using var workbook = new XLWorkbook(stream);
            var ws = workbook.Worksheets.FirstOrDefault();
            if (ws == null)
            {
                Flash = "The file has no worksheets.";
                return RedirectWithFilters();
            }

            var headerMap = ExcelHelper.BuildHeaderMap(ws, aliases);
            if (!headerMap.TryGetValue("Msisdn", out var msisdnCol))
            {
                Flash = "The file is missing the MSISDN column.";
                return RedirectWithFilters();
            }

            var existing = await _db.SimCards.ToDictionaryAsync(s => s.Msisdn);
            var headerRow = ws.FirstRowUsed();
            var rows = headerRow == null ? Enumerable.Empty<IXLRow>() : ws.RowsUsed().Skip(1);

            foreach (var row in rows)
            {
                processed++;
                var rawMsisdn = ExcelHelper.GetString(row, msisdnCol);
                if (string.IsNullOrWhiteSpace(rawMsisdn))
                {
                    skipped++;
                    continue;
                }

                var normalized = MsisdnHelper.Normalize(rawMsisdn);
                if (normalized == null)
                {
                    skipped++;
                    continue;
                }

                if (!existing.TryGetValue(normalized, out var sim))
                {
                    sim = new SimCard
                    {
                        Msisdn = normalized,
                        DateAdded = DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                    };
                    _db.SimCards.Add(sim);
                    existing[normalized] = sim;
                    inserted++;
                }
                else
                {
                    updated++;
                }

                SetIfPresent(v => sim.OwnerName = v, ExcelHelper.GetString(row, headerMap.GetValueOrDefault("OwnerName")));
                SetIfPresent(v => sim.WorkLocation = v, ExcelHelper.GetString(row, headerMap.GetValueOrDefault("WorkLocation")));
                SetIfPresent(v => sim.ServiceType = v, ExcelHelper.GetString(row, headerMap.GetValueOrDefault("ServiceType")));

                var value = ExcelHelper.GetDecimal(row, headerMap.GetValueOrDefault("SubscriptionValue"));
                if (value.HasValue)
                {
                    sim.SubscriptionValue = value.Value;
                }

                var duration = ExcelHelper.GetInt(row, headerMap.GetValueOrDefault("SubscriptionDuration"));
                if (duration.HasValue)
                {
                    sim.SubscriptionDuration = duration.Value;
                }

                var status = ExcelHelper.GetString(row, headerMap.GetValueOrDefault("Status"));
                if (!string.IsNullOrWhiteSpace(status))
                {
                    sim.Status = status.Trim();
                }

                var notes = ExcelHelper.GetString(row, headerMap.GetValueOrDefault("Notes"));
                if (!string.IsNullOrWhiteSpace(notes))
                {
                    sim.Notes = notes.Trim();
                }

                var dateAdded = ExcelHelper.GetDate(row, headerMap.GetValueOrDefault("DateAdded"));
                if (dateAdded.HasValue)
                {
                    sim.DateAdded = dateAdded.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                }
                else
                {
                    var dateText = ExcelHelper.GetString(row, headerMap.GetValueOrDefault("DateAdded"));
                    if (!string.IsNullOrWhiteSpace(dateText))
                    {
                        sim.DateAdded = dateText.Trim();
                    }
                }

                if (string.IsNullOrWhiteSpace(sim.DateAdded))
                {
                    sim.DateAdded = DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                }
            }

            await _db.SaveChangesAsync();
            Flash = $"Inventory imported. Processed: {processed}, new: {inserted}, updated: {updated}, skipped: {skipped}.";
            return RedirectWithFilters();
        }
        catch (Exception ex)
        {
            Flash = $"Inventory import failed: {ex.Message}";
            return RedirectWithFilters();
        }
    }

    public async Task<IActionResult> OnPostImportRenewalsAsync(IFormFile renewalsFile)
    {
        if (renewalsFile == null || renewalsFile.Length == 0)
        {
            Flash = "Please select a renewals Excel file.";
            return RedirectWithFilters();
        }

        if (!IsExcelFile(renewalsFile.FileName))
        {
            Flash = "Unsupported file type. Please use .xlsx";
            return RedirectWithFilters();
        }

        var aliases = new Dictionary<string, string[]>
        {
            ["Msisdn"] = ["msisdn", "mobilenumber", "phonenumber", "phone", "mobile", "number", "رقم", "الهاتف", "الجوال"],
            ["ServiceType"] = ["service", "plan", "subscriptiontype", "type", "package", "نوع", "خدمة", "الاشتراك"],
            ["SubscriptionValue"] = ["value", "amount", "cost", "fee", "monthly", "قيمة", "المبلغ"],
            ["SubscriptionDuration"] = ["duration", "months", "period", "مدة"],
            ["RenewalDate"] = ["renewaldate", "renewal", "invoice", "date", "تجديد", "تاريخ"]
        };

        var inserted = 0;
        var skipped = 0;
        var processed = 0;

        try
        {
            using var stream = renewalsFile.OpenReadStream();
            using var workbook = new XLWorkbook(stream);
            var ws = workbook.Worksheets.FirstOrDefault();
            if (ws == null)
            {
                Flash = "The file has no worksheets.";
                return RedirectWithFilters();
            }

            var headerMap = ExcelHelper.BuildHeaderMap(ws, aliases);
            if (!headerMap.TryGetValue("Msisdn", out var msisdnCol))
            {
                Flash = "The file is missing the MSISDN column.";
                return RedirectWithFilters();
            }

            var sims = await _db.SimCards.AsNoTracking().ToDictionaryAsync(s => s.Msisdn);
            var headerRow = ws.FirstRowUsed();
            var rows = headerRow == null ? Enumerable.Empty<IXLRow>() : ws.RowsUsed().Skip(1);

            foreach (var row in rows)
            {
                processed++;
                var rawMsisdn = ExcelHelper.GetString(row, msisdnCol);
                if (string.IsNullOrWhiteSpace(rawMsisdn))
                {
                    skipped++;
                    continue;
                }

                var normalized = MsisdnHelper.Normalize(rawMsisdn);
                if (normalized == null)
                {
                    skipped++;
                    continue;
                }

                sims.TryGetValue(normalized, out var sim);

                var service = ExcelHelper.GetString(row, headerMap.GetValueOrDefault("ServiceType"));
                var value = ExcelHelper.GetDecimal(row, headerMap.GetValueOrDefault("SubscriptionValue"));
                var duration = ExcelHelper.GetInt(row, headerMap.GetValueOrDefault("SubscriptionDuration"));
                var renewalDate = ExcelHelper.GetDate(row, headerMap.GetValueOrDefault("RenewalDate")) ?? DateTime.Today;

                var entity = new Renewal
                {
                    Id = Guid.NewGuid(),
                    Msisdn = normalized,
                    ServiceType = !string.IsNullOrWhiteSpace(service) ? service.Trim() : (sim?.ServiceType ?? ""),
                    SubscriptionValue = value ?? sim?.SubscriptionValue ?? 0,
                    SubscriptionDuration = duration ?? sim?.SubscriptionDuration ?? 0,
                    RenewalDate = renewalDate
                };

                _db.Renewals.Add(entity);
                inserted++;
            }

            await _db.SaveChangesAsync();
            Flash = $"Renewals imported. Processed: {processed}, added: {inserted}, skipped: {skipped}.";
            return RedirectWithFilters();
        }
        catch (Exception ex)
        {
            Flash = $"Renewals import failed: {ex.Message}";
            return RedirectWithFilters();
        }
    }

    public async Task<IActionResult> OnPostExportAsync()
    {
        var sims = await _db.SimCards.AsNoTracking()
            .OrderBy(s => s.Msisdn)
            .ToListAsync();

        var renewals = await _db.Renewals.AsNoTracking()
            .OrderByDescending(r => r.RenewalDate)
            .ToListAsync();

        if (!string.IsNullOrWhiteSpace(Status))
        {
            sims = FilterSimsByStatus(sims, Status);
        }

        if (!string.IsNullOrWhiteSpace(Q))
        {
            var query = Q.Trim();
            sims = FilterSims(sims, query);
            renewals = FilterRenewals(renewals, query);
        }

        using var workbook = new XLWorkbook();
        BuildInventorySheet(workbook, sims);
        BuildRenewalsSheet(workbook, renewals);

        using var stream = new MemoryStream();
        workbook.SaveAs(stream);
        stream.Position = 0;

        var filename = $"zain_sim_export_{DateTime.Now:yyyyMMdd_HHmm}.xlsx";
        return File(stream.ToArray(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename);
    }

    private async Task LoadAsync()
    {
        var sims = await _db.SimCards.AsNoTracking()
            .OrderBy(s => s.Msisdn)
            .ToListAsync();

        var renewals = await _db.Renewals.AsNoTracking()
            .OrderByDescending(r => r.RenewalDate)
            .ToListAsync();

        var alertsAll = BuildAlerts(renewals);
        Stats = BuildStats(sims, renewals, alertsAll);

        Sims = sims;
        Renewals = renewals;
        Alerts = alertsAll;

        if (!string.IsNullOrWhiteSpace(Status))
        {
            Sims = FilterSimsByStatus(Sims, Status);
        }

        if (!string.IsNullOrWhiteSpace(Q))
        {
            var query = Q.Trim();
            Sims = FilterSims(Sims, query);
            Renewals = FilterRenewals(renewals, query);
            Alerts = FilterAlerts(alertsAll, query);
        }

        LastRefresh = DateTime.Now.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture);
    }

    private static DashboardStats BuildStats(
        List<SimCard> sims,
        List<Renewal> renewals,
        List<AlertRow> alerts)
    {
        var total = sims.Count;
        var active = sims.Count(s => string.Equals(s.Status, "Active", StringComparison.OrdinalIgnoreCase));
        var inactive = sims.Count(s =>
            string.Equals(s.Status, "Stopped", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(s.Status, "Disabled", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(s.Status, "Inactive", StringComparison.OrdinalIgnoreCase));
        var monthly = sims.Sum(s => s.SubscriptionValue);
        var monthKey = DateTime.Today.ToString("yyyy-MM", CultureInfo.InvariantCulture);
        var renewalsThisMonth = renewals.Count(r => r.RenewalDate.ToString("yyyy-MM", CultureInfo.InvariantCulture) == monthKey);
        var alertsThisMonth = alerts.Count(a => a.Month == monthKey);

        return new DashboardStats
        {
            TotalSims = total,
            ActiveSims = active,
            InactiveSims = inactive,
            MonthlyTotal = monthly,
            RenewalsThisMonth = renewalsThisMonth,
            AlertsThisMonth = alertsThisMonth
        };
    }

    private static List<AlertRow> BuildAlerts(List<Renewal> renewals)
    {
        return renewals
            .GroupBy(r => new
            {
                r.Msisdn,
                Month = r.RenewalDate.ToString("yyyy-MM", CultureInfo.InvariantCulture)
            })
            .Where(g => g.Count() > 1)
            .Select(g => new AlertRow
            {
                Msisdn = g.Key.Msisdn,
                Month = g.Key.Month,
                RenewalCount = g.Count(),
                TotalValue = g.Sum(x => x.SubscriptionValue)
            })
            .OrderByDescending(a => a.RenewalCount)
            .ToList();
    }

    private static List<SimCard> FilterSims(List<SimCard> sims, string query)
    {
        var digits = MsisdnHelper.DigitsOnly(query);
        var altDigits = NormalizeDigitsForSearch(digits);

        return sims.Where(s =>
        {
            var msisdnMatch = MatchDigits(s.Msisdn, digits, altDigits);
            return msisdnMatch ||
                   MatchText(s.OwnerName, query) ||
                   MatchText(s.WorkLocation, query) ||
                   MatchText(s.ServiceType, query) ||
                   MatchText(s.Status, query) ||
                   MatchText(s.Notes, query);
        }).ToList();
    }

    private static List<Renewal> FilterRenewals(List<Renewal> renewals, string query)
    {
        var digits = MsisdnHelper.DigitsOnly(query);
        var altDigits = NormalizeDigitsForSearch(digits);

        return renewals.Where(r =>
        {
            var msisdnMatch = MatchDigits(r.Msisdn, digits, altDigits);
            var date = r.RenewalDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            return msisdnMatch ||
                   MatchText(r.ServiceType, query) ||
                   MatchText(date, query);
        }).ToList();
    }

    private static List<AlertRow> FilterAlerts(List<AlertRow> alerts, string query)
    {
        var digits = MsisdnHelper.DigitsOnly(query);
        var altDigits = NormalizeDigitsForSearch(digits);

        return alerts.Where(a =>
        {
            var msisdnMatch = MatchDigits(a.Msisdn, digits, altDigits);
            return msisdnMatch || MatchText(a.Month, query);
        }).ToList();
    }

    private static string NormalizeDigitsForSearch(string digits)
    {
        if (digits.StartsWith("9647", StringComparison.Ordinal) && digits.Length == 13)
        {
            return "0" + digits[3..];
        }

        if (digits.StartsWith("7", StringComparison.Ordinal) && digits.Length == 10)
        {
            return "0" + digits;
        }

        return digits;
    }

    private static bool MatchText(string? source, string query)
    {
        if (string.IsNullOrWhiteSpace(source))
        {
            return false;
        }

        return source.Contains(query, StringComparison.OrdinalIgnoreCase);
    }

    private static bool MatchDigits(string? source, string digits, string altDigits)
    {
        if (string.IsNullOrWhiteSpace(source))
        {
            return false;
        }

        if (!string.IsNullOrWhiteSpace(digits) && source.Contains(digits, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        if (!string.IsNullOrWhiteSpace(altDigits) && source.Contains(altDigits, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        return false;
    }

    private static List<SimCard> FilterSimsByStatus(List<SimCard> sims, string status)
    {
        if (string.IsNullOrWhiteSpace(status))
        {
            return sims;
        }

        if (string.Equals(status, "active", StringComparison.OrdinalIgnoreCase))
        {
            return sims.Where(s => string.Equals(s.Status, "Active", StringComparison.OrdinalIgnoreCase)).ToList();
        }

        if (string.Equals(status, "inactive", StringComparison.OrdinalIgnoreCase))
        {
            return sims.Where(s =>
                string.Equals(s.Status, "Stopped", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(s.Status, "Disabled", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(s.Status, "Inactive", StringComparison.OrdinalIgnoreCase)).ToList();
        }

        return sims;
    }

    private IActionResult RedirectWithFilters()
    {
        if (string.IsNullOrWhiteSpace(Q) && string.IsNullOrWhiteSpace(Status))
        {
            return RedirectToPage("/Index");
        }

        return RedirectToPage("/Index", new { q = Q, status = Status });
    }

    private static bool IsExcelFile(string fileName)
    {
        var ext = Path.GetExtension(fileName);
        return string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase)
               || string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase);
    }

    private static void SetIfPresent(Action<string> setter, string? value)
    {
        if (!string.IsNullOrWhiteSpace(value))
        {
            setter(value.Trim());
        }
    }

    private static void BuildInventorySheet(XLWorkbook workbook, List<SimCard> sims)
    {
        var ws = workbook.Worksheets.Add("Inventory");
        ws.Cell(1, 1).Value = "MSISDN";
        ws.Cell(1, 2).Value = "OwnerName";
        ws.Cell(1, 3).Value = "WorkLocation";
        ws.Cell(1, 4).Value = "ServiceType";
        ws.Cell(1, 5).Value = "SubscriptionValue";
        ws.Cell(1, 6).Value = "SubscriptionDuration";
        ws.Cell(1, 7).Value = "Status";
        ws.Cell(1, 8).Value = "Notes";
        ws.Cell(1, 9).Value = "DateAdded";

        var row = 2;
        foreach (var sim in sims)
        {
            ws.Cell(row, 1).Value = sim.Msisdn;
            ws.Cell(row, 2).Value = sim.OwnerName;
            ws.Cell(row, 3).Value = sim.WorkLocation;
            ws.Cell(row, 4).Value = sim.ServiceType;
            ws.Cell(row, 5).Value = sim.SubscriptionValue;
            ws.Cell(row, 6).Value = sim.SubscriptionDuration;
            ws.Cell(row, 7).Value = sim.Status;
            ws.Cell(row, 8).Value = sim.Notes;
            ws.Cell(row, 9).Value = sim.DateAdded;
            row++;
        }

        ws.Columns().AdjustToContents();
        ws.Row(1).Style.Font.Bold = true;
    }

    private static void BuildRenewalsSheet(XLWorkbook workbook, List<Renewal> renewals)
    {
        var ws = workbook.Worksheets.Add("Renewals");
        ws.Cell(1, 1).Value = "MSISDN";
        ws.Cell(1, 2).Value = "ServiceType";
        ws.Cell(1, 3).Value = "SubscriptionValue";
        ws.Cell(1, 4).Value = "SubscriptionDuration";
        ws.Cell(1, 5).Value = "RenewalDate";

        var row = 2;
        foreach (var renewal in renewals)
        {
            ws.Cell(row, 1).Value = renewal.Msisdn;
            ws.Cell(row, 2).Value = renewal.ServiceType;
            ws.Cell(row, 3).Value = renewal.SubscriptionValue;
            ws.Cell(row, 4).Value = renewal.SubscriptionDuration;
            ws.Cell(row, 5).Value = renewal.RenewalDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            row++;
        }

        ws.Columns().AdjustToContents();
        ws.Row(1).Style.Font.Bold = true;
    }
}

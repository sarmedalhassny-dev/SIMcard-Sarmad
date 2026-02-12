// Zain SIM Tracker - Simple Inventory + Renewal Alerts
// WinForms (.NET 8)

using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using ClosedXML.Excel;
using Microsoft.Data.Sqlite;

namespace ZainAuditApp;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        ApplicationConfiguration.Initialize();
        Application.Run(new MainForm());
    }
}

public sealed class MainForm : Form
{
    private readonly AppSettings _settings;
    private readonly Db _db;

    // Theme
    private readonly System.Drawing.Color _bg = System.Drawing.Color.FromArgb(12, 16, 22);
    private readonly System.Drawing.Color _panel = System.Drawing.Color.FromArgb(20, 26, 34);
    private readonly System.Drawing.Color _card = System.Drawing.Color.FromArgb(24, 32, 42);
    private readonly System.Drawing.Color _input = System.Drawing.Color.FromArgb(28, 37, 49);
    private readonly System.Drawing.Color _border = System.Drawing.Color.FromArgb(45, 57, 72);
    private readonly System.Drawing.Color _text = System.Drawing.Color.FromArgb(230, 236, 244);
    private readonly System.Drawing.Color _muted = System.Drawing.Color.FromArgb(160, 175, 192);
    private readonly System.Drawing.Color _accent = System.Drawing.Color.FromArgb(74, 163, 255);
    private readonly System.Drawing.Color _accentSoft = System.Drawing.Color.FromArgb(40, 110, 175);
    private readonly System.Drawing.Color _danger = System.Drawing.Color.FromArgb(231, 88, 78);
    private readonly System.Drawing.Color _gridAlt = System.Drawing.Color.FromArgb(26, 34, 45);

    // Search
    private readonly TextBox _txtSearch = new() { PlaceholderText = "MSISDN, owner, location, service, status..." };
    private readonly Button _btnSearch = new() { Text = "Search" };
    private readonly Button _btnClear = new() { Text = "Clear" };

    // Add / Update form controls
    private readonly TextBox _txtMsisdn = new();
    private readonly TextBox _txtOwner = new();
    private readonly TextBox _txtLocation = new();
    private readonly TextBox _txtService = new();
    private readonly NumericUpDown _numValue = new() { Minimum = 0, Maximum = 1_000_000_000, DecimalPlaces = 0, Increment = 1000 };
    private readonly NumericUpDown _numDuration = new() { Minimum = 0, Maximum = 120, DecimalPlaces = 0, Increment = 1 };
    private readonly ComboBox _cmbStatus = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly TextBox _txtNotes = new();

    private readonly Button _btnAddUpdate = new() { Text = "Add / Update" };
    private readonly Button _btnDeleteSelected = new() { Text = "Delete Selected" };
    private readonly Button _btnImportInventory = new() { Text = "Import Inventory Excel" };
    private readonly Button _btnImportRenewals = new() { Text = "Import Renewals Excel" };
    private readonly Button _btnExportExcel = new() { Text = "Export Excel" };

    // Grids
    private readonly DataGridView _gridInventory = CreateGrid();
    private readonly DataGridView _gridRenewals = CreateGrid();
    private readonly DataGridView _gridAlerts = CreateGrid();

    private DataTable? _inventoryTable;
    private BindingSource? _inventorySource;
    private DataTable? _renewalsTable;
    private BindingSource? _renewalsSource;
    private DataTable? _alertsTable;
    private BindingSource? _alertsSource;

    // Dashboard values
    private readonly Label _lblTotalSims = new();
    private readonly Label _lblActive = new();
    private readonly Label _lblInactive = new();
    private readonly Label _lblMonthly = new();
    private readonly Label _lblRenewals = new();
    private readonly Label _lblAlerts = new();

    private readonly Label _lblStatus = new();

    private bool _splitterInitialized;

    public MainForm()
    {
        Text = "Zain SIM Tracker";
        Width = 1350;
        Height = 850;
        MinimumSize = new System.Drawing.Size(1100, 700);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new System.Drawing.Font("Segoe UI", 9.5f, System.Drawing.FontStyle.Regular);
        ForeColor = _text;

        _settings = AppSettings.Load();
        _db = new Db(_settings.DatabasePath);
        _db.Init();

        BuildUi();
        ApplyTheme();
        WireEvents();

        ReloadAll();
    }

    private void BuildUi()
    {
        BackColor = _bg;

        var split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            BackColor = _border,
            SplitterWidth = 1,
            BorderStyle = BorderStyle.None
        };
        Controls.Add(split);

        SplitContainerTryInit(split);
        SizeChanged += (_, _) => SplitContainerTryInit(split);

        BuildLeftPanel(split.Panel1);
        BuildRightPanel(split.Panel2);
    }

    private void SplitContainerTryInit(SplitContainer split)
    {
        if (_splitterInitialized)
        {
            return;
        }

        const int panel1Min = 280;
        const int panel2Min = 600;
        const int desired = 320;

        if (split.Width < panel1Min + panel2Min)
        {
            return;
        }

        var max = split.Width - panel2Min;
        var min = panel1Min;
        var safe = Math.Clamp(desired, min, max);

        split.SplitterDistance = safe;
        split.Panel1MinSize = panel1Min;
        split.Panel2MinSize = panel2Min;
        split.SplitterDistance = safe;
        _splitterInitialized = true;
    }

    private void BuildLeftPanel(Control parent)
    {
        var left = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.TopDown,
            WrapContents = false,
            AutoScroll = true,
            Padding = new Padding(16, 16, 14, 16),
            BackColor = _bg
        };
        parent.Controls.Add(left);

        left.Controls.Add(CreateSidebarHeader());
        left.Controls.Add(BuildSearchPanel());
        left.Controls.Add(BuildAddPanel());
        left.Controls.Add(BuildActionsPanel());

        SyncSectionWidths(left);
        left.SizeChanged += (_, _) => SyncSectionWidths(left);
    }

    private Control CreateSidebarHeader()
    {
        var panel = new Panel
        {
            BackColor = _panel,
            Margin = new Padding(0, 0, 0, 14),
            Padding = new Padding(12, 10, 12, 10),
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink
        };

        var title = new Label
        {
            Text = "Zain SIM Tracker",
            ForeColor = _text,
            Font = new System.Drawing.Font("Segoe UI", 16f, System.Drawing.FontStyle.Bold),
            AutoSize = true,
            Dock = DockStyle.Top
        };

        var subtitle = new Label
        {
            Text = "Inventory, renewals, and alerts",
            ForeColor = _muted,
            Font = new System.Drawing.Font("Segoe UI", 8.5f, System.Drawing.FontStyle.Regular),
            AutoSize = true,
            Dock = DockStyle.Top,
            Padding = new Padding(0, 4, 0, 0)
        };

        panel.Controls.Add(subtitle);
        panel.Controls.Add(title);

        return panel;
    }

    private void SyncSectionWidths(FlowLayoutPanel left)
    {
        var scrollWidth = left.VerticalScroll.Visible ? SystemInformation.VerticalScrollBarWidth : 0;
        var target = left.ClientSize.Width - left.Padding.Horizontal - scrollWidth;
        if (target < 220) return;

        foreach (Control control in left.Controls)
        {
            if (control is Panel panel)
            {
                panel.MinimumSize = new System.Drawing.Size(target, 0);
                panel.MaximumSize = new System.Drawing.Size(target, 0);
                panel.Width = target;
            }
        }
    }

    private Control BuildSearchPanel()
    {
        var panel = CreateSectionPanel();

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 2,
            Padding = new Padding(0, 6, 0, 0)
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));

        _txtSearch.Dock = DockStyle.Fill;
        _txtSearch.Margin = new Padding(0, 0, 0, 8);
        _btnSearch.Dock = DockStyle.Fill;
        _btnClear.Dock = DockStyle.Fill;
        _btnSearch.Margin = new Padding(0, 0, 6, 0);
        _btnClear.Margin = new Padding(6, 0, 0, 0);

        layout.Controls.Add(_txtSearch, 0, 0);
        layout.SetColumnSpan(_txtSearch, 2);
        layout.Controls.Add(_btnSearch, 0, 1);
        layout.Controls.Add(_btnClear, 1, 1);

        var hint = CreateSectionHint("Search by MSISDN, owner, location...");
        layout.Controls.Add(hint, 0, 2);
        layout.SetColumnSpan(hint, 2);

        panel.Controls.Add(layout);
        panel.Controls.Add(CreateSectionHeader("Quick Search"));

        return panel;
    }

    private Control BuildAddPanel()
    {
        var panel = CreateSectionPanel();

        _cmbStatus.Items.AddRange(new[] { "Active", "Stopped", "Disabled", "Renew" });
        _cmbStatus.SelectedIndex = 0;

        var grid = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 2,
            Padding = new Padding(0, 6, 0, 0)
        };
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60));

        AddRow(grid, "MSISDN", _txtMsisdn);
        AddRow(grid, "Owner Name", _txtOwner);
        AddRow(grid, "Work Location", _txtLocation);
        AddRow(grid, "Service Type", _txtService);
        AddRow(grid, "Monthly Value (IQD)", _numValue);
        AddRow(grid, "Duration (months)", _numDuration);
        AddRow(grid, "Status", _cmbStatus);
        AddRow(grid, "Notes", _txtNotes);

        var buttons = new Panel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding(0, 10, 0, 0)
        };

        _btnAddUpdate.Dock = DockStyle.Top;
        _btnDeleteSelected.Dock = DockStyle.Top;
        _btnAddUpdate.Margin = new Padding(0, 0, 0, 8);
        _btnDeleteSelected.Margin = new Padding(0, 0, 0, 0);

        buttons.Controls.Add(_btnDeleteSelected);
        buttons.Controls.Add(_btnAddUpdate);

        panel.Controls.Add(buttons);
        panel.Controls.Add(grid);
        panel.Controls.Add(CreateSectionHeader("Add / Update SIM"));

        return panel;
    }

    private Control BuildActionsPanel()
    {
        var panel = CreateSectionPanel();

        var buttons = new Panel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding(0, 6, 0, 0)
        };

        _btnImportInventory.Dock = DockStyle.Top;
        _btnImportRenewals.Dock = DockStyle.Top;
        _btnExportExcel.Dock = DockStyle.Top;

        _btnImportInventory.Margin = new Padding(0, 0, 0, 8);
        _btnImportRenewals.Margin = new Padding(0, 0, 0, 8);
        _btnExportExcel.Margin = new Padding(0, 0, 0, 0);

        buttons.Controls.Add(_btnExportExcel);
        buttons.Controls.Add(_btnImportRenewals);
        buttons.Controls.Add(_btnImportInventory);

        panel.Controls.Add(buttons);
        panel.Controls.Add(CreateSectionHint("Excel import/export"));
        panel.Controls.Add(CreateSectionHeader("Actions"));

        return panel;
    }

    private void BuildRightPanel(Control parent)
    {
        var right = new Panel { Dock = DockStyle.Fill, BackColor = _bg };
        parent.Controls.Add(right);

        var tabs = new TabControl { Dock = DockStyle.Fill, BackColor = _bg };
        StyleTabs(tabs);
        tabs.TabPages.Add(MakeTab("Inventory", _gridInventory));
        tabs.TabPages.Add(MakeTab("Renewals", _gridRenewals));
        tabs.TabPages.Add(MakeTab("Alerts", _gridAlerts));

        var header = new Panel { Dock = DockStyle.Top, Height = 64, Padding = new Padding(16, 12, 16, 10), BackColor = _panel };
        var title = new Label
        {
            Text = "Dashboard",
            ForeColor = _text,
            Font = new System.Drawing.Font("Segoe UI", 14, System.Drawing.FontStyle.Bold),
            Dock = DockStyle.Left,
            AutoSize = true
        };
        _lblStatus.Text = "Ready";
        _lblStatus.ForeColor = _muted;
        _lblStatus.Dock = DockStyle.Right;
        _lblStatus.AutoSize = true;
        _lblStatus.Font = new System.Drawing.Font("Segoe UI", 8.5f, System.Drawing.FontStyle.Regular);
        header.Controls.Add(_lblStatus);
        header.Controls.Add(title);
        header.Controls.Add(new Panel { Dock = DockStyle.Bottom, Height = 2, BackColor = _accent });

        var cards = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 180,
            Padding = new Padding(14, 10, 14, 6),
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = true,
            BackColor = _bg
        };
        cards.Controls.Add(CreateCard("Total SIMs", _lblTotalSims));
        cards.Controls.Add(CreateCard("Active SIMs", _lblActive));
        cards.Controls.Add(CreateCard("Inactive/Stopped", _lblInactive));
        cards.Controls.Add(CreateCard("Monthly Total (IQD)", _lblMonthly));
        cards.Controls.Add(CreateCard("Renewals This Month", _lblRenewals));
        cards.Controls.Add(CreateCard("Alerts This Month", _lblAlerts));

        right.Controls.Add(tabs);
        right.Controls.Add(cards);
        right.Controls.Add(header);
    }

    private void WireEvents()
    {
        _btnSearch.Click += (_, __) => ApplySearch();
        _btnClear.Click += (_, __) => { _txtSearch.Text = ""; ApplySearch(); };
        _txtSearch.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                ApplySearch();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        };

        _btnAddUpdate.Click += (_, __) => AddOrUpdateSim();
        _btnDeleteSelected.Click += (_, __) => DeleteSelected();
        _btnImportInventory.Click += (_, __) => ImportInventoryExcel();
        _btnImportRenewals.Click += (_, __) => ImportRenewalsExcel();
        _btnExportExcel.Click += (_, __) => ExportExcel();

        _gridInventory.CellEndEdit += (_, e) => SaveEditedRow(e.RowIndex);
    }

    private void ReloadAll()
    {
        try
        {
            var sims = _db.GetAllSims();
            var renewals = _db.GetAllRenewals();

            _inventoryTable = BuildInventoryTable(sims);
            _inventorySource = new BindingSource { DataSource = _inventoryTable };
            BindGrid(_gridInventory, _inventorySource);
            HideInventoryKeyColumn();
            ApplyInventoryHeaders();

            _renewalsTable = BuildRenewalTable(renewals);
            _renewalsSource = new BindingSource { DataSource = _renewalsTable };
            BindGrid(_gridRenewals, _renewalsSource);
            ApplyRenewalHeaders();

            _alertsTable = BuildAlertTable(BuildAlerts(renewals));
            _alertsSource = new BindingSource { DataSource = _alertsTable };
            BindGrid(_gridAlerts, _alertsSource);
            ApplyAlertHeaders();

            ApplySearch();
            RefreshDashboard(sims, renewals);
            _lblStatus.Text = $"Last refresh: {DateTime.Now:yyyy-MM-dd HH:mm}";
        }
        catch (Exception ex)
        {
            MsgErr("Reload failed", ex.Message);
        }
    }

    private void RefreshDashboard(List<SimCard> sims, List<RenewalRow> renewals)
    {
        var total = sims.Count;
        var active = sims.Count(s => string.Equals(s.Status, "Active", StringComparison.OrdinalIgnoreCase));
        var inactive = total - active;
        var monthly = sims.Sum(s => s.SubscriptionValue);

        var monthKey = DateTime.Today.ToString("yyyy-MM", CultureInfo.InvariantCulture);
        var renewalsThisMonth = renewals.Count(r => r.RenewalDate.ToString("yyyy-MM", CultureInfo.InvariantCulture) == monthKey);
        var alertsThisMonth = BuildAlerts(renewals).Count(a => a.Month == monthKey);

        _lblTotalSims.Text = total.ToString("N0", CultureInfo.InvariantCulture);
        _lblActive.Text = active.ToString("N0", CultureInfo.InvariantCulture);
        _lblInactive.Text = inactive.ToString("N0", CultureInfo.InvariantCulture);
        _lblMonthly.Text = monthly.ToString("N0", CultureInfo.InvariantCulture);
        _lblRenewals.Text = renewalsThisMonth.ToString("N0", CultureInfo.InvariantCulture);
        _lblAlerts.Text = alertsThisMonth.ToString("N0", CultureInfo.InvariantCulture);
    }

    private void ApplySearch()
    {
        var q = (_txtSearch.Text ?? "").Trim();
        if (string.IsNullOrWhiteSpace(q))
        {
            ApplyFilter(_inventorySource, "");
            ApplyFilter(_renewalsSource, "");
            ApplyFilter(_alertsSource, "");
            UpdateSequenceNumbers(_gridInventory);
            UpdateSequenceNumbers(_gridRenewals);
            UpdateSequenceNumbers(_gridAlerts);
            return;
        }

        var escaped = EscapeLike(q);
        var digits = Regex.Replace(q, @"\D", "");

        ApplyFilter(_inventorySource, BuildFilter(
            _inventoryTable,
            escaped,
            digits,
            "Msisdn", "MsisdnKey", "OwnerName", "WorkLocation", "ServiceType", "Status", "Notes"));

        ApplyFilter(_renewalsSource, BuildFilter(
            _renewalsTable,
            escaped,
            digits,
            "Msisdn", "ServiceType", "RenewalDate"));

        ApplyFilter(_alertsSource, BuildFilter(
            _alertsTable,
            escaped,
            digits,
            "Msisdn", "Month"));

        UpdateSequenceNumbers(_gridInventory);
        UpdateSequenceNumbers(_gridRenewals);
        UpdateSequenceNumbers(_gridAlerts);
    }

    private void AddOrUpdateSim()
    {
        try
        {
            var msisdn = ZainMsisdn.Normalize(_txtMsisdn.Text);
            if (msisdn == null)
            {
                MsgInfo("Invalid MSISDN", "Enter a valid Iraqi mobile number (7xxxxxxxxx, 07xxxxxxxxx, or 9647xxxxxxxxx).");
                return;
            }

            var sim = new SimCard
            {
                Msisdn = msisdn,
                OwnerName = _txtOwner.Text.Trim(),
                WorkLocation = _txtLocation.Text.Trim(),
                ServiceType = _txtService.Text.Trim(),
                SubscriptionValue = _numValue.Value,
                SubscriptionDuration = (int)_numDuration.Value,
                Status = NormalizeStatus(_cmbStatus.Text),
                Notes = _txtNotes.Text.Trim(),
                DateAdded = DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            };

            _db.UpsertSim(sim);
            ReloadAll();
            ClearAddForm();
        }
        catch (Exception ex)
        {
            MsgErr("Save failed", ex.Message);
        }
    }

    private void SaveEditedRow(int rowIndex)
    {
        if (_inventoryTable == null) return;
        if (rowIndex < 0 || rowIndex >= _gridInventory.Rows.Count) return;

        try
        {
            if (_gridInventory.Rows[rowIndex].DataBoundItem is not DataRowView view) return;

            var oldKey = view.Row["MsisdnKey"]?.ToString() ?? "";
            var msisdnRaw = view.Row["Msisdn"]?.ToString() ?? "";
            var normalized = ZainMsisdn.Normalize(msisdnRaw);

            if (normalized == null)
            {
                MsgInfo("Invalid MSISDN", "MSISDN format is not valid. Changes were reverted.");
                view.Row["Msisdn"] = oldKey;
                return;
            }

            if (!string.Equals(oldKey, normalized, StringComparison.Ordinal))
            {
                _db.UpdateSimKey(oldKey, normalized);
                view.Row["Msisdn"] = normalized;
                view.Row["MsisdnKey"] = normalized;
            }

            var sim = SimFromRow(view.Row);
            _db.UpsertSim(sim);
            ReloadAll();
        }
        catch (Exception ex)
        {
            MsgErr("Update failed", ex.Message);
        }
    }

    private void DeleteSelected()
    {
        if (_gridInventory.SelectedRows.Count == 0)
        {
            MsgInfo("Delete", "Select at least one row to delete.");
            return;
        }

        var confirm = MessageBox.Show(
            "Delete selected SIM records? This will also remove their renewals.",
            "Confirm Delete",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning);

        if (confirm != DialogResult.Yes) return;

        try
        {
            foreach (DataGridViewRow row in _gridInventory.SelectedRows)
            {
                var msisdn = row.Cells["Msisdn"].Value?.ToString() ?? "";
                if (string.IsNullOrWhiteSpace(msisdn)) continue;
                _db.DeleteSim(msisdn);
            }
            ReloadAll();
        }
        catch (Exception ex)
        {
            MsgErr("Delete failed", ex.Message);
        }
    }

    private void ImportInventoryExcel()
    {
        using var dlg = new OpenFileDialog
        {
            Filter = "Excel Files (*.xlsx)|*.xlsx",
            Title = "Select Inventory Excel"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        try
        {
            var count = 0;
            using var wb = new XLWorkbook(dlg.FileName);
            var ws = wb.Worksheets.First();

            var headerMap = BuildHeaderMap(ws);
            var firstRow = ws.FirstRowUsed()?.RowNumber() ?? 1;
            var hasHeader = headerMap.Count > 0;
            var startRow = hasHeader ? firstRow + 1 : firstRow;

            foreach (var row in ws.RowsUsed().Where(r => r.RowNumber() >= startRow))
            {
                var msisdnRaw = GetCellString(row, headerMap, "Msisdn", 1);
                var msisdn = ZainMsisdn.Normalize(msisdnRaw);
                if (msisdn == null) continue;

                var owner = GetCellString(row, headerMap, "OwnerName", 5);
                var location = GetCellString(row, headerMap, "WorkLocation", 6);
                var service = GetCellString(row, headerMap, "ServiceType", 2);
                var value = ParseDecimal(GetCellString(row, headerMap, "SubscriptionValue", 3));
                var duration = ParseInt(GetCellString(row, headerMap, "SubscriptionDuration", 4));
                var status = NormalizeStatus(GetCellString(row, headerMap, "Status", 7));
                var notes = GetCellString(row, headerMap, "Notes", 8);
                var dateAdded = ParseDate(GetCellString(row, headerMap, "DateAdded", 9));

                var sim = new SimCard
                {
                    Msisdn = msisdn,
                    OwnerName = owner,
                    WorkLocation = location,
                    ServiceType = service,
                    SubscriptionValue = value,
                    SubscriptionDuration = duration,
                    Status = status,
                    Notes = notes,
                    DateAdded = dateAdded ?? DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                };

                _db.UpsertSim(sim);
                count++;
            }

            ReloadAll();
            MsgInfo("Import done", $"Imported {count} SIM records.");
        }
        catch (Exception ex)
        {
            MsgErr("Import failed", ex.Message);
        }
    }

    private void ImportRenewalsExcel()
    {
        using var dlg = new OpenFileDialog
        {
            Filter = "Excel Files (*.xlsx)|*.xlsx",
            Title = "Select Renewals Excel"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        try
        {
            var count = 0;
            using var wb = new XLWorkbook(dlg.FileName);
            var ws = wb.Worksheets.First();

            var headerMap = BuildHeaderMap(ws);
            var firstRow = ws.FirstRowUsed()?.RowNumber() ?? 1;
            var hasHeader = headerMap.Count > 0;
            var startRow = hasHeader ? firstRow + 1 : firstRow;

            foreach (var row in ws.RowsUsed().Where(r => r.RowNumber() >= startRow))
            {
                var msisdnRaw = GetCellString(row, headerMap, "Msisdn", 1);
                var msisdn = ZainMsisdn.Normalize(msisdnRaw);
                if (msisdn == null) continue;

                var service = GetCellString(row, headerMap, "ServiceType", 2);
                var value = ParseDecimal(GetCellString(row, headerMap, "SubscriptionValue", 3));
                var duration = ParseInt(GetCellString(row, headerMap, "SubscriptionDuration", 4));
                var date = ParseDate(GetCellString(row, headerMap, "RenewalDate", 5))
                           ?? DateTime.Today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

                _db.InsertRenewal(new RenewalRow
                {
                    Msisdn = msisdn,
                    ServiceType = service,
                    SubscriptionValue = value,
                    SubscriptionDuration = duration,
                    RenewalDate = DateTime.ParseExact(date, "yyyy-MM-dd", CultureInfo.InvariantCulture)
                });
                count++;
            }

            ReloadAll();
            MsgInfo("Import done", $"Imported {count} renewals.");
        }
        catch (Exception ex)
        {
            MsgErr("Import failed", ex.Message);
        }
    }

    private void ExportExcel()
    {
        using var dlg = new SaveFileDialog
        {
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"Zain_SIM_Export_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        try
        {
            var sims = _db.GetAllSims();
            var renewals = _db.GetAllRenewals();
            var alerts = BuildAlerts(renewals);

            using var wb = new XLWorkbook();
            AddSheet(wb, "Inventory", BuildInventoryTable(sims));
            AddSheet(wb, "Renewals", BuildRenewalTable(renewals));
            AddSheet(wb, "Alerts", BuildAlertTable(alerts));

            wb.SaveAs(dlg.FileName);
            MsgInfo("Export done", $"Saved: {dlg.FileName}");
        }
        catch (Exception ex)
        {
            MsgErr("Export failed", ex.Message);
        }
    }

    // ---------- Helpers ----------

    private void ClearAddForm()
    {
        _txtMsisdn.Text = "";
        _txtOwner.Text = "";
        _txtLocation.Text = "";
        _txtService.Text = "";
        _numValue.Value = 0;
        _numDuration.Value = 0;
        _cmbStatus.SelectedIndex = 0;
        _txtNotes.Text = "";
    }

    private void ApplyTheme()
    {
        BackColor = _bg;

        StyleTextBox(_txtSearch);
        StyleTextBox(_txtMsisdn);
        StyleTextBox(_txtOwner);
        StyleTextBox(_txtLocation);
        StyleTextBox(_txtService);
        StyleTextBox(_txtNotes, multiline: true);

        StyleNumeric(_numValue);
        StyleNumeric(_numDuration);
        StyleComboBox(_cmbStatus);

        StylePrimaryButton(_btnSearch);
        StyleSecondaryButton(_btnClear);

        StylePrimaryButton(_btnAddUpdate);
        StyleDangerButton(_btnDeleteSelected);

        StylePrimaryButton(_btnImportInventory);
        StyleSecondaryButton(_btnImportRenewals);
        StyleSecondaryButton(_btnExportExcel);
    }

    private void StyleTextBox(TextBox tb, bool multiline = false)
    {
        tb.BackColor = _input;
        tb.ForeColor = _text;
        tb.BorderStyle = BorderStyle.FixedSingle;
        tb.Font = new System.Drawing.Font("Segoe UI", 9.5f, System.Drawing.FontStyle.Regular);
        tb.MinimumSize = new System.Drawing.Size(0, 28);
        if (multiline)
        {
            tb.Multiline = true;
            tb.Height = 64;
            tb.ScrollBars = ScrollBars.Vertical;
        }
    }

    private void StyleNumeric(NumericUpDown num)
    {
        num.BackColor = _input;
        num.ForeColor = _text;
        num.BorderStyle = BorderStyle.FixedSingle;
        num.Font = new System.Drawing.Font("Segoe UI", 9.5f, System.Drawing.FontStyle.Regular);
        num.MinimumSize = new System.Drawing.Size(0, 28);
        num.ThousandsSeparator = true;
    }

    private void StyleComboBox(ComboBox cb)
    {
        cb.BackColor = _input;
        cb.ForeColor = _text;
        cb.FlatStyle = FlatStyle.Flat;
        cb.Font = new System.Drawing.Font("Segoe UI", 9.5f, System.Drawing.FontStyle.Regular);
        cb.IntegralHeight = false;
        cb.MinimumSize = new System.Drawing.Size(0, 28);
    }

    private void StylePrimaryButton(Button btn)
    {
        btn.BackColor = _accent;
        btn.ForeColor = System.Drawing.Color.White;
        btn.FlatStyle = FlatStyle.Flat;
        btn.FlatAppearance.BorderSize = 0;
        btn.FlatAppearance.MouseOverBackColor = _accentSoft;
        btn.FlatAppearance.MouseDownBackColor = _accentSoft;
        btn.Font = new System.Drawing.Font("Segoe UI", 9.5f, System.Drawing.FontStyle.Bold);
        btn.Height = 34;
        btn.Cursor = Cursors.Hand;
        btn.UseVisualStyleBackColor = false;
    }

    private void StyleSecondaryButton(Button btn)
    {
        btn.BackColor = _panel;
        btn.ForeColor = _text;
        btn.FlatStyle = FlatStyle.Flat;
        btn.FlatAppearance.BorderSize = 1;
        btn.FlatAppearance.BorderColor = _border;
        btn.FlatAppearance.MouseOverBackColor = _card;
        btn.FlatAppearance.MouseDownBackColor = _card;
        btn.Font = new System.Drawing.Font("Segoe UI", 9.25f, System.Drawing.FontStyle.Bold);
        btn.Height = 34;
        btn.Cursor = Cursors.Hand;
        btn.UseVisualStyleBackColor = false;
    }

    private void StyleDangerButton(Button btn)
    {
        btn.BackColor = _danger;
        btn.ForeColor = System.Drawing.Color.White;
        btn.FlatStyle = FlatStyle.Flat;
        btn.FlatAppearance.BorderSize = 0;
        btn.FlatAppearance.MouseOverBackColor = System.Drawing.Color.FromArgb(210, 70, 60);
        btn.FlatAppearance.MouseDownBackColor = System.Drawing.Color.FromArgb(200, 60, 55);
        btn.Font = new System.Drawing.Font("Segoe UI", 9.25f, System.Drawing.FontStyle.Bold);
        btn.Height = 34;
        btn.Cursor = Cursors.Hand;
        btn.UseVisualStyleBackColor = false;
    }

    private static DataGridView CreateGrid()
    {
        var g = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = true,
            RowHeadersVisible = false,
            AutoGenerateColumns = true,
            BorderStyle = BorderStyle.None,
            CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            RowTemplate = { Height = 28 }
        };

        g.EnableHeadersVisualStyles = false;
        return g;
    }

    private void BindGrid(DataGridView grid, BindingSource source)
    {
        grid.DataSource = source;
        grid.ColumnHeadersVisible = true;
        grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
        grid.BackgroundColor = _bg;
        grid.GridColor = _border;
        grid.DefaultCellStyle.BackColor = _panel;
        grid.DefaultCellStyle.ForeColor = _text;
        grid.DefaultCellStyle.SelectionBackColor = _accent;
        grid.DefaultCellStyle.SelectionForeColor = System.Drawing.Color.White;
        grid.DefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 9f, System.Drawing.FontStyle.Regular);
        grid.DefaultCellStyle.Padding = new Padding(0, 3, 0, 3);
        grid.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
        grid.AlternatingRowsDefaultCellStyle.BackColor = _gridAlt;
        grid.ColumnHeadersDefaultCellStyle.BackColor = _panel;
        grid.ColumnHeadersDefaultCellStyle.ForeColor = _text;
        grid.ColumnHeadersDefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 9.5f, System.Drawing.FontStyle.Bold);
        grid.ColumnHeadersDefaultCellStyle.Padding = new Padding(0, 6, 0, 6);
        grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
        grid.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
        grid.DefaultCellStyle.WrapMode = DataGridViewTriState.False;
        grid.AutoResizeColumns();
    }

    private void HideInventoryKeyColumn()
    {
        if (_gridInventory.Columns["MsisdnKey"] != null)
            _gridInventory.Columns["MsisdnKey"].Visible = false;
    }

    private TabPage MakeTab(string title, Control content)
    {
        var tab = new TabPage(title);
        content.Dock = DockStyle.Fill;
        tab.BackColor = _bg;
        tab.Controls.Add(content);
        return tab;
    }

    private Panel CreateSectionPanel()
    {
        return new Panel
        {
            BackColor = _card,
            Margin = new Padding(0, 0, 0, 14),
            Padding = new Padding(12),
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink
        };
    }

    private Label CreateSectionHeader(string text)
    {
        return new Label
        {
            Text = text,
            ForeColor = _text,
            AutoSize = true,
            Dock = DockStyle.Top,
            Font = new System.Drawing.Font("Segoe UI", 10f, System.Drawing.FontStyle.Bold),
            Padding = new Padding(0, 0, 0, 6),
            TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        };
    }

    private Label CreateSectionHint(string text)
    {
        return new Label
        {
            Text = text,
            ForeColor = _muted,
            AutoSize = true,
            Dock = DockStyle.Top,
            Font = new System.Drawing.Font("Segoe UI", 8.5f, System.Drawing.FontStyle.Regular),
            Margin = new Padding(0, 8, 0, 0),
            TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        };
    }

    private Panel CreateCard(string title, Label valueLabel)
    {
        var panel = new Panel
        {
            Width = 220,
            Height = 78,
            BackColor = _card,
            Margin = new Padding(8),
            Padding = new Padding(0)
        };

        var accent = new Panel
        {
            Dock = DockStyle.Left,
            Width = 4,
            BackColor = _accent
        };

        var content = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(12, 8, 10, 8)
        };

        var lblTitle = new Label
        {
            Text = title,
            ForeColor = _muted,
            Dock = DockStyle.Top,
            AutoSize = true,
            Font = new System.Drawing.Font("Segoe UI", 8.5f, System.Drawing.FontStyle.Regular)
        };
        valueLabel.Text = "0";
        valueLabel.ForeColor = _text;
        valueLabel.Font = new System.Drawing.Font("Segoe UI", 15, System.Drawing.FontStyle.Bold);
        valueLabel.Dock = DockStyle.Fill;
        valueLabel.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;

        content.Controls.Add(valueLabel);
        content.Controls.Add(lblTitle);

        panel.Controls.Add(content);
        panel.Controls.Add(accent);
        return panel;
    }

    private void StyleTabs(TabControl tabs)
    {
        tabs.Appearance = TabAppearance.Normal;
        tabs.SizeMode = TabSizeMode.Fixed;
        tabs.ItemSize = new System.Drawing.Size(140, 32);
        tabs.DrawMode = TabDrawMode.OwnerDrawFixed;
        tabs.Padding = new System.Drawing.Point(16, 4);
        tabs.Font = new System.Drawing.Font("Segoe UI", 9.5f, System.Drawing.FontStyle.Bold);
        tabs.DrawItem += (_, e) => DrawTab(tabs, e);
    }

    private void DrawTab(TabControl tabs, DrawItemEventArgs e)
    {
        var isSelected = e.Index == tabs.SelectedIndex;
        var rect = e.Bounds;

        using var back = new System.Drawing.SolidBrush(isSelected ? _card : _panel);
        e.Graphics.FillRectangle(back, rect);

        var fore = isSelected ? _text : _muted;
        TextRenderer.DrawText(
            e.Graphics,
            tabs.TabPages[e.Index].Text,
            tabs.Font,
            rect,
            fore,
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);

        if (isSelected)
        {
            using var accent = new System.Drawing.SolidBrush(_accent);
            e.Graphics.FillRectangle(accent, rect.Left, rect.Bottom - 3, rect.Width, 3);
        }
    }

    private void AddRow(TableLayoutPanel t, string label, Control control)
    {
        var lbl = new Label
        {
            Text = label,
            AutoSize = true,
            Dock = DockStyle.Fill,
            ForeColor = _muted,
            TextAlign = System.Drawing.ContentAlignment.MiddleLeft,
            Font = new System.Drawing.Font("Segoe UI", 9f, System.Drawing.FontStyle.Regular),
            Padding = new Padding(0, 3, 0, 0)
        };
        control.Dock = DockStyle.Fill;
        control.Margin = new Padding(0, 2, 0, 8);

        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.Controls.Add(lbl, 0, t.RowCount);
        t.Controls.Add(control, 1, t.RowCount);
        t.RowCount++;
    }

    private static string NormalizeStatus(string? status)
    {
        if (string.IsNullOrWhiteSpace(status)) return "Active";
        status = status.Trim().ToLowerInvariant();

        if (status.Contains("stop") || status.Contains("stopped") || status.Contains("inactive"))
            return "Stopped";
        if (status.Contains("disable") || status.Contains("blocked"))
            return "Disabled";
        if (status.Contains("renew") || status.Contains("new"))
            return "Renew";

        return "Active";
    }

    private static decimal ParseDecimal(string s)
    {
        if (string.IsNullOrWhiteSpace(s)) return 0m;
        s = s.Replace(",", "");
        return decimal.TryParse(s, NumberStyles.Number | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var v)
            ? v
            : 0m;
    }

    private static int ParseInt(string s)
    {
        if (string.IsNullOrWhiteSpace(s)) return 0;
        s = s.Replace(",", "");
        return int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out var v)
            ? v
            : 0;
    }

    private static string? ParseDate(string s)
    {
        if (string.IsNullOrWhiteSpace(s)) return null;
        s = s.Trim();

        var formats = new[]
        {
            "yyyy-MM-dd", "dd/MM/yyyy", "MM/dd/yyyy", "dd-MM-yyyy", "yyyy/MM/dd"
        };

        if (DateTime.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
            return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

        if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
            return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

        return null;
    }

    private static string GetCellString(IXLRow row, Dictionary<string, int> headerMap, string key, int fallbackIndex)
    {
        if (headerMap.TryGetValue(key, out var col))
            return row.Cell(col).GetValue<string>().Trim();

        return row.Cell(fallbackIndex).GetValue<string>().Trim();
    }

    private static void AddSheet(XLWorkbook wb, string name, DataTable dt)
    {
        var ws = wb.Worksheets.Add(name);
        ws.Cell(1, 1).InsertTable(dt, name, true);
        ws.Columns().AdjustToContents();
    }

    private void ApplyInventoryHeaders()
    {
        SetHeader(_gridInventory, "Seq", "#");
        SetHeader(_gridInventory, "Msisdn", "الرقم / MSISDN");
        SetHeader(_gridInventory, "OwnerName", "المالك");
        SetHeader(_gridInventory, "WorkLocation", "الموقع");
        SetHeader(_gridInventory, "ServiceType", "نوع الخدمة");
        SetHeader(_gridInventory, "SubscriptionValue", "القيمة الشهرية");
        SetHeader(_gridInventory, "SubscriptionDuration", "المدة (شهر)");
        SetHeader(_gridInventory, "Status", "الحالة");
        SetHeader(_gridInventory, "Notes", "ملاحظات");
        SetHeader(_gridInventory, "DateAdded", "تاريخ الإضافة");
        _gridInventory.ColumnHeadersVisible = true;
        ConfigureSequenceColumn(_gridInventory);
        FinalizeGridLayout(_gridInventory);
    }

    private void ApplyRenewalHeaders()
    {
        SetHeader(_gridRenewals, "Seq", "#");
        SetHeader(_gridRenewals, "Msisdn", "الرقم / MSISDN");
        SetHeader(_gridRenewals, "ServiceType", "نوع الخدمة");
        SetHeader(_gridRenewals, "SubscriptionValue", "القيمة");
        SetHeader(_gridRenewals, "SubscriptionDuration", "المدة (شهر)");
        SetHeader(_gridRenewals, "RenewalDate", "تاريخ التجديد");
        _gridRenewals.ColumnHeadersVisible = true;
        ConfigureSequenceColumn(_gridRenewals);
        FinalizeGridLayout(_gridRenewals);
    }

    private void ApplyAlertHeaders()
    {
        SetHeader(_gridAlerts, "Seq", "#");
        SetHeader(_gridAlerts, "Msisdn", "الرقم / MSISDN");
        SetHeader(_gridAlerts, "Month", "الشهر");
        SetHeader(_gridAlerts, "RenewalCount", "عدد التجديد");
        SetHeader(_gridAlerts, "TotalValue", "إجمالي القيمة");
        _gridAlerts.ColumnHeadersVisible = true;
        ConfigureSequenceColumn(_gridAlerts);
        FinalizeGridLayout(_gridAlerts);
    }

    private static void FinalizeGridLayout(DataGridView grid)
    {
        grid.RightToLeft = RightToLeft.No;
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
        grid.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.DisplayedCells);
        grid.AutoResizeColumnHeadersHeight();
        ApplyFillWeights(grid);
    }

    private static void ConfigureSequenceColumn(DataGridView grid)
    {
        if (grid.Columns["Seq"] == null) return;
        var col = grid.Columns["Seq"];
        col.ReadOnly = true;
        col.MinimumWidth = 45;
        col.Width = 50;
        col.AutoSizeMode = DataGridViewAutoSizeColumnMode.DisplayedCells;
        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
        col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;
    }

    private static void ApplyFillWeights(DataGridView grid)
    {
        var hasFill = false;
        foreach (DataGridViewColumn col in grid.Columns)
        {
            if (!col.Visible) continue;
            if (string.Equals(col.Name, "Seq", StringComparison.OrdinalIgnoreCase))
            {
                col.AutoSizeMode = DataGridViewAutoSizeColumnMode.DisplayedCells;
                continue;
            }

            hasFill = true;
            col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            col.FillWeight = Math.Max(col.Width, 80);
            col.MinimumWidth = Math.Max(col.MinimumWidth, 80);
        }

        if (!hasFill)
        {
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells;
        }
    }

    private static void SetHeader(DataGridView grid, string columnName, string headerText)
    {
        if (grid.Columns[columnName] != null)
        {
            grid.Columns[columnName].HeaderText = headerText;
        }
    }

    private static void ApplyFilter(BindingSource? source, string filter)
    {
        if (source == null) return;
        source.Filter = filter;
    }

    private static void UpdateSequenceNumbers(DataGridView grid)
    {
        if (grid.Columns["Seq"] == null) return;
        var i = 1;
        foreach (DataGridViewRow row in grid.Rows)
        {
            if (row.IsNewRow) continue;
            row.Cells["Seq"].Value = i++;
        }
    }

    private static string BuildFilter(DataTable? table, string escaped, string digits, params string[] columns)
    {
        if (table == null) return "";

        var parts = new List<string>();
        foreach (var col in columns)
        {
            if (!table.Columns.Contains(col)) continue;
            if (col.Equals("MsisdnKey", StringComparison.OrdinalIgnoreCase))
            {
                if (!string.IsNullOrWhiteSpace(digits))
                {
                    parts.Add($"{col} LIKE '%{digits}%'");
                }
                continue;
            }
            parts.Add($"{col} LIKE '%{escaped}%'");
        }

        return parts.Count == 0 ? "" : string.Join(" OR ", parts);
    }

    private static string EscapeLike(string value)
    {
        return value
            .Replace("'", "''")
            .Replace("[", "[[]")
            .Replace("]", "[]]");
    }

    private static Dictionary<string, int> BuildHeaderMap(IXLWorksheet ws)
    {
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var headerRow = ws.FirstRowUsed();
        if (headerRow == null) return map;

        foreach (var cell in headerRow.CellsUsed())
        {
            var raw = cell.GetValue<string>();
            if (string.IsNullOrWhiteSpace(raw)) continue;

            var h = NormalizeHeader(raw);

            if (HeaderIs(h, "msisdn", "mobilenumber", "phonenumber", "phone", "mobile", "number", "رقم", "الهاتف", "الجوال"))
                map["Msisdn"] = cell.Address.ColumnNumber;
            else if (HeaderIs(h, "owner", "person", "employee", "name", "المستلم", "الاسم", "الشخص"))
                map["OwnerName"] = cell.Address.ColumnNumber;
            else if (HeaderIs(h, "department", "location", "site", "worklocation", "القسم", "الموقع", "موقع"))
                map["WorkLocation"] = cell.Address.ColumnNumber;
            else if (HeaderIs(h, "service", "plan", "subscriptiontype", "type", "package", "نوع", "خدمة", "الاشتراك"))
                map["ServiceType"] = cell.Address.ColumnNumber;
            else if (HeaderIs(h, "value", "amount", "cost", "fee", "monthly", "قيمة", "المبلغ"))
                map["SubscriptionValue"] = cell.Address.ColumnNumber;
            else if (HeaderIs(h, "duration", "months", "period", "مدة"))
                map["SubscriptionDuration"] = cell.Address.ColumnNumber;
            else if (HeaderIs(h, "status", "state", "الحالة", "فعال", "متوقف", "معطل", "تجدد"))
                map["Status"] = cell.Address.ColumnNumber;
            else if (HeaderIs(h, "notes", "note", "ملاحظات"))
                map["Notes"] = cell.Address.ColumnNumber;
            else if (HeaderIs(h, "dateadded", "date", "added", "تاريخ"))
                map["DateAdded"] = cell.Address.ColumnNumber;
            else if (HeaderIs(h, "renewaldate", "invoice", "period"))
                map["RenewalDate"] = cell.Address.ColumnNumber;
        }
        return map;
    }

    private static string NormalizeHeader(string s)
    {
        s = s.Trim().ToLowerInvariant();
        s = Regex.Replace(s, @"\s+", "");
        s = s.Replace("_", "").Replace("-", "");
        return s;
    }

    private static bool HeaderIs(string header, params string[] keys)
    {
        foreach (var k in keys)
        {
            if (header.Contains(NormalizeHeader(k))) return true;
        }
        return false;
    }

    private static DataTable BuildInventoryTable(List<SimCard> sims)
    {
        var dt = new DataTable();
        dt.Columns.Add("Seq", typeof(int));
        dt.Columns.Add("Msisdn");
        dt.Columns.Add("OwnerName");
        dt.Columns.Add("WorkLocation");
        dt.Columns.Add("ServiceType");
        dt.Columns.Add("SubscriptionValue", typeof(decimal));
        dt.Columns.Add("SubscriptionDuration", typeof(int));
        dt.Columns.Add("Status");
        dt.Columns.Add("Notes");
        dt.Columns.Add("DateAdded");
        dt.Columns.Add("MsisdnKey");

        var seq = 1;
        foreach (var s in sims)
        {
            dt.Rows.Add(
                seq++,
                s.Msisdn,
                s.OwnerName,
                s.WorkLocation,
                s.ServiceType,
                s.SubscriptionValue,
                s.SubscriptionDuration,
                s.Status,
                s.Notes,
                s.DateAdded,
                s.Msisdn
            );
        }
        return dt;
    }

    private static DataTable BuildRenewalTable(List<RenewalRow> rows)
    {
        var dt = new DataTable();
        dt.Columns.Add("Seq", typeof(int));
        dt.Columns.Add("Msisdn");
        dt.Columns.Add("ServiceType");
        dt.Columns.Add("SubscriptionValue", typeof(decimal));
        dt.Columns.Add("SubscriptionDuration", typeof(int));
        dt.Columns.Add("RenewalDate");

        var seq = 1;
        foreach (var r in rows)
        {
            dt.Rows.Add(
                seq++,
                r.Msisdn,
                r.ServiceType,
                r.SubscriptionValue,
                r.SubscriptionDuration,
                r.RenewalDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            );
        }
        return dt;
    }

    private static DataTable BuildAlertTable(List<AlertRow> rows)
    {
        var dt = new DataTable();
        dt.Columns.Add("Seq", typeof(int));
        dt.Columns.Add("Msisdn");
        dt.Columns.Add("Month");
        dt.Columns.Add("RenewalCount", typeof(int));
        dt.Columns.Add("TotalValue", typeof(decimal));

        var seq = 1;
        foreach (var r in rows)
        {
            dt.Rows.Add(seq++, r.Msisdn, r.Month, r.RenewalCount, r.TotalValue);
        }
        return dt;
    }

    private static List<AlertRow> BuildAlerts(List<RenewalRow> renewals)
    {
        return renewals
            .GroupBy(r => new { r.Msisdn, Month = r.RenewalDate.ToString("yyyy-MM", CultureInfo.InvariantCulture) })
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

    private static SimCard SimFromRow(DataRow row)
    {
        return new SimCard
        {
            Msisdn = row["Msisdn"]?.ToString() ?? "",
            OwnerName = row["OwnerName"]?.ToString() ?? "",
            WorkLocation = row["WorkLocation"]?.ToString() ?? "",
            ServiceType = row["ServiceType"]?.ToString() ?? "",
            SubscriptionValue = ParseDecimal(row["SubscriptionValue"]?.ToString() ?? "0"),
            SubscriptionDuration = ParseInt(row["SubscriptionDuration"]?.ToString() ?? "0"),
            Status = NormalizeStatus(row["Status"]?.ToString()),
            Notes = row["Notes"]?.ToString() ?? "",
            DateAdded = row["DateAdded"]?.ToString() ?? ""
        };
    }

    private static void MsgInfo(string title, string msg) =>
        MessageBox.Show(msg, title, MessageBoxButtons.OK, MessageBoxIcon.Information);

    private static void MsgErr(string title, string msg) =>
        MessageBox.Show(msg, title, MessageBoxButtons.OK, MessageBoxIcon.Error);
}

// ---------------------- Settings ----------------------

public sealed class AppSettings
{
    public string DatabasePath { get; set; } =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ZainSimTracker", "zain_sim.db");

    private static string SettingsPath =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ZainSimTracker", "settings.json");

    public static AppSettings Load()
    {
        try
        {
            if (!File.Exists(SettingsPath)) return new AppSettings();
            var json = File.ReadAllText(SettingsPath);
            return System.Text.Json.JsonSerializer.Deserialize<AppSettings>(json) ?? new AppSettings();
        }
        catch
        {
            return new AppSettings();
        }
    }

    public void Save()
    {
        var dir = Path.GetDirectoryName(SettingsPath)!;
        Directory.CreateDirectory(dir);
        File.WriteAllText(SettingsPath, System.Text.Json.JsonSerializer.Serialize(this, new System.Text.Json.JsonSerializerOptions { WriteIndented = true }));
    }
}

// ---------------------- MSISDN ----------------------

public static class ZainMsisdn
{
    private static readonly Regex MsisdnRegex =
        new Regex(@"(?<!\d)(?:964)?0?7\d{9}(?!\d)", RegexOptions.Compiled);

    public static string? Normalize(string s)
    {
        if (string.IsNullOrWhiteSpace(s)) return null;

        // Keep digits only
        s = Regex.Replace(s, @"\D", "");

        if (s.StartsWith("9647") && s.Length == 13)
            return "0" + s.Substring(3);

        if (s.StartsWith("7") && s.Length == 10)
            return "0" + s;

        if (s.StartsWith("07") && s.Length == 11)
            return s;

        return null;
    }

    public static bool TryFindMsisdn(string line, out string? normalized)
    {
        normalized = null;
        if (string.IsNullOrWhiteSpace(line)) return false;
        var m = MsisdnRegex.Match(line);
        if (!m.Success) return false;

        normalized = Normalize(m.Value);
        return normalized != null;
    }
}

// ---------------------- Models ----------------------

public sealed class SimCard
{
    public string Msisdn { get; set; } = "";
    public string OwnerName { get; set; } = "";
    public string WorkLocation { get; set; } = "";
    public string ServiceType { get; set; } = "";
    public decimal SubscriptionValue { get; set; }
    public int SubscriptionDuration { get; set; }
    public string Status { get; set; } = "Active";
    public string Notes { get; set; } = "";
    public string DateAdded { get; set; } = "";
}

public sealed class RenewalRow
{
    public string Msisdn { get; set; } = "";
    public string ServiceType { get; set; } = "";
    public decimal SubscriptionValue { get; set; }
    public int SubscriptionDuration { get; set; }
    public DateTime RenewalDate { get; set; }
}

public sealed class AlertRow
{
    public string Msisdn { get; set; } = "";
    public string Month { get; set; } = "";
    public int RenewalCount { get; set; }
    public decimal TotalValue { get; set; }
}

// ---------------------- Database ----------------------

public sealed class Db
{
    private readonly string _dbPath;

    public Db(string dbPath)
    {
        _dbPath = dbPath;
        var dir = Path.GetDirectoryName(_dbPath)!;
        Directory.CreateDirectory(dir);
    }

    private SqliteConnection Open() => new($"Data Source={_dbPath}");

    public void Init()
    {
        using var con = Open();
        con.Open();
        using var cmd = con.CreateCommand();
        cmd.CommandText = @"
CREATE TABLE IF NOT EXISTS SimCard (
    Msisdn TEXT PRIMARY KEY,
    OwnerName TEXT,
    WorkLocation TEXT,
    ServiceType TEXT,
    SubscriptionValue REAL,
    SubscriptionDuration INTEGER,
    Status TEXT,
    Notes TEXT,
    DateAdded TEXT
);

CREATE TABLE IF NOT EXISTS Renewal (
    Id TEXT PRIMARY KEY,
    Msisdn TEXT,
    ServiceType TEXT,
    SubscriptionValue REAL,
    SubscriptionDuration INTEGER,
    RenewalDate TEXT
);
";
        cmd.ExecuteNonQuery();
    }

    public void UpsertSim(SimCard sim)
    {
        using var con = Open();
        con.Open();
        using var cmd = con.CreateCommand();
        cmd.CommandText = @"
INSERT INTO SimCard
(Msisdn, OwnerName, WorkLocation, ServiceType, SubscriptionValue, SubscriptionDuration, Status, Notes, DateAdded)
VALUES
($m, $o, $w, $s, $v, $d, $st, $n, $da)
ON CONFLICT(Msisdn) DO UPDATE SET
OwnerName=excluded.OwnerName,
WorkLocation=excluded.WorkLocation,
ServiceType=excluded.ServiceType,
SubscriptionValue=excluded.SubscriptionValue,
SubscriptionDuration=excluded.SubscriptionDuration,
Status=excluded.Status,
Notes=excluded.Notes,
DateAdded=excluded.DateAdded;
";
        cmd.Parameters.AddWithValue("$m", sim.Msisdn);
        cmd.Parameters.AddWithValue("$o", sim.OwnerName ?? "");
        cmd.Parameters.AddWithValue("$w", sim.WorkLocation ?? "");
        cmd.Parameters.AddWithValue("$s", sim.ServiceType ?? "");
        cmd.Parameters.AddWithValue("$v", (double)sim.SubscriptionValue);
        cmd.Parameters.AddWithValue("$d", sim.SubscriptionDuration);
        cmd.Parameters.AddWithValue("$st", sim.Status ?? "Active");
        cmd.Parameters.AddWithValue("$n", sim.Notes ?? "");
        cmd.Parameters.AddWithValue("$da", sim.DateAdded ?? "");
        cmd.ExecuteNonQuery();
    }

    public void UpdateSimKey(string oldMsisdn, string newMsisdn)
    {
        if (string.IsNullOrWhiteSpace(oldMsisdn) || string.IsNullOrWhiteSpace(newMsisdn)) return;
        if (string.Equals(oldMsisdn, newMsisdn, StringComparison.Ordinal)) return;

        using var con = Open();
        con.Open();
        using var tx = con.BeginTransaction();

        using (var cmd = con.CreateCommand())
        {
            cmd.CommandText = @"UPDATE SimCard SET Msisdn = $new WHERE Msisdn = $old;";
            cmd.Parameters.AddWithValue("$new", newMsisdn);
            cmd.Parameters.AddWithValue("$old", oldMsisdn);
            cmd.ExecuteNonQuery();
        }

        using (var cmd = con.CreateCommand())
        {
            cmd.CommandText = @"UPDATE Renewal SET Msisdn = $new WHERE Msisdn = $old;";
            cmd.Parameters.AddWithValue("$new", newMsisdn);
            cmd.Parameters.AddWithValue("$old", oldMsisdn);
            cmd.ExecuteNonQuery();
        }

        tx.Commit();
    }

    public void DeleteSim(string msisdn)
    {
        if (string.IsNullOrWhiteSpace(msisdn)) return;
        using var con = Open();
        con.Open();
        using var tx = con.BeginTransaction();

        using (var cmd = con.CreateCommand())
        {
            cmd.CommandText = @"DELETE FROM Renewal WHERE Msisdn = $m;";
            cmd.Parameters.AddWithValue("$m", msisdn);
            cmd.ExecuteNonQuery();
        }

        using (var cmd = con.CreateCommand())
        {
            cmd.CommandText = @"DELETE FROM SimCard WHERE Msisdn = $m;";
            cmd.Parameters.AddWithValue("$m", msisdn);
            cmd.ExecuteNonQuery();
        }

        tx.Commit();
    }

    public void InsertRenewal(RenewalRow row)
    {
        using var con = Open();
        con.Open();
        using var cmd = con.CreateCommand();
        cmd.CommandText = @"
INSERT INTO Renewal
(Id, Msisdn, ServiceType, SubscriptionValue, SubscriptionDuration, RenewalDate)
VALUES
($id, $m, $s, $v, $d, $rd);
";
        cmd.Parameters.AddWithValue("$id", Guid.NewGuid().ToString());
        cmd.Parameters.AddWithValue("$m", row.Msisdn);
        cmd.Parameters.AddWithValue("$s", row.ServiceType ?? "");
        cmd.Parameters.AddWithValue("$v", (double)row.SubscriptionValue);
        cmd.Parameters.AddWithValue("$d", row.SubscriptionDuration);
        cmd.Parameters.AddWithValue("$rd", row.RenewalDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
        cmd.ExecuteNonQuery();
    }

    public List<SimCard> GetAllSims()
    {
        using var con = Open();
        con.Open();
        using var cmd = con.CreateCommand();
        cmd.CommandText = @"SELECT Msisdn, OwnerName, WorkLocation, ServiceType, SubscriptionValue, SubscriptionDuration, Status, Notes, DateAdded FROM SimCard ORDER BY Msisdn;";

        var list = new List<SimCard>();
        using var r = cmd.ExecuteReader();
        while (r.Read())
        {
            list.Add(new SimCard
            {
                Msisdn = r.GetString(0),
                OwnerName = r.IsDBNull(1) ? "" : r.GetString(1),
                WorkLocation = r.IsDBNull(2) ? "" : r.GetString(2),
                ServiceType = r.IsDBNull(3) ? "" : r.GetString(3),
                SubscriptionValue = r.IsDBNull(4) ? 0m : (decimal)r.GetDouble(4),
                SubscriptionDuration = r.IsDBNull(5) ? 0 : r.GetInt32(5),
                Status = r.IsDBNull(6) ? "Active" : r.GetString(6),
                Notes = r.IsDBNull(7) ? "" : r.GetString(7),
                DateAdded = r.IsDBNull(8) ? "" : r.GetString(8)
            });
        }
        return list;
    }

    public List<RenewalRow> GetAllRenewals()
    {
        using var con = Open();
        con.Open();
        using var cmd = con.CreateCommand();
        cmd.CommandText = @"SELECT Msisdn, ServiceType, SubscriptionValue, SubscriptionDuration, RenewalDate FROM Renewal ORDER BY RenewalDate DESC;";

        var list = new List<RenewalRow>();
        using var r = cmd.ExecuteReader();
        while (r.Read())
        {
            var dateStr = r.IsDBNull(4) ? DateTime.Today.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : r.GetString(4);
            DateTime.TryParse(dateStr, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt);

            list.Add(new RenewalRow
            {
                Msisdn = r.GetString(0),
                ServiceType = r.IsDBNull(1) ? "" : r.GetString(1),
                SubscriptionValue = r.IsDBNull(2) ? 0m : (decimal)r.GetDouble(2),
                SubscriptionDuration = r.IsDBNull(3) ? 0 : r.GetInt32(3),
                RenewalDate = dt == default ? DateTime.Today : dt
            });
        }
        return list;
    }
}

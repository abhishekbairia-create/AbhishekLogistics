using System.ComponentModel;
using System.Diagnostics;
using System.Drawing.Printing;
using System.Text.Json;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Reflection;
using ZXing;
using ZXing.Common;
using SixLabors.ImageSharp.PixelFormats;
using SixLabors.ImageSharp.Processing;

namespace AbhishekLogistics;

public class Booking
{
    public string BillNo { get; set; } = "";
    public string Date { get; set; } = "";
    public string Company { get; set; } = "DTDC";
    public string Awb { get; set; } = "";
    public string Sender { get; set; } = "";
    public string SenderMobile { get; set; } = "";
    public string SenderAddress { get; set; } = "";
    public string Receiver { get; set; } = "";
    public string ReceiverMobile { get; set; } = "";
    public string ReceiverAddress { get; set; } = "";
    public string Destination { get; set; } = "";
    public string Weight { get; set; } = "";
    public string Service { get; set; } = "Surface";
    public decimal Amount { get; set; }
    public decimal? AmountReceived { get; set; }
    public decimal DueAmount => Math.Max(0, Amount - (AmountReceived ?? Amount));
    public decimal CourierCost { get; set; }
    public string Remarks { get; set; } = "";
    public decimal BookingProfit => Amount - CourierCost;
}

public class ShopExpense
{
    public string Date { get; set; } = "";
    public string Category { get; set; } = "";
    public string Details { get; set; } = "";
    public decimal Amount { get; set; }
}

public class CustomerDue
{
    public string Id { get; set; } = Guid.NewGuid().ToString();
    public string Date { get; set; } = DateTime.Today.ToString("yyyy-MM-dd");
    public string Customer { get; set; } = "";
    public string Mobile { get; set; } = "";
    public string Details { get; set; } = "";
    public decimal TotalAmount { get; set; }
    public decimal PaidAmount { get; set; }
    public decimal DueAmount => Math.Max(0, TotalAmount - PaidAmount);
}

public class DueRow
{
    public string Source { get; set; } = "";
    public string Key { get; set; } = "";
    public string Customer { get; set; } = "";
    public string Mobile { get; set; } = "";
    public string Date { get; set; } = "";
    public string Details { get; set; } = "";
    public decimal Total { get; set; }
    public decimal Received { get; set; }
    public decimal Due { get; set; }
}

public class AppSettings
{
    public string GoogleDriveFolder { get; set; } = "";
}

static class Program
{
    private static readonly string LogDirectory = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "AbhishekLogistics");
    private static string LogFile => Path.Combine(LogDirectory, "error_log.txt");

    [STAThread]
    static void Main()
    {
        try
        {
            Directory.CreateDirectory(LogDirectory);
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += (_, e) => LogAndShow(e.Exception, "Windows Forms");
            AppDomain.CurrentDomain.UnhandledException += (_, e) =>
                LogAndShow(e.ExceptionObject as Exception ?? new Exception(e.ExceptionObject?.ToString() ?? "Unknown error"), "AppDomain");
            TaskScheduler.UnobservedTaskException += (_, e) =>
            {
                WriteLog(e.Exception, "Background task");
                e.SetObserved();
            };

            ApplicationConfiguration.Initialize();
            Application.Run(new MainForm());
        }
        catch (Exception ex)
        {
            LogAndShow(ex, "Application startup");
        }
    }

    private static void LogAndShow(Exception exception, string source)
    {
        WriteLog(exception, source);
        try
        {
            MessageBox.Show(
                "Abhishek Logistics ko start karte waqt error aayi.\n\n" +
                "Error log yahan save hua hai:\n" + LogFile +
                "\n\nKripya is file ko support ke liye bhejein.\n\n" +
                exception.Message,
                "Abhishek Logistics - Startup Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
        catch
        {
            // Logging must remain available even if the message box cannot be shown.
        }
    }

    private static void WriteLog(Exception exception, string source)
    {
        try
        {
            Directory.CreateDirectory(LogDirectory);
            File.AppendAllText(LogFile,
                $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Source: {source}{Environment.NewLine}" +
                $"OS: {Environment.OSVersion}{Environment.NewLine}" +
                $"64-bit OS: {Environment.Is64BitOperatingSystem}; 64-bit process: {Environment.Is64BitProcess}{Environment.NewLine}" +
                exception + Environment.NewLine +
                new string('-', 72) + Environment.NewLine);
        }
        catch
        {
            // Never let a logging failure hide the original application exception.
        }
    }
}

public class MainForm : Form
{
    readonly string dataDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "AbhishekLogistics");
    string DataFile => Path.Combine(dataDir, "bookings.json");
    string ExpenseFile => Path.Combine(dataDir, "expenses.json");
    string DueFile => Path.Combine(dataDir, "customer_dues.json");
    string SettingsFile => Path.Combine(dataDir, "settings.json");
    string driveFolder = "";
    readonly BindingList<Booking> bookings = new();
    readonly BindingList<ShopExpense> expenses = new();
    readonly BindingList<CustomerDue> manualDues = new();
    readonly DataGridView dueGrid = new();
    readonly TextBox dueCustomer = new(), dueMobile = new(), dueDetails = new(), dueTotal = new();
    readonly Dictionary<string, Control> inputs = new();
    readonly DataGridView grid = new();
    readonly DataGridView expenseGrid = new();
    readonly TextBox search = new();
    readonly Label profitSummary = new();
    readonly Label dashBookings = new(), dashSales = new(), dashGross = new(), dashExpenses = new();
    readonly Label dashNet = new(), dashDtdc = new(), dashDelhivery = new(), dashMonthNet = new();
    readonly DateTimePicker reportFrom = new();
    readonly DateTimePicker reportTo = new();
    readonly TextBox expenseCategory = new();
    readonly TextBox expenseDetails = new();
    readonly TextBox expenseAmount = new();
    Booking? printBooking;
    List<Booking> printBookings = new();
    bool printTwoPerPage;
    string? editingBillNo;
    TabControl? appTabs;
    TabPage? bookingEntryPage;
    readonly PrintDocument printDoc = new();
    readonly PrintDocument labelPrintDoc = new();
    readonly PrintDocument combinedPrintDoc = new();
    Booking? lastSavedBooking;
    Panel? dashboardLogoHeader;

    public MainForm()
    {
        Text = "Abhishek Logistics - Courier Billing & Profit";
        Width = 1160; Height = 850; MinimumSize = new Size(960, 680);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 9.5f);
        BackColor = Color.FromArgb(242, 246, 250);
        Directory.CreateDirectory(dataDir);
        LoadSettings();
        LoadBookings();
        LoadExpenses();
        LoadManualDues();
        printDoc.PrintPage += PrintDoc_PrintPage;
        labelPrintDoc.PrintPage += ShippingLabel_PrintPage;
        combinedPrintDoc.PrintPage += CombinedSideBySide_PrintPage;
        FormClosing += (_, _) => AutomaticDriveBackup();

        var header = new Panel { Dock = DockStyle.Top, Height = 86, BackColor = Color.FromArgb(18, 61, 112) };
        dashboardLogoHeader = header;
        var title = new Label { Text = "ABHISHEK LOGISTICS", ForeColor = Color.White, Font = new Font("Segoe UI", 21, FontStyle.Bold), AutoSize = true, Location = new Point(22, 8) };
        var sub = new Label { Text = "DTDC  |  DELHIVERY COURIER BOOKING & BILLING     •     7071919194", ForeColor = Color.FromArgb(220,235,250), AutoSize = true, Location = new Point(25, 48) };
        header.Controls.Add(title); header.Controls.Add(sub); Controls.Add(header);

        var tabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(8, 5), Appearance = TabAppearance.FlatButtons, SizeMode = TabSizeMode.Fixed, ItemSize = new Size(0, 1) };
        appTabs = tabs;
        var dashboardTab = new TabPage("  Dashboard  ") { BackColor = BackColor };
        var entryTab = new TabPage("  New Booking  ") { BackColor = BackColor };
        bookingEntryPage = entryTab;
        var historyTab = new TabPage("  Booking History  ") { BackColor = BackColor };
        var expenseTab = new TabPage("  Shop Expenses  ") { BackColor = BackColor };
        var reportTab = new TabPage("  Profit Report  ") { BackColor = BackColor };
        var dueTab = new TabPage("  Customer Due  ") { BackColor = BackColor };
        tabs.TabPages.AddRange(new[] { dashboardTab, entryTab, historyTab, expenseTab, reportTab, dueTab });

        // Left navigation sidebar: simple, large buttons for quick shop use.
        var sideNav = new Panel { Dock = DockStyle.Left, Width = 235, BackColor = Color.FromArgb(15, 39, 70), Padding = new Padding(10, 18, 10, 10) };
        var navCaption = new Label { Text = "MAIN MENU", ForeColor = Color.FromArgb(160,190,220), Font = new Font("Segoe UI", 9, FontStyle.Bold), Dock = DockStyle.Top, Height = 34, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(8,0,0,0) };
        sideNav.Controls.Add(navCaption);
        var navPanel = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 390, Width = 215, AutoScroll = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, BackColor = Color.Transparent };
        sideNav.Controls.Add(navPanel);
        var navItems = new (string Text, TabPage Page)[]
        {
            ("  Dashboard", dashboardTab),
            ("  New Booking", entryTab),
            ("  Booking History", historyTab),
            ("  Shop Expenses", expenseTab),
            ("  Profit & Loss", reportTab),
            ("  Customer Due", dueTab)
        };
        foreach (var item in navItems)
        {
            var navButton = new Button
            {
                Text = item.Text,
                Width = 205,
                Height = 49,
                Margin = new Padding(0, 5, 0, 5),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(25, 57, 92),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft,
                Cursor = Cursors.Hand
            };
            navButton.FlatAppearance.BorderSize = 0;
            navButton.FlatAppearance.MouseOverBackColor = Color.FromArgb(38, 83, 130);
            navButton.Click += (_, _) => tabs.SelectedTab = item.Page;
            navPanel.Controls.Add(navButton);
        }

        Controls.Add(tabs);
        Controls.Add(sideNav);
        Controls.Add(header);
        header.BringToFront();

        BuildDashboard(dashboardTab);
        BuildEntry(entryTab);
        BuildHistory(historyTab);
        BuildExpenses(expenseTab);
        BuildProfitReport(reportTab);
        BuildCustomerDue(dueTab);
        RefreshDashboard();
    }

    void BuildDashboard(TabPage page)
    {
        var p = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(22) };
        page.Controls.Add(p);
        p.Controls.Add(new Label { Text = "Business Dashboard / आज का हिसाब", Font = new Font("Segoe UI", 19, FontStyle.Bold), ForeColor = Color.FromArgb(18,61,112), AutoSize = true, Location = new Point(22, 18) });
        p.Controls.Add(new Label { Text = "आपकी बुकिंग, बिक्री और मुनाफे का छोटा सा सार", Font = new Font("Segoe UI", 10), ForeColor = Color.DimGray, AutoSize = true, Location = new Point(25, 56) });

        // Render all three brands into one composite image and show a single PictureBox.
        var dashboardLogos = AddCombinedLogoImage(dashboardLogoHeader!, null, 0, 5, 420, 76);
        void PositionDashboardLogos()
        {
            int right = dashboardLogoHeader!.ClientSize.Width - 18;
            dashboardLogos.Location = new Point(right - dashboardLogos.Width, 12);
            dashboardLogoHeader.Controls.SetChildIndex(dashboardLogos, 0);
            dashboardLogos.BringToFront();
            dashboardLogos.Invalidate();
        }
        dashboardLogoHeader!.Resize += (_, _) => PositionDashboardLogos();
        PositionDashboardLogos();

        AddDashboardCard(p, "आज की बुकिंग", dashBookings, 22, 100);
        AddDashboardCard(p, "आज की बिक्री", dashSales, 300, 100);
        AddDashboardCard(p, "आज का Gross Profit", dashGross, 578, 100);
        AddDashboardCard(p, "आज का दुकान खर्च", dashExpenses, 22, 260);
        AddDashboardCard(p, "आज का NET PROFIT", dashNet, 300, 260);
        AddDashboardCard(p, "DTDC पार्सल (आज)", dashDtdc, 578, 260);
        AddDashboardCard(p, "Delhivery पार्सल (आज)", dashDelhivery, 22, 420);
        AddDashboardCard(p, "इस महीने का NET PROFIT", dashMonthNet, 300, 420);
        var driveSetup = new Button { Text = "Google Drive Folder Set Karein", Location = new Point(578, 455), Width = 235, Height = 42, BackColor = Color.FromArgb(18,61,112), ForeColor = Color.White };
        driveSetup.Click += (_, _) => ConfigureDriveFolder();
        p.Controls.Add(driveSetup);
        var driveBackup = new Button { Text = "Backup Now", Location = new Point(578, 505), Width = 190, Height = 42, BackColor = Color.FromArgb(30,125,75), ForeColor = Color.White };
        driveBackup.Click += (_, _) => BackupToGoogleDrive(true);
        p.Controls.Add(driveBackup);
        var refresh = new Button { Text = "Refresh Dashboard", Location = new Point(578, 555), Width = 190, Height = 38 };
        refresh.Click += (_, _) => RefreshDashboard();
        p.Controls.Add(refresh);
    }

    Image LoadResizedLogo(string fileName, int boxWidth, int boxHeight)
    {
        // Decode original logo bytes with ImageSharp, then convert them to a
        // standard PNG stream before passing the image to Windows GDI+.
        // This avoids GDI+ JPEG decoder failures seen on the shop laptop.
        byte[] imageBytes;
        var assembly = Assembly.GetExecutingAssembly();
        string? resourceName = assembly.GetManifestResourceNames()
            .FirstOrDefault(name => name.EndsWith("." + fileName, StringComparison.OrdinalIgnoreCase));

        if (resourceName != null)
        {
            using var stream = assembly.GetManifestResourceStream(resourceName);
            if (stream == null)
                throw new FileNotFoundException("Embedded logo stream not found: " + fileName);
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            imageBytes = buffer.ToArray();
        }
        else
        {
            string externalPath = Path.Combine(AppContext.BaseDirectory, "Assets", fileName);
            if (!File.Exists(externalPath))
                throw new FileNotFoundException("Logo not found in EXE resources or Assets folder: " + fileName);
            imageBytes = File.ReadAllBytes(externalPath);
        }

        using var normalizedPng = new MemoryStream();
        using (var decoded = SixLabors.ImageSharp.Image.Load<Rgba32>(imageBytes))
        {
            // Keep the complete supplied logo artwork. Do not auto-trim by
            // pixel thresholds: JPEG background noise and pale pixels can make
            // the crop bounds unstable and clip the lower ABHISHEK LOGISTICS text.


            decoded.Save(normalizedPng, new SixLabors.ImageSharp.Formats.Png.PngEncoder());
        }
        normalizedPng.Position = 0;

        using var sourceImage = Image.FromStream(normalizedPng);
        using var detachedImage = new Bitmap(sourceImage);
        double scale = Math.Min((double)boxWidth / detachedImage.Width, (double)boxHeight / detachedImage.Height);
        int w = Math.Max(1, (int)Math.Round(detachedImage.Width * scale));
        int h = Math.Max(1, (int)Math.Round(detachedImage.Height * scale));
        var result = new Bitmap(boxWidth, boxHeight, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(result))
        {
            g.Clear(Color.White);
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
            g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
            g.DrawImage(detachedImage, new Rectangle((boxWidth - w) / 2, (boxHeight - h) / 2, w, h));
        }
        return result;
    }

    Bitmap CropLogoToArtwork(Image source, string fileName)
    {
        // Trim only the supplied background margins, with a safety pad around
        // every detected edge so no letter or the lower shop-name line is cut.
        using var bitmap = new Bitmap(source);
        int minX = bitmap.Width, minY = bitmap.Height, maxX = -1, maxY = -1;
        bool isDelhivery = fileName.Contains("delhivery", StringComparison.OrdinalIgnoreCase);
        bool isDtdc = fileName.Contains("dtdc", StringComparison.OrdinalIgnoreCase);
        for (int py = 0; py < bitmap.Height; py++)
        {
            for (int px = 0; px < bitmap.Width; px++)
            {
                Color c = bitmap.GetPixel(px, py);
                bool content;
                if (isDtdc)
                    content = c.A > 24;
                else if (isDelhivery)
                    content = (c.R > 205 && c.G > 205 && c.B > 205) ||
                              (c.R > 165 && c.G < 105 && c.B < 135);
                else
                    content = c.R < 232 || c.G < 232 || c.B < 232;

                if (!content) continue;
                minX = Math.Min(minX, px); minY = Math.Min(minY, py);
                maxX = Math.Max(maxX, px); maxY = Math.Max(maxY, py);
            }
        }
        if (maxX < minX || maxY < minY) return new Bitmap(bitmap);
        int padX = Math.Max(3, (maxX - minX + 1) / 30);
        int padY = Math.Max(3, (maxY - minY + 1) / 24);
        minX = Math.Max(0, minX - padX); minY = Math.Max(0, minY - padY);
        maxX = Math.Min(bitmap.Width - 1, maxX + padX);
        maxY = Math.Min(bitmap.Height - 1, maxY + padY);
        var cropped = new Bitmap(maxX - minX + 1, maxY - minY + 1, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(cropped))
        {
            g.Clear(Color.White);
            g.DrawImage(bitmap,
                new Rectangle(0, 0, cropped.Width, cropped.Height),
                new Rectangle(minX, minY, cropped.Width, cropped.Height),
                GraphicsUnit.Pixel);
        }
        return cropped;
    }

    Bitmap CreateCombinedLogoImage(string? courierFileName)
    {
        bool dashboard = string.IsNullOrWhiteSpace(courierFileName);
        int width = dashboard ? 900 : 720;
        int height = dashboard ? 195 : 208;
        int slots = dashboard ? 3 : 2;
        using var ownSource = LoadOriginalAspectLogo("abhishek-logistics.jpg");
        using var courierSource = dashboard ? null : LoadOriginalAspectLogo(courierFileName!);
        using var dtdcSource = dashboard ? LoadOriginalAspectLogo("dtdc.jpg") : null;
        using var delhiverySource = dashboard ? LoadOriginalAspectLogo("delhivery.jpg") : null;
        using var own = ownSource == null ? null : CropLogoToArtwork(ownSource, "abhishek-logistics.jpg");
        using var courier = courierSource == null ? null : CropLogoToArtwork(courierSource, courierFileName!);
        using var dtdc = dtdcSource == null ? null : CropLogoToArtwork(dtdcSource, "dtdc.jpg");
        using var delhivery = delhiverySource == null ? null : CropLogoToArtwork(delhiverySource, "delhivery.jpg");

        var output = new Bitmap(width, height, PixelFormat.Format24bppRgb);
        using (var g = Graphics.FromImage(output))
        {
            g.Clear(Color.White);
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
            void DrawFit(Image? image, int slot)
            {
                if (image == null) return;
                float cellW = width / (float)slots;
                float padX = dashboard ? 10 : 14;
                float padY = 8;
                float maxW = cellW - padX * 2;
                float maxH = height - padY * 2;
                float scale = Math.Min(maxW / image.Width, maxH / image.Height);
                float drawW = image.Width * scale;
                float drawH = image.Height * scale;
                float x = slot * cellW + (cellW - drawW) / 2f;
                float y = (height - drawH) / 2f;
                g.DrawImage(image, x, y, drawW, drawH);
            }
            if (dashboard)
            {
                DrawFit(own, 0);
                DrawFit(dtdc, 1);
                DrawFit(delhivery, 2);
            }
            else
            {
                // Courier first, shop logo second on each printed bill/label.
                DrawFit(courier, 0);
                DrawFit(own, 1);
            }
        }
        return output;
    }

    PictureBox AddCombinedLogoImage(Control parent, string? courierFileName, int x, int y, int width, int height)
    {
        var picture = new PictureBox
        {
            Location = new Point(x, y),
            Size = new Size(width, height),
            BackColor = Color.White,
            SizeMode = PictureBoxSizeMode.Zoom,
            BorderStyle = BorderStyle.None,
            Anchor = AnchorStyles.Top | AnchorStyles.Left
        };
        try
        {
            picture.Image = CreateCombinedLogoImage(courierFileName);
        }
        catch (Exception ex)
        {
            try
            {
                File.AppendAllText(Path.Combine(dataDir, "error_log.txt"),
                    $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Combined logo creation failed: {courierFileName ?? "dashboard"}{Environment.NewLine}{ex}{Environment.NewLine}");
            }
            catch { }
        }
        parent.Controls.Add(picture);
        picture.BringToFront();
        return picture;
    }

    PictureBox AddLogoImage(Control parent, string fileName, int x, int y, int width, int height)
    {
        var picture = new PictureBox
        {
            Location = new Point(x, y),
            Size = new Size(width, height),
            BackColor = Color.White,
            SizeMode = PictureBoxSizeMode.Zoom,
            BorderStyle = BorderStyle.None,
            Anchor = AnchorStyles.Top | AnchorStyles.Left
        };
        try
        {
            picture.Image = LoadResizedLogo(fileName, width, height);
        }
        catch (Exception ex)
        {
            // A missing or damaged embedded logo must never prevent the whole app from starting.
            try
            {
                File.AppendAllText(Path.Combine(dataDir, "error_log.txt"),
                    $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Logo skipped: {fileName}{Environment.NewLine}{ex}{Environment.NewLine}");
            }
            catch { }
            picture.Image = null;
        }
        parent.Controls.Add(picture);

        // Keep the logo image above every other header child control.
        // This prevents a later-added label/panel from painting over the
        // lower ABHISHEK LOGISTICS lettering.
        parent.Controls.SetChildIndex(picture, 0);
        picture.BringToFront();
        picture.Invalidate();
        return picture;
    }

    Image? LoadCourierLogo(string fileName)
    {
        try
        {
            return LoadResizedLogo(fileName, 600, 600);
        }
        catch (Exception ex)
        {
            // Printing should continue even if an optional courier logo is damaged.
            try
            {
                File.AppendAllText(Path.Combine(dataDir, "error_log.txt"),
                    $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Print logo skipped: {fileName}{Environment.NewLine}{ex}{Environment.NewLine}");
            }
            catch { }
            return null;
        }
    }

    Image? LoadOriginalAspectLogo(string fileName)
    {
        try
        {
            byte[] imageBytes;
            var assembly = Assembly.GetExecutingAssembly();
            string? resourceName = assembly.GetManifestResourceNames()
                .FirstOrDefault(name => name.EndsWith("." + fileName, StringComparison.OrdinalIgnoreCase));

            if (resourceName != null)
            {
                using var stream = assembly.GetManifestResourceStream(resourceName);
                if (stream == null) throw new FileNotFoundException("Embedded logo stream not found: " + fileName);
                using var buffer = new MemoryStream();
                stream.CopyTo(buffer);
                imageBytes = buffer.ToArray();
            }
            else
            {
                string externalPath = Path.Combine(AppContext.BaseDirectory, "Assets", fileName);
                if (!File.Exists(externalPath)) throw new FileNotFoundException("Logo not found: " + fileName);
                imageBytes = File.ReadAllBytes(externalPath);
            }

            using var normalizedPng = new MemoryStream();
            using (var decoded = SixLabors.ImageSharp.Image.Load<Rgba32>(imageBytes))
                decoded.Save(normalizedPng, new SixLabors.ImageSharp.Formats.Png.PngEncoder());
            normalizedPng.Position = 0;
            using var sourceImage = Image.FromStream(normalizedPng);
            return new Bitmap(sourceImage);
        }
        catch (Exception ex)
        {
            try
            {
                File.AppendAllText(Path.Combine(dataDir, "error_log.txt"),
                    $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Original-aspect logo load failed: {fileName}{Environment.NewLine}{ex}{Environment.NewLine}");
            }
            catch { }
            return null;
        }
    }

    string GetCourierLogoFileName(string? company)
    {
        // Match the selected booking company, not a fixed/default courier logo.
        var selected = (company ?? "").Trim();
        if (selected.Contains("DTDC", StringComparison.OrdinalIgnoreCase)) return "dtdc.jpg";
        if (selected.Contains("Delhivery", StringComparison.OrdinalIgnoreCase)) return "delhivery.jpg";
        return "";
    }

    void DrawBookingLogos(Graphics g, Booking b, float x, float y, float maxWidth, float height)
    {
        // One combined image per courier, with courier logo and shop logo side by side.
        string courierFile = GetCourierLogoFileName(b.Company);
        if (string.IsNullOrWhiteSpace(courierFile)) return;
        using var combined = CreateCombinedLogoImage(courierFile);
        float scale = Math.Min(maxWidth / combined.Width, height / (float)combined.Height);
        float drawW = combined.Width * scale;
        float drawH = combined.Height * scale;
        float drawX = x + (maxWidth - drawW) / 2f;
        float drawY = y + (height - drawH) / 2f;
        g.DrawImage(combined, drawX, drawY, drawW, drawH);
    }

    void AddDashboardBrandLogo(Control parent, string mainText, string subText, Color mainColor, Color accentColor, int x, int y, int width)
    {
        var logo = new Panel
        {
            Location = new Point(x, y),
            Size = new Size(width, 62),
            BackColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle
        };
        logo.Controls.Add(new Label
        {
            Text = mainText,
            Location = new Point(4, 9),
            Size = new Size(width - 8, 27),
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = mainColor,
            Font = new Font("Segoe UI", mainText == "DELHIVERY" ? 10.5f : 15f, FontStyle.Bold),
            AutoEllipsis = true
        });
        logo.Controls.Add(new Label
        {
            Text = subText,
            Location = new Point(4, 35),
            Size = new Size(width - 8, 16),
            TextAlign = ContentAlignment.MiddleCenter,
            ForeColor = accentColor,
            Font = new Font("Segoe UI", 7.5f, FontStyle.Bold)
        });
        parent.Controls.Add(logo);
    }

    void AddDashboardCard(Control parent, string heading, Label value, int x, int y)
    {
        var card = new Panel { Location = new Point(x, y), Size = new Size(250, 125), BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle };
        card.Controls.Add(new Label { Text = heading, Location = new Point(14, 15), AutoSize = true, ForeColor = Color.FromArgb(75,90,108), Font = new Font("Segoe UI", 10, FontStyle.Bold) });
        value.Location = new Point(14, 52); value.Size = new Size(220, 52);
        value.Font = new Font("Segoe UI", 21, FontStyle.Bold); value.ForeColor = Color.FromArgb(18,61,112);
        card.Controls.Add(value); parent.Controls.Add(card);
    }

    void RefreshDashboard()
    {
        if (dashBookings.IsDisposed) return;
        var today = DateTime.Today;
        var todayBookings = bookings.Where(b => DateTime.TryParse(b.Date, out var d) && d.Date == today).ToList();
        var todayExpenses = expenses.Where(e => DateTime.TryParse(e.Date, out var d) && d.Date == today).ToList();
        decimal sales = todayBookings.Sum(b => b.Amount);
        decimal gross = todayBookings.Sum(b => b.BookingProfit);
        decimal otherExpenses = todayExpenses.Sum(e => e.Amount);
        var monthStart = new DateTime(today.Year, today.Month, 1);
        var monthBookings = bookings.Where(b => DateTime.TryParse(b.Date, out var d) && d.Date >= monthStart && d.Date <= today).ToList();
        var monthExpenses = expenses.Where(e => DateTime.TryParse(e.Date, out var d) && d.Date >= monthStart && d.Date <= today).Sum(e => e.Amount);
        dashBookings.Text = todayBookings.Count.ToString();
        dashSales.Text = "₹" + sales.ToString("N2");
        dashGross.Text = "₹" + gross.ToString("N2");
        dashExpenses.Text = "₹" + otherExpenses.ToString("N2");
        dashNet.Text = "₹" + (gross - otherExpenses).ToString("N2");
        dashDtdc.Text = todayBookings.Count(b => b.Company.Equals("DTDC", StringComparison.OrdinalIgnoreCase)).ToString();
        dashDelhivery.Text = todayBookings.Count(b => b.Company.Equals("Delhivery", StringComparison.OrdinalIgnoreCase)).ToString();
        dashMonthNet.Text = "₹" + (monthBookings.Sum(b => b.BookingProfit) - monthExpenses).ToString("N2");
    }

    void BuildEntry(TabPage page)
    {
        var panel = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(18) };
        page.Controls.Add(panel);
        panel.Controls.Add(new Label { Text = "New Courier Booking", Font = new Font("Segoe UI", 16, FontStyle.Bold), ForeColor = Color.FromArgb(18,61,112), AutoSize = true, Location = new Point(20, 15) });

        int colW = 410, gap = 24, leftX = 22, rightX = leftX + colW + gap;
        void AddField(Control parent, string label, string key, int x, int y, int width, bool multiline = false, string[]? choices = null)
        {
            parent.Controls.Add(new Label { Text = label, Location = new Point(x, y), AutoSize = true, ForeColor = Color.FromArgb(55,70,88) });
            Control c;
            if (choices != null)
            {
                var cb = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(x, y + 22), Width = width };
                cb.Items.AddRange(choices.Cast<object>().ToArray()); cb.SelectedIndex = 0; c = cb;
            }
            else
                c = new TextBox { Location = new Point(x, y + 22), Width = width, Height = multiline ? 42 : 25, Multiline = multiline, ScrollBars = multiline ? ScrollBars.Vertical : ScrollBars.None };
            parent.Controls.Add(c); inputs[key] = c;
        }

        // Booking details at the top
        AddField(panel, "Bill No.", "BillNo", leftX, 62, colW - 10);
        AddField(panel, "Date", "Date", rightX, 62, colW - 10);
        AddField(panel, "Courier Company", "Company", leftX, 130, colW - 10, choices: new[] { "DTDC", "Delhivery", "Other" });
        AddField(panel, "AWB / Tracking No.", "Awb", rightX, 130, colW - 10);

        // Sender and Receiver details side-by-side in separate panels
        int sectionY = 202;
        var senderBox = new GroupBox { Text = "SENDER DETAILS / भेजने वाले की जानकारी", Location = new Point(leftX, sectionY), Size = new Size(colW, 235), ForeColor = Color.FromArgb(18,61,112), Font = new Font("Segoe UI", 9, FontStyle.Bold) };
        var receiverBox = new GroupBox { Text = "RECEIVER DETAILS / पाने वाले की जानकारी", Location = new Point(rightX, sectionY), Size = new Size(colW, 235), ForeColor = Color.FromArgb(18,61,112), Font = new Font("Segoe UI", 9, FontStyle.Bold) };
        AddField(senderBox, "Sender Name", "Sender", 14, 28, colW - 40);
        AddField(senderBox, "Sender Mobile", "SenderMobile", 14, 88, colW - 40);
        AddField(senderBox, "Sender Address", "SenderAddress", 14, 148, colW - 40, multiline: true);
        AddField(receiverBox, "Receiver Name", "Receiver", 14, 28, colW - 40);
        AddField(receiverBox, "Receiver Mobile", "ReceiverMobile", 14, 88, colW - 40);
        AddField(receiverBox, "Receiver Address", "ReceiverAddress", 14, 148, colW - 40, multiline: true);
        panel.Controls.Add(senderBox); panel.Controls.Add(receiverBox);

        // Shipment and payment details
        int detailsY = sectionY + 250;
        AddField(panel, "Destination / City", "Destination", leftX, detailsY, colW - 10);
        AddField(panel, "Weight (Kg)", "Weight", rightX, detailsY, colW - 10);
        AddField(panel, "Service Type", "Service", leftX, detailsY + 68, colW - 10, choices: new[] { "Surface", "Air", "Express", "Document", "Other" });
        AddField(panel, "Customer Amount (₹)", "Amount", rightX, detailsY + 68, colW - 10);
        AddField(panel, "Amount Received (₹)", "AmountReceived", leftX, detailsY + 136, colW - 10);
        AddField(panel, "Courier Company Cost (₹)", "CourierCost", rightX, detailsY + 136, colW - 10);

        int remarksY = detailsY + 214;
        panel.Controls.Add(new Label { Text = "Remarks", Location = new Point(leftX, remarksY), AutoSize = true, ForeColor = Color.FromArgb(55,70,88) });
        var remarksBox = new TextBox { Location = new Point(leftX, remarksY + 22), Width = colW * 2 + gap - 10, Height = 54, Multiline = true, ScrollBars = ScrollBars.Vertical };
        panel.Controls.Add(remarksBox); inputs["Remarks"] = remarksBox;
        var buttons = new FlowLayoutPanel { Location = new Point(leftX, remarksY + 88), AutoSize = true, WrapContents = true };
        var save = new Button { Text = "Save Booking", BackColor = Color.FromArgb(18,61,112), ForeColor = Color.White, Width = 150, Height = 42 };
        save.Click += (_, _) => SaveBooking();
        var print = new Button { Text = "Print Bill", Width = 120, Height = 42 };
        print.Click += (_, _) => { var booking = ReadForm(); if (ValidateBooking(booking)) PrintBooking(booking); };
        var printBoth = new Button { Text = "Print Both (Bill + Label)", Width = 190, Height = 42, BackColor = Color.FromArgb(30,125,75), ForeColor = Color.White };
        printBoth.Click += (_, _) => PrintBothBookingAndLabel();
        var savePdf = new Button { Text = "Save PDF", Width = 120, Height = 42 };
        savePdf.Click += (_, _) => { var booking = ReadForm(); if (ValidateBooking(booking)) SaveBookingPdf(booking); };
        var clear = new Button { Text = "Clear Form", Width = 120, Height = 42 };
        clear.Click += (_, _) => ClearForm();
        var backup = new Button { Text = "Export Backup", Width = 130, Height = 42 };
        backup.Click += (_, _) => ExportBackup();
        buttons.Controls.AddRange(new Control[] { save, printBoth, print, savePdf, clear, backup });
        panel.Controls.Add(buttons);
        SetInput("Date", DateTime.Today.ToString("yyyy-MM-dd"));
        SetInput("BillNo", NextBillNo());
    }

    void BuildHistory(TabPage page)
    {
        var p = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12), AutoScroll = true }; page.Controls.Add(p);
        p.Controls.Add(new Label { Text = "Saved Bookings / पुरानी बिलिंग", Font = new Font("Segoe UI", 16, FontStyle.Bold), ForeColor = Color.FromArgb(18,61,112), AutoSize = true, Location = new Point(16, 15) });
        search.Location = new Point(14, 55); search.Width = 300; search.PlaceholderText = "Search bill no., AWB, sender or receiver"; search.TextChanged += (_, _) => RefreshGrid(); p.Controls.Add(search);
        var reload = new Button { Text = "Refresh", Location = new Point(325, 53), Width = 85 }; reload.Click += (_, _) => { LoadBookings(); RefreshGrid(); }; p.Controls.Add(reload);
        var import = new Button { Text = "Import Backup", Location = new Point(418, 53), Width = 115 }; import.Click += (_, _) => ImportBackup(); p.Controls.Add(import);
        grid.Location = new Point(14, 145); grid.Size = new Size(880, 500); grid.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
        grid.ReadOnly = true; grid.AllowUserToAddRows = false; grid.AutoGenerateColumns = false; grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect; grid.MultiSelect = true;
        grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True; grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        AddGridColumn("Bill No.", "BillNo", 95); AddGridColumn("Date", "Date", 85); AddGridColumn("Company", "Company", 85); AddGridColumn("AWB", "Awb", 120); AddGridColumn("Receiver", "Receiver", 120); AddGridColumn("Customer ₹", "Amount", 85); AddGridColumn("Courier Cost ₹", "CourierCost", 95); AddGridColumn("Profit ₹", "BookingProfit", 85);
        p.Controls.Add(grid);
        var actions = new FlowLayoutPanel { Location = new Point(14, 95), Size = new Size(880, 42), Anchor = AnchorStyles.Top | AnchorStyles.Left, WrapContents = false };
        var edit = new Button { Text = "Edit Selected", Width = 115, Height = 36 };
        edit.Click += (_, _) => EditSelected();
        var open = new Button { Text = "Open / Preview Bill", Width = 145, Height = 36 };
        open.Click += (_, _) => { if (GetSelectedBooking() is Booking b) PreviewBooking(b); else MessageBox.Show("Pehle list se ek booking select karein."); };
        var printSelected = new Button { Text = "Print Bill", Width = 95, Height = 36 };
        printSelected.Click += (_, _) => { if (GetSelectedBooking() is Booking b) PrintBooking(b); else MessageBox.Show("Pehle list se ek booking select karein."); };
        var pdf = new Button { Text = "Save Selected PDF", Width = 135, Height = 36 };
        pdf.Click += (_, _) => { if (GetSelectedBooking() is Booking b) SaveBookingPdf(b); else MessageBox.Show("Pehle list se ek booking select karein."); };
        var printTwo = new Button { Text = "Print 2 Bookings (A4)", Width = 165, Height = 36 };
        printTwo.Click += (_, _) => PrintTwoBookingsA4();
        var delete = new Button { Text = "Delete Selected", Width = 120, Height = 36 };
        delete.Click += (_, _) => DeleteSelected();
        actions.Controls.Add(edit); actions.Controls.Add(open); actions.Controls.Add(printSelected); actions.Controls.Add(pdf); actions.Controls.Add(printTwo); actions.Controls.Add(delete); p.Controls.Add(actions);
        grid.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0 && grid.Rows[e.RowIndex].DataBoundItem is Booking selected) PreviewBooking(selected); };
        RefreshGrid();
    }

    Booking? GetSelectedBooking() => grid.CurrentRow?.DataBoundItem as Booking ?? (grid.SelectedRows.Count > 0 ? grid.SelectedRows[0].DataBoundItem as Booking : null);

    void AddGridColumn(string heading, string property, int width) =>
        grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = heading, DataPropertyName = property, Width = width });

    void BuildExpenses(TabPage page)
    {
        var p = new Panel { Dock = DockStyle.Fill, Padding = new Padding(18), AutoScroll = true }; page.Controls.Add(p);
        p.Controls.Add(new Label { Text = "Shop Expenses / दुकान के खर्च", Font = new Font("Segoe UI", 16, FontStyle.Bold), ForeColor = Color.FromArgb(18,61,112), AutoSize = true, Location = new Point(18, 15) });
        p.Controls.Add(new Label { Text = "Date", Location = new Point(20, 90), AutoSize = true });
        var date = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "yyyy-MM-dd", Location = new Point(20, 113), Width = 145, Name = "expenseDate" }; p.Controls.Add(date);
        p.Controls.Add(new Label { Text = "Category", Location = new Point(180, 90), AutoSize = true });
        expenseCategory.SetBounds(180, 113, 155, 25); p.Controls.Add(expenseCategory);
        p.Controls.Add(new Label { Text = "Details", Location = new Point(350, 90), AutoSize = true });
        expenseDetails.SetBounds(350, 113, 220, 25); p.Controls.Add(expenseDetails);
        p.Controls.Add(new Label { Text = "Amount (₹)", Location = new Point(585, 90), AutoSize = true });
        expenseAmount.SetBounds(585, 113, 120, 25); p.Controls.Add(expenseAmount);
        var add = new Button { Text = "Add Expense", Location = new Point(720, 110), Width = 130, Height = 32 };
        add.Click += (_, _) =>
        {
            if (!decimal.TryParse(expenseAmount.Text.Trim(), out var amount) || amount <= 0 || string.IsNullOrWhiteSpace(expenseCategory.Text))
            { MessageBox.Show("Category aur sahi Amount bharna zaroori hai."); return; }
            expenses.Insert(0, new ShopExpense { Date = date.Value.ToString("yyyy-MM-dd"), Category = expenseCategory.Text.Trim(), Details = expenseDetails.Text.Trim(), Amount = amount });
            SaveExpenses(); RefreshExpenseGrid(); RefreshProfitReport(); RefreshDashboard();
            expenseCategory.Clear(); expenseDetails.Clear(); expenseAmount.Clear();
        };
        p.Controls.Add(add);
        expenseGrid.SetBounds(20, 170, 850, 495); expenseGrid.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
        expenseGrid.ReadOnly = true; expenseGrid.AllowUserToAddRows = false; expenseGrid.AutoGenerateColumns = false;
        expenseGrid.DefaultCellStyle.WrapMode = DataGridViewTriState.True; expenseGrid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        expenseGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Date", DataPropertyName = "Date", Width = 140 });
        expenseGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Category", DataPropertyName = "Category", Width = 180 });
        expenseGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Details", DataPropertyName = "Details", Width = 350 });
        expenseGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Amount ₹", DataPropertyName = "Amount", Width = 140 });
        p.Controls.Add(expenseGrid);
        var delete = new Button { Text = "Delete Selected Expense", Location = new Point(20, 705), Width = 190, Height = 36, Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
        delete.Click += (_, _) =>
        {
            if (expenseGrid.CurrentRow?.DataBoundItem is ShopExpense ex && MessageBox.Show("Is expense ko delete karein?", "Confirm", MessageBoxButtons.YesNo) == DialogResult.Yes)
            { expenses.Remove(ex); SaveExpenses(); RefreshExpenseGrid(); RefreshProfitReport(); RefreshDashboard(); }
        };
        p.Controls.Add(delete);
        RefreshExpenseGrid();
    }

    void BuildProfitReport(TabPage page)
    {
        var p = new Panel { Dock = DockStyle.Fill, Padding = new Padding(20), AutoScroll = true }; page.Controls.Add(p);
        p.Controls.Add(new Label { Text = "Profit & Loss Report / मुनाफा रिपोर्ट", Font = new Font("Segoe UI", 18, FontStyle.Bold), ForeColor = Color.FromArgb(18,61,112), AutoSize = true, Location = new Point(20, 18) });
        // Date filters sit inside a dedicated padded panel so the picker text
        // and calendar button never collide with the border.
        var filterPanel = new Panel
        {
            Location = new Point(20, 72), Size = new Size(590, 138),
            BorderStyle = BorderStyle.FixedSingle, BackColor = Color.White,
            Padding = new Padding(12)
        };
        // Keep the captions comfortably below the panel's top border.
        var fromLabel = new Label { Text = "From Date", Location = new Point(16, 25), AutoSize = true, Font = new Font("Segoe UI", 9, FontStyle.Bold) };
        reportFrom.SetBounds(16, 52, 175, 34);
        reportFrom.Font = new Font("Segoe UI", 10);
        reportFrom.Format = DateTimePickerFormat.Custom;
        reportFrom.CustomFormat = "dd-MMM-yyyy";
        reportFrom.Value = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);
        var toLabel = new Label { Text = "To Date", Location = new Point(218, 25), AutoSize = true, Font = new Font("Segoe UI", 9, FontStyle.Bold) };
        reportTo.SetBounds(218, 52, 175, 34);
        reportTo.Font = new Font("Segoe UI", 10);
        reportTo.Format = DateTimePickerFormat.Custom;
        reportTo.CustomFormat = "dd-MMM-yyyy";
        var show = new Button { Text = "Show Report", Location = new Point(420, 50), Width = 130, Height = 36 };
        show.Click += (_, _) => RefreshProfitReport();
        filterPanel.Controls.Add(fromLabel);
        filterPanel.Controls.Add(reportFrom);
        filterPanel.Controls.Add(toLabel);
        filterPanel.Controls.Add(reportTo);
        filterPanel.Controls.Add(show);
        p.Controls.Add(filterPanel);
        profitSummary.SetBounds(22, 226, 1000, 300); profitSummary.Font = new Font("Segoe UI", 15, FontStyle.Regular); profitSummary.ForeColor = Color.FromArgb(35,55,75); p.Controls.Add(profitSummary);
        RefreshProfitReport();
    }

    void RefreshProfitReport()
    {
        if (profitSummary.IsDisposed) return;
        var from = reportFrom.Value.Date; var to = reportTo.Value.Date;
        var bs = bookings.Where(b => DateTime.TryParse(b.Date, out var d) && d.Date >= from && d.Date <= to).ToList();
        var es = expenses.Where(e => DateTime.TryParse(e.Date, out var d) && d.Date >= from && d.Date <= to).ToList();
        decimal sales = bs.Sum(b => b.Amount);
        decimal courier = bs.Sum(b => b.CourierCost);
        decimal gross = sales - courier;
        decimal other = es.Sum(e => e.Amount);
        decimal net = gross - other;
        profitSummary.Text =
            $"Period: {from:dd-MMM-yyyy} to {to:dd-MMM-yyyy}\r\n\r\n" +
            $"Total Bookings: {bs.Count}\r\n" +
            $"Customer se total liya: ₹{sales:N2}\r\n" +
            $"Courier company ko dena: ₹{courier:N2}\r\n" +
            $"Booking ka gross profit: ₹{gross:N2}\r\n" +
            $"Shop ke other expenses: ₹{other:N2}\r\n\r\n" +
            $"NET PROFIT: ₹{net:N2}";
    }

    void SetInput(string key, string value) { if (inputs.TryGetValue(key, out var c)) c.Text = value; }
    string GetInput(string key) => inputs.TryGetValue(key, out var c) ? c.Text.Trim() : "";
    Booking ReadForm() => new()
    {
        BillNo=GetInput("BillNo"), Date=GetInput("Date"), Company=GetInput("Company"), Awb=GetInput("Awb"),
        Sender=GetInput("Sender"), SenderMobile=GetInput("SenderMobile"), SenderAddress=GetInput("SenderAddress"),
        Receiver=GetInput("Receiver"), ReceiverMobile=GetInput("ReceiverMobile"), ReceiverAddress=GetInput("ReceiverAddress"),
        Destination=GetInput("Destination"), Weight=GetInput("Weight"), Service=GetInput("Service"),
        Amount=decimal.TryParse(GetInput("Amount"), out var a) ? a : 0,
        // Blank received amount means no payment received yet; do not silently mark the booking as fully paid.
        AmountReceived=decimal.TryParse(GetInput("AmountReceived"), out var received) ? received : 0,
        CourierCost=decimal.TryParse(GetInput("CourierCost"), out var cc) ? cc : 0,
        Remarks=GetInput("Remarks")
    };

    bool ValidateBooking(Booking b)
    {
        if (string.IsNullOrWhiteSpace(b.Sender) || string.IsNullOrWhiteSpace(b.Receiver) || b.Amount <= 0)
        { MessageBox.Show("Sender, Receiver aur Customer Amount bharna zaroori hai.", "Incomplete details"); return false; }
        if (b.AmountReceived < 0 || b.AmountReceived > b.Amount)
        { MessageBox.Show("Amount Received, Customer Amount se zyada nahi ho sakta."); return false; }
        if (b.CourierCost < 0)
        { MessageBox.Show("Courier Company Cost zero ya positive hona chahiye."); return false; }
        return true;
    }

    void SaveBooking()
    {
        var b = ReadForm(); if (!ValidateBooking(b)) return;
        if (!string.IsNullOrWhiteSpace(editingBillNo)) b.BillNo = editingBillNo;
        var existing = bookings.FirstOrDefault(x => x.BillNo == b.BillNo);
        if (existing != null) bookings.Remove(existing);
        bookings.Insert(0, b);
        lastSavedBooking = b;
        GenerateBarcodeImage(b);
        SaveBookings(); RefreshGrid(); RefreshDueGrid(); RefreshProfitReport(); RefreshDashboard();
        MessageBox.Show($"Bill {b.BillNo} save ho gaya. Ab Customer Bill aur 4x6 Shipping Label ke print dialogs khulenge.", "Booking Saved");
        ClearForm();
        // Start the requested bill + label print flow immediately after a successful save.
        PrintBothBookingAndLabel();
    }

    void GenerateBarcodeImage(Booking b)
    {
        string barcodeValue = string.IsNullOrWhiteSpace(b.Awb) ? b.BillNo : b.Awb.Trim();
        try
        {
            var writer = new BarcodeWriterPixelData
            {
                Format = BarcodeFormat.CODE_128,
                Options = new EncodingOptions { Width = 640, Height = 160, Margin = 8, PureBarcode = true }
            };
            var pixels = writer.Write(barcodeValue);
            using var bitmap = new Bitmap(pixels.Width, pixels.Height, PixelFormat.Format32bppRgb);
            var rect = new Rectangle(0, 0, bitmap.Width, bitmap.Height);
            var data = bitmap.LockBits(rect, ImageLockMode.WriteOnly, PixelFormat.Format32bppRgb);
            try { Marshal.Copy(pixels.Pixels, 0, data.Scan0, pixels.Pixels.Length); }
            finally { bitmap.UnlockBits(data); }
            var barcodeDir = Path.Combine(dataDir, "Barcodes");
            Directory.CreateDirectory(barcodeDir);
            bitmap.Save(Path.Combine(barcodeDir, b.BillNo + ".png"), ImageFormat.Png);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Booking save ho gayi, lekin barcode image generate nahi hui: " + ex.Message, "Barcode Warning");
        }
    }

    void ClearForm()
    {
        editingBillNo = null;
        foreach (var kv in inputs) if (kv.Key != "Company" && kv.Key != "Service") kv.Value.Text = "";
        if (inputs.TryGetValue("BillNo", out var billControl)) billControl.Enabled = true;
        ((ComboBox)inputs["Company"]).SelectedIndex = 0; ((ComboBox)inputs["Service"]).SelectedIndex = 0;
        SetInput("Date", DateTime.Today.ToString("yyyy-MM-dd")); SetInput("BillNo", NextBillNo()); SetInput("AmountReceived", "0");
    }

    string NextBillNo()
    {
        int max = bookings.Select(b => { var s = b.BillNo.Replace("AL-", ""); return int.TryParse(s, out int n) ? n : 0; }).DefaultIfEmpty(0).Max();
        return "AL-" + (max + 1).ToString("D5");
    }

    void LoadBookings()
    {
        try { bookings.Clear(); if (File.Exists(DataFile)) { var list = JsonSerializer.Deserialize<List<Booking>>(File.ReadAllText(DataFile)) ?? new(); foreach (var b in list.OrderByDescending(x => x.Date)) bookings.Add(b); } }
        catch (Exception ex) { MessageBox.Show("Data load nahi hua: " + ex.Message); }
    }

    void SaveBookings()
    {
        Directory.CreateDirectory(dataDir);
        WriteDataFileSafely(DataFile, JsonSerializer.Serialize(bookings.ToList(), new JsonSerializerOptions { WriteIndented = true }));
    }

    void LoadManualDues()
    {
        try { manualDues.Clear(); if (File.Exists(DueFile)) { var list = JsonSerializer.Deserialize<List<CustomerDue>>(File.ReadAllText(DueFile)) ?? new(); foreach (var d in list) manualDues.Add(d); } }
        catch (Exception ex) { MessageBox.Show("Customer due data load nahi hua: " + ex.Message); }
    }

    void SaveManualDues()
    {
        Directory.CreateDirectory(dataDir);
        WriteDataFileSafely(DueFile, JsonSerializer.Serialize(manualDues.ToList(), new JsonSerializerOptions { WriteIndented = true }));
    }

    void LoadExpenses()
    {
        try { expenses.Clear(); if (File.Exists(ExpenseFile)) { var list = JsonSerializer.Deserialize<List<ShopExpense>>(File.ReadAllText(ExpenseFile)) ?? new(); foreach (var e in list.OrderByDescending(x => x.Date)) expenses.Add(e); } }
        catch (Exception ex) { MessageBox.Show("Expense data load nahi hua: " + ex.Message); }
    }

    void SaveExpenses()
    {
        Directory.CreateDirectory(dataDir);
        WriteDataFileSafely(ExpenseFile, JsonSerializer.Serialize(expenses.ToList(), new JsonSerializerOptions { WriteIndented = true }));
    }

    void RefreshGrid()
    {
        var q = search.Text.Trim();
        var filtered = bookings.Where(b => string.Join(" ", b.BillNo,b.Awb,b.Sender,b.Receiver,b.Company).Contains(q, StringComparison.OrdinalIgnoreCase)).ToList();
        grid.DataSource = new BindingList<Booking>(filtered);
    }

    void RefreshExpenseGrid() => expenseGrid.DataSource = new BindingList<ShopExpense>(expenses.ToList());

    void BuildCustomerDue(TabPage page)
    {
        var p = new Panel { Dock = DockStyle.Fill, Padding = new Padding(16), AutoScroll = true }; page.Controls.Add(p);
        p.Controls.Add(new Label { Text = "Customer Due / ग्राहक का बकाया", Font = new Font("Segoe UI", 17, FontStyle.Bold), ForeColor = Color.FromArgb(18,61,112), AutoSize = true, Location = new Point(18, 14) });
        p.Controls.Add(new Label { Text = "Manual Due Entry — पुराना या अलग से बकाया दर्ज करें", Location = new Point(20, 58), AutoSize = true, Font = new Font("Segoe UI", 10, FontStyle.Bold) });
        void field(string label, Control c, int x, int width) { p.Controls.Add(new Label { Text = label, Location = new Point(x, 88), AutoSize = true }); c.SetBounds(x, 111, width, 27); p.Controls.Add(c); }
        field("Customer Name", dueCustomer, 20, 190); field("Mobile", dueMobile, 225, 140); field("Details / Reason", dueDetails, 380, 260); field("Total Due ₹", dueTotal, 655, 130);
        var add = new Button { Text = "Add Customer Due", Location = new Point(805, 108), Width = 165, Height = 34, BackColor = Color.FromArgb(18,61,112), ForeColor = Color.White };
        add.Click += (_, _) => {
            if (string.IsNullOrWhiteSpace(dueCustomer.Text) || !decimal.TryParse(dueTotal.Text.Trim(), out var amount) || amount <= 0) { MessageBox.Show("Customer name aur sahi Due Amount bharein."); return; }
            manualDues.Insert(0, new CustomerDue { Customer = dueCustomer.Text.Trim(), Mobile = dueMobile.Text.Trim(), Details = dueDetails.Text.Trim(), TotalAmount = amount, PaidAmount = 0 });
            SaveManualDues(); RefreshDueGrid(); dueCustomer.Clear(); dueMobile.Clear(); dueDetails.Clear(); dueTotal.Clear();
        }; p.Controls.Add(add);
        dueGrid.SetBounds(20, 165, 1080, 470); dueGrid.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
        dueGrid.ReadOnly = true; dueGrid.AllowUserToAddRows = false; dueGrid.AutoGenerateColumns = false; dueGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect; dueGrid.MultiSelect = false;
        dueGrid.DefaultCellStyle.WrapMode = DataGridViewTriState.True; dueGrid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        dueGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Type", DataPropertyName = "Source", Width = 100 });
        dueGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Customer", DataPropertyName = "Customer", Width = 160 });
        dueGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Mobile", DataPropertyName = "Mobile", Width = 115 });
        dueGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Date", DataPropertyName = "Date", Width = 100 });
        dueGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Bill / Details", DataPropertyName = "Details", Width = 220 });
        dueGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Total ₹", DataPropertyName = "Total", Width = 100 });
        dueGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Received ₹", DataPropertyName = "Received", Width = 100 });
        dueGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Remaining Due ₹", DataPropertyName = "Due", Width = 130 });
        p.Controls.Add(dueGrid);
        var pay = new Button { Text = "Record Payment Received", Location = new Point(20, 650), Width = 210, Height = 40, Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
        pay.Click += (_, _) => RecordDuePayment(); p.Controls.Add(pay);
        var refresh = new Button { Text = "Refresh Due List", Location = new Point(245, 650), Width = 150, Height = 40, Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
        refresh.Click += (_, _) => RefreshDueGrid(); p.Controls.Add(refresh);
        RefreshDueGrid();
    }

    void RefreshDueGrid()
    {
        var rows = new List<DueRow>();
        foreach (var b in bookings.Where(x => x.DueAmount > 0)) rows.Add(new DueRow { Source = "Booking", Key = b.BillNo, Customer = b.Sender, Mobile = b.SenderMobile, Date = b.Date, Details = "Bill " + b.BillNo + " / AWB " + b.Awb, Total = b.Amount, Received = b.AmountReceived ?? b.Amount, Due = b.DueAmount });
        foreach (var d in manualDues.Where(x => x.DueAmount > 0)) rows.Add(new DueRow { Source = "Manual", Key = d.Id, Customer = d.Customer, Mobile = d.Mobile, Date = d.Date, Details = d.Details, Total = d.TotalAmount, Received = d.PaidAmount, Due = d.DueAmount });
        dueGrid.DataSource = new BindingList<DueRow>(rows.OrderByDescending(x => x.Date).ToList());
    }

    void RecordDuePayment()
    {
        if (dueGrid.CurrentRow?.DataBoundItem is not DueRow row) { MessageBox.Show("Pehle due list mein ek customer select karein."); return; }
        var amount = PromptPaymentAmount(row.Due);
        if (amount == null) return;
        if (amount <= 0 || amount > row.Due) { MessageBox.Show("Payment amount 0 se zyada aur baaki due se kam ya barabar hona chahiye."); return; }
        if (row.Source == "Booking")
        {
            var b = bookings.FirstOrDefault(x => x.BillNo == row.Key);
            if (b != null) b.AmountReceived = (b.AmountReceived ?? b.Amount) + amount.Value;
            SaveBookings(); RefreshGrid();
        }
        else
        {
            var d = manualDues.FirstOrDefault(x => x.Id == row.Key);
            if (d != null) d.PaidAmount += amount.Value;
            SaveManualDues();
        }
        RefreshDueGrid(); RefreshDashboard();
        MessageBox.Show("Payment entry save ho gayi. Remaining due update ho gaya.");
    }

    decimal? PromptPaymentAmount(decimal maximum)
    {
        using var dialog = new Form { Text = "Payment Received", Width = 360, Height = 170, StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false };
        dialog.Controls.Add(new Label { Text = "Kitna paisa mila? (Maximum ₹" + maximum.ToString("N2") + ")", Left = 18, Top = 18, Width = 310 });
        var input = new TextBox { Left = 18, Top = 48, Width = 305 }; dialog.Controls.Add(input);
        var ok = new Button { Text = "Save Payment", Left = 118, Top = 82, Width = 105, DialogResult = DialogResult.OK }; dialog.Controls.Add(ok);
        var cancel = new Button { Text = "Cancel", Left = 232, Top = 82, Width = 90, DialogResult = DialogResult.Cancel }; dialog.Controls.Add(cancel);
        dialog.AcceptButton = ok; dialog.CancelButton = cancel;
        if (dialog.ShowDialog(this) != DialogResult.OK) return null;
        return decimal.TryParse(input.Text.Trim(), out var value) ? value : 0;
    }

    void EditSelected()
    {
        if (grid.CurrentRow?.DataBoundItem is not Booking b)
        { MessageBox.Show("Pehle Booking History mein se ek booking select karein."); return; }
        editingBillNo = b.BillNo;
        SetInput("BillNo", b.BillNo); SetInput("Date", b.Date); SetInput("Company", b.Company); SetInput("Awb", b.Awb);
        SetInput("Sender", b.Sender); SetInput("SenderMobile", b.SenderMobile); SetInput("SenderAddress", b.SenderAddress);
        SetInput("Receiver", b.Receiver); SetInput("ReceiverMobile", b.ReceiverMobile); SetInput("ReceiverAddress", b.ReceiverAddress);
        SetInput("Destination", b.Destination); SetInput("Weight", b.Weight); SetInput("Service", b.Service);
        SetInput("Amount", b.Amount.ToString("0.##")); SetInput("AmountReceived", (b.AmountReceived ?? b.Amount).ToString("0.##")); SetInput("CourierCost", b.CourierCost.ToString("0.##")); SetInput("Remarks", b.Remarks);
        if (inputs.TryGetValue("BillNo", out var billControl)) billControl.Enabled = false;
        if (appTabs != null && bookingEntryPage != null) appTabs.SelectedTab = bookingEntryPage;
        MessageBox.Show("Booking details New Booking tab mein khul gayi hain. Badlav karke Save Booking dabayein. Bill No. same rahega.", "Edit Booking");
    }

    void DeleteSelected()
    {
        if (grid.CurrentRow?.DataBoundItem is not Booking b) return;
        if (MessageBox.Show($"Bill {b.BillNo} delete karein?", "Confirm", MessageBoxButtons.YesNo) != DialogResult.Yes) return;
        bookings.Remove(b); SaveBookings(); RefreshGrid(); RefreshDueGrid(); RefreshProfitReport(); RefreshDashboard();
    }

    void WriteDataFileSafely(string path, string content)
    {
        Directory.CreateDirectory(dataDir);
        string tempPath = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(tempPath, content);
            File.Move(tempPath, path, true);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
    }

    void LoadSettings()
    {
        try
        {
            if (File.Exists(SettingsFile))
                driveFolder = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(SettingsFile))?.GoogleDriveFolder ?? "";
        }
        catch { driveFolder = ""; }
    }

    void SaveSettings()
    {
        WriteDataFileSafely(SettingsFile, JsonSerializer.Serialize(new AppSettings { GoogleDriveFolder = driveFolder }, new JsonSerializerOptions { WriteIndented = true }));
    }

    void ConfigureDriveFolder()
    {
        using var picker = new FolderBrowserDialog
        {
            Description = "Google Drive for desktop ke andar apna Abhishek Logistics backup folder chunein. Agar Google Drive nahi dikh raha, pehle Google Drive for desktop install karke sign in karein.",
            UseDescriptionForTitle = true,
            ShowNewFolderButton = true
        };
        if (!string.IsNullOrWhiteSpace(driveFolder) && Directory.Exists(driveFolder))
            picker.SelectedPath = driveFolder;
        if (picker.ShowDialog(this) != DialogResult.OK) return;
        driveFolder = picker.SelectedPath;
        SaveSettings();
        MessageBox.Show("Google Drive backup folder set ho gaya. Ab Backup Now dabakar turant backup le sakte hain. Software band karne par bhi automatic backup hoga, jab Drive folder available hoga.", "Google Drive Setup");
    }

    void BackupToGoogleDrive(bool showMessage)
    {
        if (string.IsNullOrWhiteSpace(driveFolder) || !Directory.Exists(driveFolder))
        {
            if (showMessage)
                MessageBox.Show("Pehle Dashboard par 'Google Drive Folder Set Karein' dabakar Google Drive ka folder select karein. Iske liye Google Drive for desktop install aur sign in hona chahiye.", "Google Drive Setup");
            return;
        }

        try
        {
            SaveBookings();
            SaveExpenses();
            var backup = new
            {
                BackupDate = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                Bookings = bookings.ToList(),
                Expenses = expenses.ToList(),
                ManualDues = manualDues.ToList()
            };
            var json = JsonSerializer.Serialize(backup, new JsonSerializerOptions { WriteIndented = true });
            var latestPath = Path.Combine(driveFolder, "AbhishekLogistics_Latest_Backup.json");
            var datedPath = Path.Combine(driveFolder, "AbhishekLogistics_Backup_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".json");
            File.WriteAllText(latestPath, json);
            File.WriteAllText(datedPath, json);
            if (showMessage)
                MessageBox.Show("Aapka booking aur expense data Google Drive folder mein backup ho gaya.\r\n\r\n" + latestPath, "Backup Successful");
        }
        catch (Exception ex)
        {
            if (showMessage)
                MessageBox.Show("Google Drive backup nahi ho paya. Internet/Drive sync aur folder access check karein.\r\n\r\n" + ex.Message, "Backup Error");
        }
    }

    void AutomaticDriveBackup()
    {
        if (!string.IsNullOrWhiteSpace(driveFolder) && Directory.Exists(driveFolder))
            BackupToGoogleDrive(false);
    }

    void ExportBackup()
    {
        using var s = new SaveFileDialog { Filter = "JSON Backup|*.json", FileName = "AbhishekLogistics_Backup.json" };
        if (s.ShowDialog() == DialogResult.OK)
        {
            var backup = new { Bookings = bookings.ToList(), Expenses = expenses.ToList(), ManualDues = manualDues.ToList() };
            File.WriteAllText(s.FileName, JsonSerializer.Serialize(backup, new JsonSerializerOptions { WriteIndented = true }));
            MessageBox.Show("Booking aur expense backup export ho gaya.");
        }
    }

    void ImportBackup()
    {
        using var o = new OpenFileDialog { Filter = "JSON Backup|*.json" };
        if (o.ShowDialog() != DialogResult.OK) return;
        if (MessageBox.Show(
            "Import karne par current booking, expense aur manual due data replace ho sakta hai.\r\n\r\nPehle Export Backup lein. Kya aapne backup le liya hai aur phir bhi continue karna chahte hain?",
            "Confirm Backup Restore", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
        try
        {
            using var doc = JsonDocument.Parse(File.ReadAllText(o.FileName));
            if (doc.RootElement.ValueKind == JsonValueKind.Array)
            {
                var oldList = JsonSerializer.Deserialize<List<Booking>>(File.ReadAllText(o.FileName)) ?? new();
                bookings.Clear(); foreach (var b in oldList) bookings.Add(b);
            }
            else
            {
                var root = doc.RootElement;
                var bList = root.TryGetProperty("Bookings", out var be) ? be.Deserialize<List<Booking>>() ?? new() : new();
                var eList = root.TryGetProperty("Expenses", out var ee) ? ee.Deserialize<List<ShopExpense>>() ?? new() : new();
                bookings.Clear(); foreach (var b in bList) bookings.Add(b);
                expenses.Clear(); foreach (var e in eList) expenses.Add(e);
                manualDues.Clear(); if (root.TryGetProperty("ManualDues", out var de)) { var dList = de.Deserialize<List<CustomerDue>>() ?? new(); foreach (var d in dList) manualDues.Add(d); }
            }
            SaveBookings(); SaveExpenses(); SaveManualDues(); RefreshGrid(); RefreshExpenseGrid(); RefreshDueGrid(); RefreshProfitReport(); RefreshDashboard();
            MessageBox.Show("Backup restore ho gaya.");
        }
        catch (Exception ex) { MessageBox.Show("Backup import nahi hua: " + ex.Message); }
    }

    string CreatePdfAndOpenInChrome(PrintDocument document, string fileName)
    {
        string previewDir = Path.Combine(dataDir, "PrintPreview");
        Directory.CreateDirectory(previewDir);
        string safeName = string.Concat(Path.GetFileNameWithoutExtension(fileName).Select(c =>
            Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));
        string pdfPath = Path.Combine(previewDir, safeName + "-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + ".pdf");

        string? chromePath = new[]
        {
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Google", "Chrome", "Application", "chrome.exe"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Google", "Chrome", "Application", "chrome.exe"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Google", "Chrome", "Application", "chrome.exe")
        }.FirstOrDefault(File.Exists);
        if (chromePath == null)
            throw new FileNotFoundException("Google Chrome nahi mila. Chrome install karke dobara try karein.");

        var originalPrinter = document.PrinterSettings;
        var originalController = document.PrintController;
        try
        {
            var pdfPrinter = new PrinterSettings
            {
                PrinterName = "Microsoft Print to PDF",
                PrintToFile = true,
                PrintFileName = pdfPath
            };
            if (!pdfPrinter.IsValid)
                throw new InvalidOperationException("Windows mein Microsoft Print to PDF available nahi hai. Windows Printers mein ise enable karein.");

            document.PrinterSettings = pdfPrinter;
            document.PrintController = new StandardPrintController();
            document.Print();
        }
        finally
        {
            document.PrinterSettings = originalPrinter;
            document.PrintController = originalController;
        }

        // The PDF printer can finish writing just after Print() returns.
        var deadline = DateTime.UtcNow.AddSeconds(15);
        while (DateTime.UtcNow < deadline)
        {
            if (File.Exists(pdfPath) && new FileInfo(pdfPath).Length > 0)
                break;
            Thread.Sleep(200);
        }
        if (!File.Exists(pdfPath) || new FileInfo(pdfPath).Length == 0)
            throw new IOException("PDF file create nahi hui. Microsoft Print to PDF printer check karein.");

        Process.Start(new ProcessStartInfo
        {
            FileName = chromePath,
            Arguments = "--new-window \"" + pdfPath + "\"",
            UseShellExecute = false
        });
        return pdfPath;
    }

    void PreviewBooking(Booking b)
    {
        try
        {
            printBooking = b;
            printDoc.DocumentName = "Abhishek Logistics - " + b.BillNo;
            printDoc.DefaultPageSettings.PaperSize = new PaperSize("4 x 6 inch", 400, 600);
            printDoc.DefaultPageSettings.Landscape = false;
            printDoc.DefaultPageSettings.Margins = new Margins(10, 10, 10, 10);
            CreatePdfAndOpenInChrome(printDoc, "Bill-" + b.BillNo);
        }
        catch (Exception ex) { MessageBox.Show("Chrome mein bill preview nahi khul paya. " + ex.Message, "Preview Error"); }
    }

    void PrintBothBookingAndLabel()
    {
        var b = lastSavedBooking;
        if (b == null)
        {
            MessageBox.Show("Pehle New Booking bhar kar Save Booking karein. Uske baad dono print honge.", "Booking Not Saved");
            return;
        }
        if (string.IsNullOrWhiteSpace(b.Awb))
        {
            MessageBox.Show("Shipping Label ke liye AWB / Tracking Number zaroori hai. Booking edit karke AWB bharein.", "AWB Required");
            return;
        }

        var choice = MessageBox.Show(
            "YES = A4 Portrait par ek hi page mein Bill LEFT aur Shipping Label RIGHT side-by-side (har box 3.89 x 5.60 inch).\r\n\r\nNO = dono alag-alag 4x6 inch paper par.\r\n\r\nCANCEL = print band karein.",
            "Print Both - Paper Size",
            MessageBoxButtons.YesNoCancel,
            MessageBoxIcon.Question);
        if (choice == DialogResult.Cancel) return;

        try
        {
            printBooking = b;
            if (choice == DialogResult.Yes)
            {
                combinedPrintDoc.DocumentName = "A4 Side by Side Bill + Label - " + b.BillNo;
                combinedPrintDoc.DefaultPageSettings.PaperSize = new PaperSize("A4", 827, 1169);
                combinedPrintDoc.DefaultPageSettings.Landscape = false;
                combinedPrintDoc.DefaultPageSettings.Margins = new Margins(18, 18, 18, 18);
                CreatePdfAndOpenInChrome(combinedPrintDoc, "A4-Bill-Shipping-Label-" + b.BillNo);
            }
            else
            {
                printDoc.DocumentName = "4x6 Customer Bill - " + b.BillNo;
                printDoc.DefaultPageSettings.PaperSize = new PaperSize("4 x 6 inch", 400, 600);
                printDoc.DefaultPageSettings.Landscape = false;
                printDoc.DefaultPageSettings.Margins = new Margins(10, 10, 10, 10);
                CreatePdfAndOpenInChrome(printDoc, "4x6-Bill-" + b.BillNo);

                labelPrintDoc.DocumentName = "4x6 Shipping Label - " + b.Awb;
                labelPrintDoc.DefaultPageSettings.PaperSize = new PaperSize("4 x 6 inch", 400, 600);
                labelPrintDoc.DefaultPageSettings.Landscape = false;
                labelPrintDoc.DefaultPageSettings.Margins = new Margins(10, 10, 10, 10);
                CreatePdfAndOpenInChrome(labelPrintDoc, "4x6-Shipping-Label-" + b.Awb);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show("Print nahi ho paya. Printer aur paper size settings check karein.\r\n\r\n" + ex.Message, "Print Error");
        }
    }

    void CombinedSideBySide_PrintPage(object? sender, PrintPageEventArgs e)
    {
        var b = printBooking;
        if (b == null) { e.HasMorePages = false; return; }
        var g = e.Graphics!;
        float x = e.MarginBounds.Left, y = e.MarginBounds.Top;
        float totalW = e.MarginBounds.Width;
        // Each print panel is designed for 3.89 x 5.60 inches on A4 portrait.
        float h = Math.Min(560f, e.MarginBounds.Height);
        float gap = 13f, panelW = (totalW - gap) / 2f;
        float left = x, right = x + panelW + gap;
        using var blue = new SolidBrush(Color.FromArgb(18, 61, 112));
        using var black = new SolidBrush(Color.Black);
        using var pen = new Pen(Color.Black, 1.1f);
        using var heading = new Font("Arial", 13, FontStyle.Bold);
        using var bold = new Font("Arial", 8.5f, FontStyle.Bold);
        using var normal = new Font("Arial", 8);
        using var small = new Font("Arial", 7);
        using var wrap = new StringFormat { Trimming = StringTrimming.EllipsisWord, FormatFlags = StringFormatFlags.LineLimit };

        // LEFT PANEL: Customer Bill
        g.DrawRectangle(pen, left, y, panelW, h);
        DrawBookingLogos(g, b, left + 8, y + 8, 155, 42);
        DrawCellText(g, "CUSTOMER BILL", heading, blue, left + 170, y + 8, panelW - 178, 22, wrap);
        DrawCellText(g, "Bill No.: " + b.BillNo + "    Date: " + b.Date, normal, black, left + 170, y + 32, panelW - 178, 18, wrap);
        g.DrawLine(pen, left + 8, y + 58, left + panelW - 8, y + 58);

        float boxY = y + 68, boxGap = 8, boxW = (panelW - 24 - boxGap) / 2f;
        DrawBox(g, left + 8, boxY, boxW, 160, "SENDER / FROM",
            new[] { ("Name", b.Sender), ("Mobile", b.SenderMobile), ("Address", b.SenderAddress) }, bold, normal, pen, blue);
        DrawBox(g, left + 16 + boxW, boxY, boxW, 160, "RECEIVER / TO",
            new[] { ("Name", b.Receiver), ("Mobile", b.ReceiverMobile), ("Address", b.ReceiverAddress) }, bold, normal, pen, blue);

        float ly = boxY + 172;
        DrawCellText(g, "COURIER: " + b.Company + "    SERVICE: " + b.Service, bold, black, left + 8, ly, panelW - 16, 20, wrap);
        DrawCellText(g, "DESTINATION: " + b.Destination + "    WEIGHT: " + b.Weight + " Kg", normal, black, left + 8, ly + 22, panelW - 16, 20, wrap);
        DrawCellText(g, "AWB / TRACKING NUMBER", bold, blue, left + 8, ly + 48, panelW - 16, 18, wrap);
        DrawCellText(g, b.Awb, heading, black, left + 8, ly + 68, panelW - 16, 25, wrap);
        DrawBarcode(g, b.Awb, left + 8, ly + 97, panelW - 16, 48);
        DrawCellText(g, "TOTAL: ₹" + b.Amount.ToString("0.00") + "    RECEIVED: ₹" +
            (b.AmountReceived ?? b.Amount).ToString("0.00") + "    DUE: ₹" + b.DueAmount.ToString("0.00"),
            bold, black, left + 8, ly + 153, panelW - 16, 34, wrap);
        DrawCellText(g, "Customer copy - Thank you. Keep this receipt for reference.",
            small, black, left + 8, y + h - 28, panelW - 16, 18, wrap);

        // RIGHT PANEL: Shipping Label
        g.DrawRectangle(pen, right, y, panelW, h);
        DrawBookingLogos(g, b, right + 8, y + 8, 155, 42);
        DrawCellText(g, b.Company.ToUpperInvariant() + " SHIPPING LABEL", heading, blue,
            right + 170, y + 10, panelW - 178, 32, wrap);
        g.DrawLine(pen, right + 8, y + 58, right + panelW - 8, y + 58);
        DrawCellText(g, "AWB / TRACKING NUMBER", bold, blue, right + 10, y + 68, panelW - 20, 18, wrap);
        DrawCellText(g, b.Awb, heading, black, right + 10, y + 89, panelW - 20, 26, wrap);
        DrawBarcode(g, b.Awb, right + 10, y + 119, panelW - 20, 58);
        DrawCellText(g, b.Awb, bold, black, right + 10, y + 180, panelW - 20, 18, wrap);
        g.DrawLine(pen, right + 8, y + 195, right + panelW - 8, y + 195);
        DrawCellText(g, "SHIP TO / RECEIVER", bold, blue, right + 10, y + 203, panelW - 20, 18, wrap);
        DrawCellText(g, b.Receiver, heading, black, right + 10, y + 223, panelW - 20, 25, wrap);
        DrawCellText(g, "Mobile: " + b.ReceiverMobile, bold, black, right + 10, y + 250, panelW - 20, 18, wrap);
        DrawCellText(g, b.ReceiverAddress, normal, black, right + 10, y + 271, panelW - 20, 58, wrap);
        g.DrawLine(pen, right + 8, y + 336, right + panelW - 8, y + 336);
        DrawCellText(g, "SHIP FROM / SENDER", bold, blue, right + 10, y + 343, panelW - 20, 18, wrap);
        DrawCellText(g, b.Sender + "  |  " + b.SenderMobile, normal, black, right + 10, y + 364, panelW - 20, 27, wrap);
        DrawCellText(g, b.SenderAddress, normal, black, right + 10, y + 394, panelW - 20, 56, wrap);
        DrawCellText(g, "DESTINATION: " + b.Destination, bold, black, right + 10, y + 455, panelW - 20, 20, wrap);
        DrawCellText(g, "WEIGHT: " + b.Weight + " Kg    SERVICE: " + b.Service, bold, black, right + 10, y + 478, panelW - 20, 20, wrap);
        DrawCellText(g, "BOOKING DATE: " + b.Date + "    REF: " + b.BillNo, small, black, right + 10, y + 501, panelW - 20, 18, wrap);
        if (!string.IsNullOrWhiteSpace(b.Remarks))
            DrawCellText(g, "REMARKS: " + b.Remarks, small, black, right + 10, y + 522, panelW - 20, 22, wrap);
        DrawCellText(g, "HANDLE WITH CARE  |  ABHISHEK LOGISTICS", bold, blue,
            right + 10, y + h - 28, panelW - 20, 18, wrap);
        e.HasMorePages = false;
    }

    void ShippingLabel_PrintPage(object? sender, PrintPageEventArgs e)
    {
        var b = lastSavedBooking;
        if (b == null) { e.HasMorePages = false; return; }
        var g = e.Graphics!;
        float x = e.MarginBounds.Left, y = e.MarginBounds.Top, w = e.MarginBounds.Width;
        using var blue = new SolidBrush(Color.FromArgb(18, 61, 112));
        using var black = new SolidBrush(Color.Black);
        using var pen = new Pen(Color.Black, 1.2f);
        using var heading = new Font("Arial", 15, FontStyle.Bold);
        using var bold = new Font("Arial", 9, FontStyle.Bold);
        using var normal = new Font("Arial", 8.5f);
        using var small = new Font("Arial", 7);
        using var wrap = new StringFormat { Trimming = StringTrimming.EllipsisWord, FormatFlags = StringFormatFlags.LineLimit };

        g.DrawRectangle(pen, x, y, w, e.MarginBounds.Height);
        DrawBookingLogos(g, b, x + 8, y + 7, w - 16, 46);
        DrawCellText(g, b.Company.ToUpperInvariant() + "  |  COURIER SHIPPING LABEL", bold, black, x + 8, y + 55, w - 16, 18, wrap);
        g.DrawLine(pen, x + 7, y + 78, x + w - 7, y + 78);

        DrawCellText(g, "AWB / TRACKING NUMBER", bold, blue, x + 8, y + 85, w - 16, 17, wrap);
        DrawCellText(g, b.Awb, heading, black, x + 8, y + 104, w - 16, 27, wrap);
        DrawBarcode(g, b.Awb, x + 8, y + 135, w - 16, 54);
        DrawCellText(g, b.Awb, bold, black, x + 8, y + 191, w - 16, 17, wrap);
        g.DrawLine(pen, x + 7, y + 214, x + w - 7, y + 214);

        DrawCellText(g, "SHIP TO / RECEIVER", bold, blue, x + 8, y + 221, w - 16, 18, wrap);
        DrawCellText(g, b.Receiver, heading, black, x + 8, y + 242, w - 16, 28, wrap);
        // Keep mobile and address in separate rows so neither overwrites the other.
        DrawCellText(g, "Mobile: " + b.ReceiverMobile, bold, black, x + 8, y + 275, w - 16, 18, wrap);
        DrawCellText(g, b.ReceiverAddress, normal, black, x + 8, y + 296, w - 16, 62, wrap);
        g.DrawLine(pen, x + 7, y + 365, x + w - 7, y + 365);

        // Sender heading, sender name/mobile and address each get their own space.
        DrawCellText(g, "SHIP FROM / SENDER", bold, blue, x + 8, y + 373, w - 16, 18, wrap);
        DrawCellText(g, b.Sender + "  |  " + b.SenderMobile, normal, black, x + 8, y + 394, w - 16, 25, wrap);
        DrawCellText(g, b.SenderAddress, small, black, x + 8, y + 422, w - 16, 35, wrap);
        g.DrawLine(pen, x + 7, y + 460, x + w - 7, y + 460);

        DrawCellText(g, "DESTINATION: " + b.Destination, bold, black, x + 8, y + 467, w - 16, 20, wrap);
        DrawCellText(g, "WEIGHT: " + b.Weight + " KG     SERVICE: " + b.Service, bold, black, x + 8, y + 489, w - 16, 20, wrap);
        DrawCellText(g, "BOOKING DATE: " + b.Date + "     REF: " + b.BillNo, small, black, x + 8, y + 510, w - 16, 18, wrap);
        if (!string.IsNullOrWhiteSpace(b.Remarks))
            DrawCellText(g, "REMARKS: " + b.Remarks, small, black, x + 8, y + 530, w - 16, 24, wrap);
        DrawCellText(g, "HANDLE WITH CARE  |  ABHISHEK LOGISTICS", bold, blue, x + 8, y + e.MarginBounds.Height - 28, w - 16, 18, wrap);
        e.HasMorePages = false;
    }

    void PrintBooking(Booking b)
    {
        try
        {
            printBooking = b;
            printDoc.DocumentName = "4x6 Customer Bill - " + b.BillNo;
            printDoc.DefaultPageSettings.PaperSize = new PaperSize("4 x 6 inch", 400, 600);
            printDoc.DefaultPageSettings.Landscape = false;
            printDoc.DefaultPageSettings.Margins = new Margins(10, 10, 10, 10);
            CreatePdfAndOpenInChrome(printDoc, "Bill-" + b.BillNo);
        }
        catch (Exception ex)
        {
            MessageBox.Show("Chrome mein bill preview nahi khul paya. " + ex.Message, "Print Preview Error");
        }
    }

    void PrintTwoBookingsA4()
    {
        var selected = grid.SelectedRows.Cast<DataGridViewRow>()
            .Select(r => r.DataBoundItem as Booking)
            .Where(b => b != null).Cast<Booking>().ToList();
        if (selected.Count != 2)
        {
            MessageBox.Show("A4 par print karne ke liye Ctrl daba kar bilkul 2 bookings select karein.", "Select 2 Bookings");
            return;
        }
        try
        {
            printBookings = selected;
            printTwoPerPage = true;
            printDoc.DocumentName = "Abhishek Logistics - Two Booking A4";
            printDoc.DefaultPageSettings.PaperSize = new PaperSize("A4", 827, 1169);
            printDoc.DefaultPageSettings.Landscape = false;
            CreatePdfAndOpenInChrome(printDoc, "Two-Bookings-A4");
        }
        catch (Exception ex)
        {
            MessageBox.Show("2 booking print nahi ho payi. " + ex.Message, "Print Error");
        }
        finally
        {
            printTwoPerPage = false;
            printBookings.Clear();
        }
    }

    void SaveBookingPdf(Booking b)
    {
        try
        {
            printBooking = b;
            using var save = new SaveFileDialog { Filter = "PDF File|*.pdf", FileName = (string.IsNullOrWhiteSpace(b.BillNo) ? "Courier-Bill" : b.BillNo) + ".pdf", Title = "Bill ko PDF mein save karein" };
            if (save.ShowDialog(this) != DialogResult.OK) return;
            var originalSettings = printDoc.PrinterSettings;
            try
            {
                var pdfSettings = new PrinterSettings { PrinterName = "Microsoft Print to PDF", PrintToFile = true, PrintFileName = save.FileName };
                if (!pdfSettings.IsValid)
                {
                    MessageBox.Show("Windows mein Microsoft Print to PDF printer nahi mila. Windows Settings > Printers mein ise enable karein.", "PDF Printer Missing");
                    return;
                }
                printDoc.PrinterSettings = pdfSettings;
                printDoc.DocumentName = "Abhishek Logistics - " + b.BillNo;
                printDoc.Print();
                MessageBox.Show("PDF save karne ka command bhej diya gaya hai. File check karein:\r\n" + save.FileName, "Save PDF");
            }
            finally { printDoc.PrinterSettings = originalSettings; }
        }
        catch (Exception ex)
        {
            MessageBox.Show("PDF save nahi ho paya.\r\n" + ex.Message, "PDF Error");
        }
    }

    void PrintDoc_PrintPage(object? sender, PrintPageEventArgs e)
    {
        if (printTwoPerPage)
        {
            DrawTwoBookingA4(e);
            e.HasMorePages = false;
            return;
        }
        if (printBooking == null) return;
        var b = printBooking; var g = e.Graphics!;
        float x = e.MarginBounds.Left, y = e.MarginBounds.Top, w = e.MarginBounds.Width;
        using var blue = new SolidBrush(Color.FromArgb(18,61,112));
        using var black = new SolidBrush(Color.Black);
        using var border = new Pen(Color.Black, 1);
        using var titleFont = new Font("Arial", 19, FontStyle.Bold);
        using var bold = new Font("Arial", 9, FontStyle.Bold);
        using var normal = new Font("Arial", 9);
        using var small = new Font("Arial", 7.5f);
        using var wrap = new StringFormat { Trimming = StringTrimming.EllipsisWord, FormatFlags = StringFormatFlags.LineLimit };
        DrawBookingLogos(g, b, x, y, 205, 58);
        g.DrawString("Mobile: 7071919194", normal, black, x, y+58);
        DrawCellText(g,"COURIER RECEIPT",bold,blue,x+w-155,y+2,155,18,wrap);
        DrawCellText(g,"Bill No.: "+b.BillNo,normal,black,x+w-155,y+22,155,18,wrap);
        DrawCellText(g,"Date: "+b.Date,normal,black,x+w-155,y+40,155,18,wrap);
        y+=78; g.DrawLine(new Pen(Color.FromArgb(18,61,112),2),x,y,x+w,y); y+=12;
        DrawCellText(g,"BOOKING RECEIPT",bold,blue,x,y,w,18,wrap); y+=25;
        float boxW=(w-14)/2;
        DrawBox(g,x,y,boxW,142,"SENDER / FROM",new[]{("Name",b.Sender),("Mobile",b.SenderMobile),("Address",b.SenderAddress)},bold,normal,border,blue);
        DrawBox(g,x+boxW+14,y,boxW,142,"RECEIVER / TO",new[]{("Name",b.Receiver),("Mobile",b.ReceiverMobile),("Address",b.ReceiverAddress)},bold,normal,border,blue);
        y+=154;
        string[,] rows={{"Courier Company",b.Company,"Service",b.Service},{"AWB / Tracking No.",b.Awb,"Destination",b.Destination},{"Weight",b.Weight+" Kg","Total Amount","₹ "+b.Amount.ToString("0.00")},{"Amount Received","₹ "+(b.AmountReceived ?? b.Amount).ToString("0.00"),"Balance Due","₹ "+b.DueAmount.ToString("0.00")}};
        float[] heights={38,66,38,58}; float[] widths={.22f,.28f,.22f,.28f};
        string barcodeValue = string.IsNullOrWhiteSpace(b.Awb) ? b.BillNo : b.Awb.Trim();
        for(int r=0;r<4;r++){
            float rh=heights[r],c1=w*widths[0],c2=w*widths[1],c3=w*widths[2];
            g.DrawRectangle(border,x,y,w,rh); g.DrawLine(border,x+c1,y,x+c1,y+rh); g.DrawLine(border,x+c1+c2,y,x+c1+c2,y+rh); g.DrawLine(border,x+c1+c2+c3,y,x+c1+c2+c3,y+rh);
            DrawCellText(g,rows[r,0],bold,black,x+5,y+4,c1-10,rh-8,wrap);
            if(r==1){
                DrawCellText(g,rows[r,1],normal,black,x+c1+5,y+3,c2-10,20,wrap);
                DrawBarcode(g,barcodeValue,x+c1+5,y+25,c2-10,35);
            } else {
                DrawCellText(g,rows[r,1],normal,black,x+c1+5,y+4,c2-10,rh-8,wrap);
            }
            DrawCellText(g,rows[r,2],bold,black,x+c1+c2+5,y+4,c3-10,rh-8,wrap);
            DrawCellText(g,rows[r,3],normal,black,x+c1+c2+c3+5,y+4,w-c1-c2-c3-10,rh-8,wrap); y+=rh;
        }
        y+=20; DrawCellText(g,"Please keep this receipt for future reference. Tracking barcode is printed below the AWB number.",small,black,x,y,w,28,wrap);
        y+=35;
        y+=0; g.DrawString("Customer Signature",normal,black,x,y); g.DrawString("Authorized Signature",normal,black,x+w-145,y); g.DrawString("Abhishek Logistics",bold,black,x+w-145,y+18);
        e.HasMorePages=false;
    }

    void DrawTwoBookingA4(PrintPageEventArgs e)
    {
        var g = e.Graphics!;
        float x = e.MarginBounds.Left, y = e.MarginBounds.Top, w = e.MarginBounds.Width;
        float halfH = (e.MarginBounds.Height - 18) / 2f;
        using var blue = new SolidBrush(Color.FromArgb(18,61,112));
        using var black = new SolidBrush(Color.Black);
        using var pen = new Pen(Color.Black, 1);
        using var cutPen = new Pen(Color.Gray, 1) { DashPattern = new float[] { 4, 4 } };
        using var heading = new Font("Arial", 13, FontStyle.Bold);
        using var bold = new Font("Arial", 8, FontStyle.Bold);
        using var normal = new Font("Arial", 8);
        using var small = new Font("Arial", 7);
        using var big = new Font("Arial", 17, FontStyle.Bold);
        using var headerBack = new SolidBrush(Color.FromArgb(238,244,251));
        using var wrap = new StringFormat { Trimming = StringTrimming.EllipsisWord, FormatFlags = StringFormatFlags.LineLimit };

        DrawOneBookingHalf(g, printBookings[0], x, y, w, halfH, blue, black, pen, heading, bold, normal, small, big, headerBack, wrap);
        float cutY = y + halfH + 9;
        g.DrawLine(cutPen, x, cutY, x + w, cutY);
        DrawOneBookingHalf(g, printBookings[1], x, cutY + 9, w, halfH, blue, black, pen, heading, bold, normal, small, big, headerBack, wrap);
    }

    static void DrawOneBookingHalf(Graphics g, Booking b, float x, float y, float w, float h,
        Brush blue, Brush black, Pen pen, Font heading, Font bold, Font normal, Font small, Font big, Brush headerBack, StringFormat wrap)
    {
        g.DrawRectangle(pen, x, y, w, h);
        float pad = 9, gap = 10, colW = (w - 2 * pad - gap) / 2;
        float lx = x + pad, rx = lx + colW + gap, top = y + 7;
        // Keep every customer-bill element inside its own column.
        var leftState = g.Save();
        g.SetClip(new RectangleF(lx, top, colW, h - 14));
        g.DrawString("ABHISHEK LOGISTICS", heading, blue, lx, top);
        DrawCellText(g, "CUSTOMER BILL  |  " + b.Company, bold, black, lx, top + 23, colW, 16, wrap);
        DrawCellText(g, "Bill: " + b.BillNo + "     Date: " + b.Date, small, black, lx, top + 40, colW, 16, wrap);
        g.DrawLine(pen, lx, top + 58, lx + colW, top + 58);
        DrawCellText(g, "SENDER: " + b.Sender, bold, black, lx, top + 64, colW, 18, wrap);
        DrawCellText(g, b.SenderMobile + "  " + b.SenderAddress, small, black, lx, top + 83, colW, 43, wrap);
        DrawCellText(g, "RECEIVER: " + b.Receiver, bold, black, lx, top + 130, colW, 18, wrap);
        DrawCellText(g, b.ReceiverMobile + "  " + b.ReceiverAddress, small, black, lx, top + 149, colW, 55, wrap);
        g.DrawLine(pen, lx, top + 208, lx + colW, top + 208);
        DrawCellText(g, "AWB: " + b.Awb, bold, black, lx, top + 214, colW, 20, wrap);
        DrawCellText(g, "Destination: " + b.Destination, small, black, lx, top + 236, colW, 18, wrap);
        DrawCellText(g, "Weight: " + b.Weight + " Kg   Service: " + b.Service, small, black, lx, top + 255, colW, 22, wrap);
        DrawCellText(g, "Total: ₹" + b.Amount.ToString("0.00") + "   Received: ₹" + (b.AmountReceived ?? b.Amount).ToString("0.00"), bold, black, lx, top + 280, colW, 22, wrap);
        DrawCellText(g, "Balance Due: ₹" + b.DueAmount.ToString("0.00"), bold, black, lx, top + 304, colW, 20, wrap);
        DrawCellText(g, "Customer copy - Thank you", small, black, lx, top + 330, colW, 18, wrap);
        g.Restore(leftState);

        // Keep receiver details and the generated barcode inside the shipping-label border.
        var rightState = g.Save();
        g.SetClip(new RectangleF(rx, top, colW, h - 16));
        g.DrawRectangle(pen, rx, top, colW, h - 16);
        g.FillRectangle(headerBack, rx + 1, top + 1, colW - 2, 25);
        DrawCellText(g, "SHIPPING LABEL", bold, blue, rx + 7, top + 5, colW - 14, 17, wrap);
        DrawCellText(g, b.Company.ToUpperInvariant() + "  |  " + b.Service, bold, black, rx + 8, top + 34, colW - 16, 18, wrap);
        DrawCellText(g, "SHIP TO", bold, blue, rx + 8, top + 60, colW - 16, 18, wrap);
        DrawCellText(g, b.Receiver, heading, black, rx + 8, top + 82, colW - 16, 28, wrap);
        DrawCellText(g, b.ReceiverMobile, normal, black, rx + 8, top + 113, colW - 16, 18, wrap);
        DrawCellText(g, b.ReceiverAddress, normal, black, rx + 8, top + 135, colW - 16, 75, wrap);
        DrawCellText(g, "DESTINATION: " + b.Destination, bold, black, rx + 8, top + 214, colW - 16, 22, wrap);
        g.DrawLine(pen, rx + 8, top + 242, rx + colW - 8, top + 242);
        DrawCellText(g, "TRACKING / AWB", small, black, rx + 8, top + 250, colW - 16, 16, wrap);
        DrawCellText(g, b.Awb, big, black, rx + 8, top + 270, colW - 16, 30, wrap);
        DrawBarcode(g, b.Awb, rx + 8, top + 304, colW - 16, 43);
        DrawCellText(g, "FROM: " + b.Sender + " | " + b.SenderMobile, small, black, rx + 8, top + 353, colW - 16, 30, wrap);
        g.Restore(rightState);
    }

    static void DrawBarcode(Graphics g, string awb, float x, float y, float width, float height)
    {
        if (string.IsNullOrWhiteSpace(awb)) return;
        try
        {
            var writer = new BarcodeWriterPixelData
            {
                Format = BarcodeFormat.CODE_128,
                Options = new EncodingOptions
                {
                    Width = Math.Max(180, (int)width * 2),
                    Height = Math.Max(50, (int)height * 2),
                    Margin = 4,
                    PureBarcode = true
                }
            };
            var pixels = writer.Write(awb.Trim());
            using var bitmap = new Bitmap(pixels.Width, pixels.Height, PixelFormat.Format32bppRgb);
            var rect = new Rectangle(0, 0, bitmap.Width, bitmap.Height);
            var data = bitmap.LockBits(rect, ImageLockMode.WriteOnly, PixelFormat.Format32bppRgb);
            try { Marshal.Copy(pixels.Pixels, 0, data.Scan0, pixels.Pixels.Length); }
            finally { bitmap.UnlockBits(data); }
            g.DrawImage(bitmap, new RectangleF(x, y, width, height));
        }
        catch
        {
            using var fallback = new Font("Arial", 7, FontStyle.Bold);
            g.DrawString("Barcode unavailable - AWB: " + awb, fallback, Brushes.Black, x, y);
        }
    }

    static void DrawCellText(Graphics g,string value,Font font,Brush brush,float x,float y,float width,float height,StringFormat format)
    {
        // Fit long names/addresses into their allotted print box. If even the
        // smallest readable font needs more height, compress line spacing
        // vertically rather than silently clipping the remaining text.
        var bounds = new RectangleF(x, y, Math.Max(1, width), Math.Max(1, height));
        var state = g.Save();
        Font? fitted = null;
        using var fitFormat = (StringFormat)format.Clone();
        try
        {
            g.SetClip(bounds, System.Drawing.Drawing2D.CombineMode.Intersect);
            fitFormat.Trimming = StringTrimming.None;
            fitFormat.FormatFlags &= ~StringFormatFlags.LineLimit;
            float size = font.Size;
            SizeF measured;
            while (true)
            {
                fitted?.Dispose();
                fitted = new Font(font.FontFamily, size, font.Style, GraphicsUnit.Point);
                measured = g.MeasureString(value ?? "", fitted, new SizeF(bounds.Width, 10000), fitFormat);
                if (measured.Height <= bounds.Height || size <= 4.5f) break;
                size = Math.Max(4.5f, size - 0.5f);
            }

            if (measured.Height > bounds.Height && measured.Height > 0)
            {
                float verticalScale = Math.Max(0.12f, bounds.Height / measured.Height);
                g.TranslateTransform(0, bounds.Top, System.Drawing.Drawing2D.MatrixOrder.Append);
                g.ScaleTransform(1f, verticalScale, System.Drawing.Drawing2D.MatrixOrder.Append);
                var compressedBounds = new RectangleF(bounds.Left, 0, bounds.Width, bounds.Height / verticalScale);
                g.DrawString(value ?? "", fitted!, brush, compressedBounds, fitFormat);
            }
            else
            {
                g.DrawString(value ?? "", fitted!, brush, bounds, fitFormat);
            }
        }
        finally
        {
            fitted?.Dispose();
            g.Restore(state);
        }
    }

    static void DrawBox(Graphics g,float x,float y,float w,float h,string heading,(string,string)[] lines,Font bold,Font normal,Pen pen,Brush blue)
    {
        using var black=new SolidBrush(Color.Black);
        using var headerBack=new SolidBrush(Color.FromArgb(238,244,251));
        using var format=new StringFormat { Trimming=StringTrimming.None, FormatFlags=0 };
        g.DrawRectangle(pen,x,y,w,h); g.FillRectangle(headerBack,x+1,y+1,w-2,24);
        DrawCellText(g,heading,bold,blue,x+7,y+4,w-14,17,format);

        // Keep name and mobile compact; reserve the remaining box height for a wrapped address.
        float yy=y+30;
        foreach(var item in lines.Where(v => !v.Item1.Equals("Address",StringComparison.OrdinalIgnoreCase)))
        {
            DrawCellText(g,item.Item1 + ": " + item.Item2,normal,black,x+7,yy,w-14,22,format);
            yy+=23;
        }
        var address=lines.FirstOrDefault(v => v.Item1.Equals("Address",StringComparison.OrdinalIgnoreCase));
        if(address.Item1 != null)
        {
            DrawCellText(g,"Address:",bold,black,x+7,yy,w-14,14,format);
            yy+=15;
            float available=Math.Max(12,y+h-yy-5);
            DrawCellText(g,address.Item2,normal,black,x+7,yy,w-14,available,format);
        }
    }
}

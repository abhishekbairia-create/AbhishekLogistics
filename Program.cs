using System.ComponentModel;
using System.Drawing.Printing;
using System.Text.Json;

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
    public string Remarks { get; set; } = "";
}

static class Program
{
    [STAThread]
    static void Main()
    {
        ApplicationConfiguration.Initialize();
        Application.Run(new MainForm());
    }
}

public class MainForm : Form
{
    readonly string dataDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "AbhishekLogistics");
    string DataFile => Path.Combine(dataDir, "bookings.json");
    readonly BindingList<Booking> bookings = new();
    readonly Dictionary<string, Control> inputs = new();
    readonly DataGridView grid = new();
    readonly TextBox search = new();
    Booking? printBooking;
    int printLine;
    readonly PrintDocument printDoc = new();

    public MainForm()
    {
        Text = "Abhishek Logistics - Courier Billing";
        Width = 1120; Height = 820; MinimumSize = new Size(900, 650);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 9.5f);
        BackColor = Color.FromArgb(242, 246, 250);
        Directory.CreateDirectory(dataDir);
        LoadBookings();
        printDoc.PrintPage += PrintDoc_PrintPage;

        var header = new Panel { Dock = DockStyle.Top, Height = 76, BackColor = Color.FromArgb(18, 61, 112) };
        var title = new Label { Text = "ABHISHEK LOGISTICS", ForeColor = Color.White, Font = new Font("Segoe UI", 21, FontStyle.Bold), AutoSize = true, Location = new Point(22, 10) };
        var sub = new Label { Text = "DTDC  |  DELHIVERY COURIER BOOKING & BILLING     •     7071919194", ForeColor = Color.White, AutoSize = true, Location = new Point(25, 48) };
        header.Controls.Add(title); header.Controls.Add(sub); Controls.Add(header);

        var tabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(14, 5) };
        var entryTab = new TabPage("  New Booking  ") { BackColor = Color.FromArgb(242, 246, 250) };
        var historyTab = new TabPage("  Booking History  ") { BackColor = Color.FromArgb(242, 246, 250) };
        tabs.TabPages.Add(entryTab); tabs.TabPages.Add(historyTab); Controls.Add(tabs); tabs.BringToFront(); header.BringToFront();

        BuildEntry(entryTab);
        BuildHistory(historyTab);
    }

    void BuildEntry(TabPage page)
    {
        var panel = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(18) };
        page.Controls.Add(panel);
        var heading = new Label { Text = "New Courier Booking", Font = new Font("Segoe UI", 16, FontStyle.Bold), ForeColor = Color.FromArgb(18,61,112), AutoSize = true, Location = new Point(20, 15) };
        panel.Controls.Add(heading);

        string[] names = { "Bill No.", "Date", "Courier Company", "AWB / Tracking No.", "Sender Name", "Sender Mobile", "Sender Address", "Receiver Name", "Receiver Mobile", "Receiver Address", "Destination / City", "Weight (Kg)", "Service Type", "Amount (₹)", "Remarks" };
        string[] keys = { "BillNo", "Date", "Company", "Awb", "Sender", "SenderMobile", "SenderAddress", "Receiver", "ReceiverMobile", "ReceiverAddress", "Destination", "Weight", "Service", "Amount", "Remarks" };
        int startY = 62, colW = 470, gap = 28, rowH = 68;
        for (int i = 0; i < names.Length; i++)
        {
            int col = i % 2, row = i / 2;
            int x = 22 + col * (colW + gap), y = startY + row * rowH;
            var lbl = new Label { Text = names[i], Location = new Point(x, y), AutoSize = true, ForeColor = Color.FromArgb(55,70,88) };
            Control c;
            if (keys[i] == "Company" || keys[i] == "Service")
            {
                var cb = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(x, y + 22), Width = colW - 10 };
                cb.Items.AddRange(keys[i] == "Company" ? new object[] { "DTDC", "Delhivery", "Other" } : new object[] { "Surface", "Air", "Express", "Document", "Other" });
                cb.SelectedIndex = 0; c = cb;
            }
            else if (keys[i] == "SenderAddress" || keys[i] == "ReceiverAddress" || keys[i] == "Remarks")
                c = new TextBox { Location = new Point(x, y + 22), Width = colW - 10, Height = 40, Multiline = true, ScrollBars = ScrollBars.Vertical };
            else
                c = new TextBox { Location = new Point(x, y + 22), Width = colW - 10 };
            panel.Controls.Add(lbl); panel.Controls.Add(c); inputs[keys[i]] = c;
        }
        var buttons = new FlowLayoutPanel { Location = new Point(22, startY + 8 * rowH + 8), AutoSize = true, WrapContents = true };
        var savePrint = new Button { Text = "Save Booking & Print A4 Bill", BackColor = Color.FromArgb(18,61,112), ForeColor = Color.White, Width = 220, Height = 42 };
        savePrint.Click += (_, _) => SaveAndPrint();
        var print = new Button { Text = "Print Bill", Width = 120, Height = 42 };
        print.Click += (_, _) => { var b = ReadForm(); if (ValidateBooking(b)) PrintBooking(b); };
        var clear = new Button { Text = "Clear Form", Width = 120, Height = 42 };
        clear.Click += (_, _) => ClearForm();
        var backup = new Button { Text = "Export Backup", Width = 130, Height = 42 };
        backup.Click += (_, _) => ExportBackup();
        buttons.Controls.AddRange(new Control[] { savePrint, print, clear, backup });
        panel.Controls.Add(buttons);
        SetInput("Date", DateTime.Today.ToString("yyyy-MM-dd"));
        SetInput("BillNo", NextBillNo());
    }

    void BuildHistory(TabPage page)
    {
        var p = new Panel { Dock = DockStyle.Fill, Padding = new Padding(16) }; page.Controls.Add(p);
        var heading = new Label { Text = "Saved Bookings / पुरानी बिलिंग", Font = new Font("Segoe UI", 16, FontStyle.Bold), ForeColor = Color.FromArgb(18,61,112), AutoSize = true, Location = new Point(16, 15) }; p.Controls.Add(heading);
        search.Location = new Point(18, 55); search.Width = 420; search.PlaceholderText = "Search bill no., AWB, sender or receiver"; search.TextChanged += (_, _) => RefreshGrid(); p.Controls.Add(search);
        var reload = new Button { Text = "Refresh", Location = new Point(450, 53), Width = 95 }; reload.Click += (_, _) => { LoadBookings(); RefreshGrid(); }; p.Controls.Add(reload);
        var import = new Button { Text = "Import Backup", Location = new Point(555, 53), Width = 125 }; import.Click += (_, _) => ImportBackup(); p.Controls.Add(import);
        grid.Location = new Point(18, 100); grid.Size = new Size(1030, 580); grid.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
        grid.ReadOnly = true; grid.AllowUserToAddRows = false; grid.AutoGenerateColumns = false; grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect; grid.MultiSelect = false;
        grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Bill No.", DataPropertyName = "BillNo", Width = 105 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Date", DataPropertyName = "Date", Width = 100 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Company", DataPropertyName = "Company", Width = 100 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "AWB", DataPropertyName = "Awb", Width = 160 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Receiver", DataPropertyName = "Receiver", Width = 160 });
        grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Amount", DataPropertyName = "Amount", Width = 90 });
        p.Controls.Add(grid);
        var actions = new FlowLayoutPanel { Location = new Point(18, 690), AutoSize = true, Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
        var open = new Button { Text = "Open / Print Selected Bill", Width = 210, Height = 38 };
        open.Click += (_, _) => { if (grid.CurrentRow?.DataBoundItem is Booking b) PrintBooking(b); };
        var delete = new Button { Text = "Delete Selected", Width = 130, Height = 38 };
        delete.Click += (_, _) => DeleteSelected();
        actions.Controls.Add(open); actions.Controls.Add(delete); p.Controls.Add(actions);
        RefreshGrid();
    }

    void SetInput(string key, string value) { if (inputs.TryGetValue(key, out var c)) c.Text = value; }
    string GetInput(string key) => inputs.TryGetValue(key, out var c) ? c.Text.Trim() : "";
    Booking ReadForm() => new()
    {
        BillNo=GetInput("BillNo"), Date=GetInput("Date"), Company=GetInput("Company"), Awb=GetInput("Awb"),
        Sender=GetInput("Sender"), SenderMobile=GetInput("SenderMobile"), SenderAddress=GetInput("SenderAddress"),
        Receiver=GetInput("Receiver"), ReceiverMobile=GetInput("ReceiverMobile"), ReceiverAddress=GetInput("ReceiverAddress"),
        Destination=GetInput("Destination"), Weight=GetInput("Weight"), Service=GetInput("Service"),
        Amount=decimal.TryParse(GetInput("Amount"), out var a) ? a : 0, Remarks=GetInput("Remarks")
    };
    bool ValidateBooking(Booking b)
    {
        if (string.IsNullOrWhiteSpace(b.Sender) || string.IsNullOrWhiteSpace(b.Receiver) || b.Amount <= 0)
        { MessageBox.Show("Sender, Receiver aur Amount bharna zaroori hai.", "Incomplete details"); return false; }
        return true;
    }
    void SaveAndPrint()
    {
        var b = ReadForm(); if (!ValidateBooking(b)) return;
        var existing = bookings.FirstOrDefault(x => x.BillNo == b.BillNo);
        if (existing != null) bookings.Remove(existing);
        bookings.Insert(0, b); SaveBookings(); RefreshGrid(); PrintBooking(b); ClearForm();
    }
    void ClearForm()
    {
        foreach (var kv in inputs) if (kv.Key != "Company" && kv.Key != "Service") kv.Value.Text = "";
        ((ComboBox)inputs["Company"]).SelectedIndex = 0; ((ComboBox)inputs["Service"]).SelectedIndex = 0;
        SetInput("Date", DateTime.Today.ToString("yyyy-MM-dd")); SetInput("BillNo", NextBillNo());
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
        File.WriteAllText(DataFile, JsonSerializer.Serialize(bookings.ToList(), new JsonSerializerOptions { WriteIndented = true }));
    }
    void RefreshGrid()
    {
        var q = search.Text.Trim();
        var filtered = bookings.Where(b => string.Join(" ", b.BillNo,b.Awb,b.Sender,b.Receiver,b.Company).Contains(q, StringComparison.OrdinalIgnoreCase)).ToList();
        grid.DataSource = new BindingList<Booking>(filtered);
    }
    void DeleteSelected()
    {
        if (grid.CurrentRow?.DataBoundItem is not Booking b) return;
        if (MessageBox.Show($"Bill {b.BillNo} delete karein?", "Confirm", MessageBoxButtons.YesNo) != DialogResult.Yes) return;
        bookings.Remove(b); SaveBookings(); RefreshGrid();
    }
    void ExportBackup()
    {
        using var s = new SaveFileDialog { Filter = "JSON Backup|*.json", FileName = "AbhishekLogistics_Backup.json" };
        if (s.ShowDialog() == DialogResult.OK) File.Copy(DataFile, s.FileName, true);
    }
    void ImportBackup()
    {
        using var o = new OpenFileDialog { Filter = "JSON Backup|*.json" };
        if (o.ShowDialog() != DialogResult.OK) return;
        try { var list = JsonSerializer.Deserialize<List<Booking>>(File.ReadAllText(o.FileName)) ?? new(); bookings.Clear(); foreach (var b in list) bookings.Add(b); SaveBookings(); RefreshGrid(); MessageBox.Show("Backup restore ho gaya."); }
        catch (Exception ex) { MessageBox.Show("Backup import nahi hua: " + ex.Message); }
    }
    void PrintBooking(Booking b)
    {
        printBooking = b;
        using var dlg = new PrintDialog { Document = printDoc, UseEXDialog = true };
        if (dlg.ShowDialog() == DialogResult.OK) { printLine = 0; printDoc.Print(); }
    }
    void PrintDoc_PrintPage(object? sender, PrintPageEventArgs e)
    {
        if (printBooking == null) return;
        var b = printBooking; var g = e.Graphics!; float x = e.MarginBounds.Left, y = e.MarginBounds.Top; float w = e.MarginBounds.Width;
        using var blue = new SolidBrush(Color.FromArgb(18,61,112)); using var black = new SolidBrush(Color.Black);
        using var pen = new Pen(Color.Black, 1); using var titleFont = new Font("Arial", 21, FontStyle.Bold);
        using var bold = new Font("Arial", 10, FontStyle.Bold); using var normal = new Font("Arial", 10);
        g.DrawString("ABHISHEK LOGISTICS", titleFont, blue, x, y); g.DrawString("DTDC  |  DELHIVERY COURIER SERVICES", normal, black, x, y+35);
        g.DrawString("Mobile: 7071919194", normal, black, x, y+53);
        g.DrawString("COURIER RECEIPT", bold, blue, x+w-150, y+5);
        g.DrawString("Bill No.: "+b.BillNo, normal, black, x+w-150, y+25); g.DrawString("Date: "+b.Date, normal, black, x+w-150, y+43);
        y += 90; g.DrawLine(new Pen(Color.FromArgb(18,61,112),3),x,y,x+w,y); y+=18;
        g.DrawString("BOOKING RECEIPT", bold, blue, x+w/2-60, y); y+=35;
        DrawBox(g, x,y,w/2-8,155,"SENDER / FROM",new[]{("Name",b.Sender),("Mobile",b.SenderMobile),("Address",b.SenderAddress)},bold,normal,pen,blue); 
        DrawBox(g, x+w/2+8,y,w/2-8,155,"RECEIVER / TO",new[]{("Name",b.Receiver),("Mobile",b.ReceiverMobile),("Address",b.ReceiverAddress)},bold,normal,pen,blue); y+=175;
        string[,] rows = {{"Courier Company",b.Company,"Service",b.Service},{"AWB / Tracking No.",b.Awb,"Destination",b.Destination},{"Weight",b.Weight+" Kg","Amount Paid","₹ "+b.Amount.ToString("0.00")},{"Remarks",b.Remarks,"",""}};
        for(int r=0;r<4;r++){float rh=43;g.DrawRectangle(pen,x,y,w,rh);g.DrawLine(pen,x+w*.25f,y,x+w*.25f,y+rh);g.DrawLine(pen,x+w*.5f,y,x+w*.5f,y+rh);g.DrawLine(pen,x+w*.75f,y,x+w*.75f,y+rh);g.DrawString(rows[r,0],bold,black,x+6,y+13);g.DrawString(rows[r,1],normal,black,x+w*.25f+6,y+13);g.DrawString(rows[r,2],bold,black,x+w*.5f+6,y+13);g.DrawString(rows[r,3],normal,black,x+w*.75f+6,y+13);y+=rh;}
        y+=25; g.DrawString("Please keep this receipt for future reference. Tracking updates are subject to courier company systems.",new Font("Arial",8),black,x,y);
        y+=100;g.DrawString("Customer Signature",normal,black,x,y);g.DrawString("Authorized Signature",normal,black,x+w-150,y);g.DrawString("Abhishek Logistics",bold,black,x+w-150,y+22);
        e.HasMorePages=false;
    }
    static void DrawBox(Graphics g,float x,float y,float w,float h,string heading,(string,string)[] lines,Font bold,Font normal,Pen pen,Brush blue)
    {
        using var black=new SolidBrush(Color.Black);g.DrawRectangle(pen,x,y,w,h);g.FillRectangle(new SolidBrush(Color.FromArgb(238,244,251)),x+1,y+1,w-2,25);g.DrawString(heading,bold,blue,x+8,y+6);
        float yy=y+36;foreach(var item in lines){g.DrawString(item.Item1+":",bold,black,x+8,yy);yy+=17;g.DrawString(item.Item2,normal,black,x+8,yy);yy+=22;}
    }
}

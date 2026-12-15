using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace GulDukaniSistemi
{
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            try
            {
                DatabaseHelper.InitializeDatabase();
                Application.Run(new MainForm());
            }
            catch (Exception ex)
            {
                MessageBox.Show("Məlumat bazasına qoşulma xətası:\n" + ex.Message,
                    "Sistem Xətası", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }

    public static class DatabaseHelper
    {
        private static readonly string MasterConnectionString = @"Server=(localdb)\MSSQLLocalDB;Database=master;Integrated Security=True;";
        public static readonly string ConnectionString = @"Server=(localdb)\MSSQLLocalDB;Database=GulDukaniDB;Integrated Security=True;";

        public static void InitializeDatabase()
        {
            using (SqlConnection conn = new SqlConnection(MasterConnectionString))
            {
                conn.Open();
                using (SqlCommand cmd = new SqlCommand("IF DB_ID('GulDukaniDB') IS NULL CREATE DATABASE GulDukaniDB;", conn))
                {
                    cmd.ExecuteNonQuery();
                }
            }

            using (SqlConnection conn = new SqlConnection(ConnectionString))
            {
                conn.Open();
                string createTablesQuery = @"
                IF OBJECT_ID('Flowers', 'U') IS NULL
                BEGIN
                    CREATE TABLE Flowers (
                        FlowerID INT IDENTITY(1,1) PRIMARY KEY,
                        Name NVARCHAR(100) NOT NULL,
                        Category NVARCHAR(50) NOT NULL,
                        Price DECIMAL(10,2) NOT NULL,
                        StockQuantity INT NOT NULL,
                        ImagePath NVARCHAR(500) NULL
                    );

                    INSERT INTO Flowers (Name, Category, Price, StockQuantity, ImagePath) VALUES
                    (N'Qırmızı Qızılgül (Ekvador)', N'Qızılgül', 4.50, 120, ''),
                    (N'Ağ Zanbaq (Lilium)', N'Zanbaq', 8.00, 45, ''),
                    (N'Sarı Tülpan', N'Tülpan', 3.00, 80, ''),
                    (N'Bənövşəyi Orxideya', N'Dibçək gülü', 35.00, 12, ''),
                    (N'Gəlin Buketi (Klassik)', N'Buket', 65.00, 8, '');
                END

                IF OBJECT_ID('Customers', 'U') IS NULL
                BEGIN
                    CREATE TABLE Customers (
                        CustomerID INT IDENTITY(1,1) PRIMARY KEY,
                        FullName NVARCHAR(100) NOT NULL,
                        Phone NVARCHAR(30) NOT NULL,
                        Address NVARCHAR(250) NULL
                    );

                    INSERT INTO Customers (FullName, Phone, Address) VALUES
                    (N'Aysel Məmmədova', N'+994 50 555 11 22', N'Bakı ş., Nəsimi r.'),
                    (N'Elvin Əliyev', N'+994 55 444 33 11', N'Bakı ş., Yasamal r.');
                END

                IF OBJECT_ID('Orders', 'U') IS NULL
                BEGIN
                    CREATE TABLE Orders (
                        OrderID INT IDENTITY(1,1) PRIMARY KEY,
                        CustomerID INT FOREIGN KEY REFERENCES Customers(CustomerID) ON DELETE CASCADE,
                        FlowerID INT FOREIGN KEY REFERENCES Flowers(FlowerID),
                        Quantity INT NOT NULL,
                        UnitPrice DECIMAL(10,2) NOT NULL,
                        TotalAmount DECIMAL(10,2) NOT NULL,
                        OrderDate DATETIME NOT NULL DEFAULT GETDATE(),
                        Status NVARCHAR(30) NOT NULL DEFAULT N'Tamamlandı'
                    );
                END";

                using (SqlCommand cmd = new SqlCommand(createTablesQuery, conn))
                {
                    cmd.ExecuteNonQuery();
                }
            }
        }

        public static DataTable ExecuteQuery(string query, SqlParameter[] parameters = null)
        {
            using (SqlConnection conn = new SqlConnection(ConnectionString))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                if (parameters != null) cmd.Parameters.AddRange(parameters);
                using (SqlDataAdapter adapter = new SqlDataAdapter(cmd))
                {
                    DataTable dt = new DataTable();
                    adapter.Fill(dt);
                    return dt;
                }
            }
        }

        public static int ExecuteNonQuery(string query, SqlParameter[] parameters = null)
        {
            using (SqlConnection conn = new SqlConnection(ConnectionString))
            {
                conn.Open();
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    if (parameters != null) cmd.Parameters.AddRange(parameters);
                    return cmd.ExecuteNonQuery();
                }
            }
        }
    }

    public class MainForm : Form
    {
        private Panel pnlSidebar, pnlHeader, pnlContent;
        private Label lblTitle, lblTotalFlowers, lblTotalStock, lblTotalCustomers, lblTotalRevenue, lblLowStockAlert;
        private DataGridView dgvLowStock;

        public MainForm()
        {
            InitializeComponent();
            LoadDashboardStats();
        }

        private void InitializeComponent()
        {
            this.Text = "FLORA STUDIO — Gül Dükanı və Satışa Nəzarət Sistemi";
            this.Size = new Size(1150, 700);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.FromArgb(250, 245, 248);

            pnlSidebar = new Panel { Dock = DockStyle.Left, Width = 240, BackColor = Color.FromArgb(136, 14, 79) };
            Label lblLogo = new Label
            {
                Text = "FLORA STUDIO\nGül Dükanı Sistemi",
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 13, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleCenter,
                Dock = DockStyle.Top,
                Height = 100
            };
            pnlSidebar.Controls.Add(lblLogo);

            Button btnDashboard = CreateMenuButton("Əsas Səhifə", 110);
            Button btnCatalog = CreateMenuButton("Gül Kataloqu & Anbar", 165);
            Button btnOrders = CreateMenuButton("Sifarişlər & Satış", 220);
            Button btnCustomers = CreateMenuButton("Müştərilər", 275);
            Button btnReports = CreateMenuButton("Satış Hesabatları", 330);

            btnDashboard.Click += (s, e) => { ShowDashboard(); LoadDashboardStats(); };
            btnCatalog.Click += (s, e) => OpenChildForm(new CatalogForm(), "Gül Kataloqu, Əlavə Etmə və Anbar Nəzarəti");
            btnOrders.Click += (s, e) => OpenChildForm(new OrdersSalesForm(), "Sifarişlərin Qəbulu və Satış Sistemi");
            btnCustomers.Click += (s, e) => OpenChildForm(new CustomersForm(), "Müştəri Bazası");
            btnReports.Click += (s, e) => OpenChildForm(new ReportsForm(), "Gündəlik və Ümumi Satış Hesabatları");

            pnlSidebar.Controls.AddRange(new Control[] { btnDashboard, btnCatalog, btnOrders, btnCustomers, btnReports });

            pnlHeader = new Panel { Dock = DockStyle.Top, Height = 65, BackColor = Color.White };
            lblTitle = new Label
            {
                Text = "Əsas İdarəetmə Paneli",
                Font = new Font("Segoe UI", 15, FontStyle.Bold),
                ForeColor = Color.FromArgb(136, 14, 79),
                Location = new Point(25, 18),
                AutoSize = true
            };
            pnlHeader.Controls.Add(lblTitle);

            pnlContent = new Panel { Dock = DockStyle.Fill, Padding = new Padding(20) };

            this.Controls.Add(pnlContent);
            this.Controls.Add(pnlHeader);
            this.Controls.Add(pnlSidebar);

            ShowDashboard();
        }

        private Button CreateMenuButton(string text, int top)
        {
            Button btn = new Button
            {
                Text = text, Top = top, Left = 10, Width = 220, Height = 45,
                FlatStyle = FlatStyle.Flat, ForeColor = Color.White,
                BackColor = Color.FromArgb(173, 20, 87), Font = new Font("Segoe UI", 10.5f, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(12, 0, 0, 0), Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }

        private void OpenChildForm(Form childForm, string title)
        {
            lblTitle.Text = title;
            pnlContent.Controls.Clear();
            childForm.TopLevel = false;
            childForm.FormBorderStyle = FormBorderStyle.None;
            childForm.Dock = DockStyle.Fill;
            pnlContent.Controls.Add(childForm);
            childForm.Show();
        }

        private void ShowDashboard()
        {
            lblTitle.Text = "Əsas Səhifə — Ümumi Məlumatlar";
            pnlContent.Controls.Clear();

            lblTotalFlowers = CreateStatCard("Gül Çeşidi", "0", Color.FromArgb(194, 24, 91), 20, 20);
            lblTotalStock = CreateStatCard("Anbarda Ümumi Say", "0 ədəd", Color.FromArgb(46, 125, 50), 240, 20);
            lblTotalCustomers = CreateStatCard("Qeydiyyatlı Müştəri", "0", Color.FromArgb(2, 119, 189), 460, 20);
            lblTotalRevenue = CreateStatCard("Ümumi Satış Gəliri", "0.00 AZN", Color.FromArgb(230, 81, 0), 680, 20);

            lblLowStockAlert = new Label
            {
                Text = "Anbar Nəzarəti: Sayı 15-dən az olan güllər (Kritik stok)",
                Font = new Font("Segoe UI", 12, FontStyle.Bold),
                ForeColor = Color.FromArgb(183, 28, 28),
                Location = new Point(20, 160),
                AutoSize = true
            };

            dgvLowStock = new DataGridView
            {
                Location = new Point(20, 195), Size = new Size(860, 360), BackgroundColor = Color.White,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ReadOnly = true,
                AllowUserToAddRows = false, RowHeadersVisible = false
            };

            pnlContent.Controls.AddRange(new Control[] { lblLowStockAlert, dgvLowStock });
        }

        private Label CreateStatCard(string title, string value, Color color, int x, int y)
        {
            Panel card = new Panel { Location = new Point(x, y), Size = new Size(205, 115), BackColor = color };
            Label lblCardTitle = new Label { Text = title, ForeColor = Color.White, Font = new Font("Segoe UI", 10), Location = new Point(12, 15), AutoSize = true };
            Label lblCardVal = new Label { Text = value, ForeColor = Color.White, Font = new Font("Segoe UI", 16, FontStyle.Bold), Location = new Point(12, 50), AutoSize = true };
            card.Controls.Add(lblCardTitle);
            card.Controls.Add(lblCardVal);
            pnlContent.Controls.Add(card);
            return lblCardVal;
        }

        private void LoadDashboardStats()
        {
            try
            {
                DataTable dtFlowers = DatabaseHelper.ExecuteQuery("SELECT COUNT(*), ISNULL(SUM(StockQuantity),0) FROM Flowers");
                lblTotalFlowers.Text = dtFlowers.Rows[0][0].ToString() + " növ";
                lblTotalStock.Text = dtFlowers.Rows[0][1].ToString() + " ədəd";

                DataTable dtCust = DatabaseHelper.ExecuteQuery("SELECT COUNT(*) FROM Customers");
                lblTotalCustomers.Text = dtCust.Rows[0][0].ToString() + " nəfər";

                DataTable dtSales = DatabaseHelper.ExecuteQuery("SELECT ISNULL(SUM(TotalAmount),0) FROM Orders");
                lblTotalRevenue.Text = Convert.ToDecimal(dtSales.Rows[0][0]).ToString("0.00") + " AZN";

                DataTable dtLow = DatabaseHelper.ExecuteQuery("SELECT Name AS [Gülün Adı], Category AS [Növü], StockQuantity AS [Qalan Say], Price AS [Qiymət (AZN)] FROM Flowers WHERE StockQuantity < 15");
                dgvLowStock.DataSource = dtLow;
            }
            catch { }
        }
    }

    public class CatalogForm : Form
    {
        private DataGridView dgvFlowers;
        private TextBox txtName, txtPrice, txtStock, txtSearch;
        private ComboBox cmbCategory;
        private PictureBox pbFlower;
        private string selectedImagePath = "";
        private int selectedFlowerId = 0;

        public CatalogForm()
        {
            InitializeComponent();
            LoadFlowers();
        }

        private void InitializeComponent()
        {
            this.BackColor = Color.FromArgb(250, 245, 248);

            GroupBox grpInput = new GroupBox
            {
                Text = "Gül Məlumatları (Əlavə et / Redaktə et)",
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                ForeColor = Color.FromArgb(136, 14, 79),
                Location = new Point(10, 10), Size = new Size(320, 560), BackColor = Color.White
            };

            Label l1 = new Label { Text = "Gülün adı:", Location = new Point(15, 35), AutoSize = true, ForeColor = Color.Black, Font = new Font("Segoe UI", 9.5f) };
            txtName = new TextBox { Location = new Point(15, 58), Width = 285, Font = new Font("Segoe UI", 10) };

            Label l2 = new Label { Text = "Növü / Kateqoriya:", Location = new Point(15, 95), AutoSize = true, ForeColor = Color.Black, Font = new Font("Segoe UI", 9.5f) };
            cmbCategory = new ComboBox { Location = new Point(15, 118), Width = 285, DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Segoe UI", 10) };
            cmbCategory.Items.AddRange(new string[] { "Qızılgül", "Tülpan", "Zanbaq", "Orxideya", "Buket", "Dibçək gülü", "Digər" });
            cmbCategory.SelectedIndex = 0;

            Label l3 = new Label { Text = "Qiyməti (AZN):", Location = new Point(15, 155), AutoSize = true, ForeColor = Color.Black, Font = new Font("Segoe UI", 9.5f) };
            txtPrice = new TextBox { Location = new Point(15, 178), Width = 135, Font = new Font("Segoe UI", 10) };

            Label l4 = new Label { Text = "Anbar sayı (ədəd):", Location = new Point(165, 155), AutoSize = true, ForeColor = Color.Black, Font = new Font("Segoe UI", 9.5f) };
            txtStock = new TextBox { Location = new Point(165, 178), Width = 135, Font = new Font("Segoe UI", 10) };

            pbFlower = new PictureBox
            {
                Location = new Point(15, 220), Size = new Size(285, 150), BorderStyle = BorderStyle.FixedSingle,
                SizeMode = PictureBoxSizeMode.Zoom, BackColor = Color.FromArgb(245, 245, 245)
            };

            Button btnUploadImg = new Button
            {
                Text = "Şəkil Seç", Location = new Point(15, 380), Size = new Size(285, 32),
                BackColor = Color.FromArgb(106, 27, 154), ForeColor = Color.White, FlatStyle = FlatStyle.Flat
            };
            btnUploadImg.Click += BtnUploadImg_Click;

            Button btnAdd = new Button { Text = "Əlavə Et", Location = new Point(15, 425), Size = new Size(138, 38), BackColor = Color.FromArgb(46, 125, 50), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnUpdate = new Button { Text = "Redaktə Et", Location = new Point(162, 425), Size = new Size(138, 38), BackColor = Color.FromArgb(2, 119, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnDelete = new Button { Text = "Sil", Location = new Point(15, 472), Size = new Size(138, 38), BackColor = Color.FromArgb(198, 40, 40), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnClear = new Button { Text = "Təmizlə", Location = new Point(162, 472), Size = new Size(138, 38), BackColor = Color.Gray, ForeColor = Color.White, FlatStyle = FlatStyle.Flat };

            btnAdd.Click += BtnAdd_Click;
            btnUpdate.Click += BtnUpdate_Click;
            btnDelete.Click += BtnDelete_Click;
            btnClear.Click += (s, e) => ClearFields();

            grpInput.Controls.AddRange(new Control[] { l1, txtName, l2, cmbCategory, l3, txtPrice, l4, txtStock, pbFlower, btnUploadImg, btnAdd, btnUpdate, btnDelete, btnClear });

            Label lblSearch = new Label { Text = "Gül adına və ya növünə görə axtarış:", Location = new Point(345, 18), AutoSize = true, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            txtSearch = new TextBox { Location = new Point(620, 15), Width = 240, Font = new Font("Segoe UI", 10) };
            txtSearch.TextChanged += (s, e) => LoadFlowers(txtSearch.Text.Trim());

            dgvFlowers = new DataGridView
            {
                Location = new Point(345, 50), Size = new Size(515, 520), BackgroundColor = Color.White,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                ReadOnly = true, AllowUserToAddRows = false, RowHeadersVisible = false
            };
            dgvFlowers.CellClick += DgvFlowers_CellClick;

            this.Controls.AddRange(new Control[] { grpInput, lblSearch, txtSearch, dgvFlowers });
        }

        private void LoadFlowers(string search = "")
        {
            string query = "SELECT FlowerID AS [ID], Name AS [Gülün Adı], Category AS [Növü], Price AS [Qiymət (AZN)], StockQuantity AS [Anbar Sayı], ImagePath FROM Flowers";
            SqlParameter[] parameters = null;

            if (!string.IsNullOrEmpty(search))
            {
                query += " WHERE Name LIKE @search OR Category LIKE @search";
                parameters = new SqlParameter[] { new SqlParameter("@search", "%" + search + "%") };
            }

            DataTable dt = DatabaseHelper.ExecuteQuery(query, parameters);
            dgvFlowers.DataSource = dt;
            if (dgvFlowers.Columns["ImagePath"] != null)
                dgvFlowers.Columns["ImagePath"].Visible = false;
        }

        private void BtnUploadImg_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Filter = "Şəkil faylları|*.jpg;*.jpeg;*.png;*.bmp";
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    selectedImagePath = ofd.FileName;
                    pbFlower.Image = Image.FromFile(selectedImagePath);
                }
            }
        }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            string priceText = txtPrice.Text.Replace(',', '.');
            if (string.IsNullOrWhiteSpace(txtName.Text) ||
                !decimal.TryParse(priceText, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal price) ||
                !int.TryParse(txtStock.Text, out int stock))
            {
                MessageBox.Show("Zəhmət olmasa bütün xanaları düzgün doldurun!", "Xəbərdarlıq", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string query = "INSERT INTO Flowers (Name, Category, Price, StockQuantity, ImagePath) VALUES (@name, @cat, @price, @stock, @img)";
            SqlParameter[] p = {
                new SqlParameter("@name", txtName.Text.Trim()),
                new SqlParameter("@cat", cmbCategory.Text),
                new SqlParameter("@price", price),
                new SqlParameter("@stock", stock),
                new SqlParameter("@img", selectedImagePath)
            };

            DatabaseHelper.ExecuteNonQuery(query, p);
            MessageBox.Show("Yeni gül kataloqa əlavə edildi!", "Uğurlu", MessageBoxButtons.OK, MessageBoxIcon.Information);
            ClearFields();
            LoadFlowers();
        }

        private void BtnUpdate_Click(object sender, EventArgs e)
        {
            if (selectedFlowerId == 0)
            {
                MessageBox.Show("Redaktə etmək üçün cədvəldən gül seçin.", "Məlumat", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string priceText = txtPrice.Text.Replace(',', '.');
            if (!decimal.TryParse(priceText, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal price) ||
                !int.TryParse(txtStock.Text, out int stock))
            {
                MessageBox.Show("Qiymət və say düzgün daxil edilməlidir.", "Xəta", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string query = "UPDATE Flowers SET Name=@name, Category=@cat, Price=@price, StockQuantity=@stock, ImagePath=@img WHERE FlowerID=@id";
            SqlParameter[] p = {
                new SqlParameter("@name", txtName.Text.Trim()),
                new SqlParameter("@cat", cmbCategory.Text),
                new SqlParameter("@price", price),
                new SqlParameter("@stock", stock),
                new SqlParameter("@img", selectedImagePath),
                new SqlParameter("@id", selectedFlowerId)
            };

            DatabaseHelper.ExecuteNonQuery(query, p);
            MessageBox.Show("Gül məlumatları yeniləndi!", "Uğurlu", MessageBoxButtons.OK, MessageBoxIcon.Information);
            ClearFields();
            LoadFlowers();
        }

        private void BtnDelete_Click(object sender, EventArgs e)
        {
            if (selectedFlowerId == 0) return;

            if (MessageBox.Show("Seçilmiş gülü silmək istədiyinizə əminsiniz?", "Təsdiq", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                try
                {
                    DatabaseHelper.ExecuteNonQuery("DELETE FROM Flowers WHERE FlowerID=@id", new SqlParameter[] { new SqlParameter("@id", selectedFlowerId) });
                    ClearFields();
                    LoadFlowers();
                }
                catch
                {
                    MessageBox.Show("Bu gül üzrə artıq satış qeydiyyatı olduğu üçün silinə bilməz!", "Xəta", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void DgvFlowers_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow row = dgvFlowers.Rows[e.RowIndex];
                selectedFlowerId = Convert.ToInt32(row.Cells["ID"].Value);
                txtName.Text = row.Cells["Gülün Adı"].Value.ToString();
                cmbCategory.Text = row.Cells["Növü"].Value.ToString();
                txtPrice.Text = row.Cells["Qiymət (AZN)"].Value.ToString();
                txtStock.Text = row.Cells["Anbar Sayı"].Value.ToString();
                selectedImagePath = row.Cells["ImagePath"].Value?.ToString() ?? "";

                if (!string.IsNullOrEmpty(selectedImagePath) && File.Exists(selectedImagePath))
                    pbFlower.Image = Image.FromFile(selectedImagePath);
                else
                    pbFlower.Image = null;
            }
        }

        private void ClearFields()
        {
            selectedFlowerId = 0;
            txtName.Clear();
            txtPrice.Clear();
            txtStock.Clear();
            selectedImagePath = "";
            pbFlower.Image = null;
        }
    }

    public class OrdersSalesForm : Form
    {
        private ComboBox cmbCustomers, cmbFlowers;
        private NumericUpDown nudQuantity;
        private DateTimePicker dtpOrderDate;
        private Label lblUnitPrice, lblAvailableStock, lblTotalPrice;
        private TextBox txtSearchOrder;
        private DataGridView dgvOrders;
        private decimal currentUnitPrice = 0;
        private int currentStock = 0;

        public OrdersSalesForm()
        {
            InitializeComponent();
            LoadComboBoxes();
            LoadOrders();
        }

        private void InitializeComponent()
        {
            this.BackColor = Color.FromArgb(250, 245, 248);

            GroupBox grpSale = new GroupBox
            {
                Text = "Yeni Sifariş və Satış Qeydiyyatı",
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                ForeColor = Color.FromArgb(136, 14, 79),
                Location = new Point(10, 10), Size = new Size(340, 540), BackColor = Color.White
            };

            Label l1 = new Label { Text = "Müştəri seçin:", Location = new Point(15, 35), AutoSize = true, ForeColor = Color.Black };
            cmbCustomers = new ComboBox { Location = new Point(15, 60), Width = 305, DropDownStyle = ComboBoxStyle.DropDownList };

            Label l2 = new Label { Text = "Gül seçin:", Location = new Point(15, 100), AutoSize = true, ForeColor = Color.Black };
            cmbFlowers = new ComboBox { Location = new Point(15, 125), Width = 305, DropDownStyle = ComboBoxStyle.DropDownList };
            cmbFlowers.SelectedIndexChanged += CmbFlowers_SelectedIndexChanged;

            lblUnitPrice = new Label { Text = "Vahid qiymət: 0.00 AZN", Location = new Point(15, 165), AutoSize = true, ForeColor = Color.DarkBlue };
            lblAvailableStock = new Label { Text = "Anbarda mövcud say: 0 ədəd", Location = new Point(15, 190), AutoSize = true, ForeColor = Color.DarkGreen };

            Label l3 = new Label { Text = "Sifariş miqdarı:", Location = new Point(15, 225), AutoSize = true, ForeColor = Color.Black };
            nudQuantity = new NumericUpDown { Location = new Point(15, 250), Width = 140, Minimum = 1, Maximum = 1000, Value = 1 };
            nudQuantity.ValueChanged += (s, e) => CalculateTotal();

            Label l4 = new Label { Text = "Sifariş tarixi:", Location = new Point(170, 225), AutoSize = true, ForeColor = Color.Black };
            dtpOrderDate = new DateTimePicker { Location = new Point(170, 250), Width = 150, Format = DateTimePickerFormat.Short };

            lblTotalPrice = new Label
            {
                Text = "YEKUN MƏBLƏĞ: 0.00 AZN", Location = new Point(15, 305), Size = new Size(305, 45),
                BackColor = Color.FromArgb(252, 228, 236), ForeColor = Color.FromArgb(136, 14, 79),
                Font = new Font("Segoe UI", 12, FontStyle.Bold), TextAlign = ContentAlignment.MiddleCenter
            };

            Button btnCompleteSale = new Button
            {
                Text = "Satışı Təsdiqlə (Anbardan Sil)", Location = new Point(15, 370), Size = new Size(305, 45),
                BackColor = Color.FromArgb(46, 125, 50), ForeColor = Color.White, Font = new Font("Segoe UI", 10.5f, FontStyle.Bold), FlatStyle = FlatStyle.Flat
            };
            btnCompleteSale.Click += BtnCompleteSale_Click;

            grpSale.Controls.AddRange(new Control[] { l1, cmbCustomers, l2, cmbFlowers, lblUnitPrice, lblAvailableStock, l3, nudQuantity, l4, dtpOrderDate, lblTotalPrice, btnCompleteSale });

            Label lblSearch = new Label { Text = "Müştəri və ya gül adına görə axtar:", Location = new Point(365, 18), AutoSize = true, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            txtSearchOrder = new TextBox { Location = new Point(630, 15), Width = 230 };
            txtSearchOrder.TextChanged += (s, e) => LoadOrders(txtSearchOrder.Text.Trim());

            dgvOrders = new DataGridView
            {
                Location = new Point(365, 50), Size = new Size(495, 500), BackgroundColor = Color.White,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ReadOnly = true,
                AllowUserToAddRows = false, RowHeadersVisible = false
            };

            this.Controls.AddRange(new Control[] { grpSale, lblSearch, txtSearchOrder, dgvOrders });
        }

        private void LoadComboBoxes()
        {
            DataTable dtCust = DatabaseHelper.ExecuteQuery("SELECT CustomerID, FullName FROM Customers");
            cmbCustomers.DataSource = dtCust;
            cmbCustomers.DisplayMember = "FullName";
            cmbCustomers.ValueMember = "CustomerID";

            DataTable dtFlowers = DatabaseHelper.ExecuteQuery("SELECT FlowerID, Name, Price, StockQuantity FROM Flowers");
            cmbFlowers.DataSource = dtFlowers;
            cmbFlowers.DisplayMember = "Name";
            cmbFlowers.ValueMember = "FlowerID";
        }

        private void CmbFlowers_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbFlowers.SelectedItem is DataRowView row)
            {
                currentUnitPrice = Convert.ToDecimal(row["Price"]);
                currentStock = Convert.ToInt32(row["StockQuantity"]);
                lblUnitPrice.Text = $"Vahid qiymət: {currentUnitPrice:0.00} AZN";
                lblAvailableStock.Text = $"Anbarda mövcud say: {currentStock} ədəd";
                CalculateTotal();
            }
        }

        private void CalculateTotal()
        {
            decimal total = currentUnitPrice * nudQuantity.Value;
            lblTotalPrice.Text = $"YEKUN MƏBLƏĞ: {total:0.00} AZN";
        }

        private void BtnCompleteSale_Click(object sender, EventArgs e)
        {
            if (cmbCustomers.SelectedValue == null || cmbFlowers.SelectedValue == null)
            {
                MessageBox.Show("Müştəri və gül seçilməlidir!", "Xəbərdarlıq", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int qty = (int)nudQuantity.Value;
            if (qty > currentStock)
            {
                MessageBox.Show($"Anbarda kifayət qədər gül yoxdur! Mövcud say: {currentStock} ədəd.", "Anbar Xətası", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            int customerId = Convert.ToInt32(cmbCustomers.SelectedValue);
            int flowerId = Convert.ToInt32(cmbFlowers.SelectedValue);
            decimal total = currentUnitPrice * qty;

            using (SqlConnection conn = new SqlConnection(DatabaseHelper.ConnectionString))
            {
                conn.Open();
                SqlTransaction transaction = conn.BeginTransaction();
                try
                {
                    string insertOrder = @"INSERT INTO Orders (CustomerID, FlowerID, Quantity, UnitPrice, TotalAmount, OrderDate, Status) 
                                           VALUES (@cid, @fid, @qty, @uprice, @total, @date, N'Tamamlandı')";
                    SqlCommand cmd1 = new SqlCommand(insertOrder, conn, transaction);
                    cmd1.Parameters.AddWithValue("@cid", customerId);
                    cmd1.Parameters.AddWithValue("@fid", flowerId);
                    cmd1.Parameters.AddWithValue("@qty", qty);
                    cmd1.Parameters.AddWithValue("@uprice", currentUnitPrice);
                    cmd1.Parameters.AddWithValue("@total", total);
                    cmd1.Parameters.AddWithValue("@date", dtpOrderDate.Value);
                    cmd1.ExecuteNonQuery();

                    string updateStock = "UPDATE Flowers SET StockQuantity = StockQuantity - @qty WHERE FlowerID = @fid";
                    SqlCommand cmd2 = new SqlCommand(updateStock, conn, transaction);
                    cmd2.Parameters.AddWithValue("@qty", qty);
                    cmd2.Parameters.AddWithValue("@fid", flowerId);
                    cmd2.ExecuteNonQuery();

                    transaction.Commit();
                    MessageBox.Show("Satış uğurla tamamlandı və anbar qalığı yeniləndi!", "Uğurlu", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadComboBoxes();
                    LoadOrders();
                }
                catch (Exception ex)
                {
                    transaction.Rollback();
                    MessageBox.Show("Satış zamanı xəta baş verdi: " + ex.Message, "Xəta", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void LoadOrders(string search = "")
        {
            string query = @"SELECT o.OrderID AS [№], c.FullName AS [Müştəri], f.Name AS [Gül], 
                             o.Quantity AS [Say], o.TotalAmount AS [Məbləğ (AZN)], o.OrderDate AS [Tarix]
                             FROM Orders o
                             INNER JOIN Customers c ON o.CustomerID = c.CustomerID
                             INNER JOIN Flowers f ON o.FlowerID = f.FlowerID";

            SqlParameter[] p = null;
            if (!string.IsNullOrEmpty(search))
            {
                query += " WHERE c.FullName LIKE @s OR f.Name LIKE @s";
                p = new SqlParameter[] { new SqlParameter("@s", "%" + search + "%") };
            }
            query += " ORDER BY o.OrderDate DESC";

            dgvOrders.DataSource = DatabaseHelper.ExecuteQuery(query, p);
        }
    }

    public class CustomersForm : Form
    {
        private TextBox txtFullName, txtPhone, txtAddress;
        private DataGridView dgvCustomers;
        private int selectedCustomerId = 0;

        public CustomersForm()
        {
            InitializeComponent();
            LoadCustomers();
        }

        private void InitializeComponent()
        {
            this.BackColor = Color.FromArgb(250, 245, 248);

            GroupBox grp = new GroupBox
            {
                Text = "Müştəri Qeydiyyatı", Font = new Font("Segoe UI", 10, FontStyle.Bold),
                ForeColor = Color.FromArgb(136, 14, 79), Location = new Point(10, 10), Size = new Size(310, 420), BackColor = Color.White
            };

            Label l1 = new Label { Text = "Ad və Soyad:", Location = new Point(15, 35), AutoSize = true, ForeColor = Color.Black };
            txtFullName = new TextBox { Location = new Point(15, 60), Width = 275 };

            Label l2 = new Label { Text = "Telefon nömrəsi:", Location = new Point(15, 100), AutoSize = true, ForeColor = Color.Black };
            txtPhone = new TextBox { Location = new Point(15, 125), Width = 275 };

            Label l3 = new Label { Text = "Çatdırılma ünvanı:", Location = new Point(15, 165), AutoSize = true, ForeColor = Color.Black };
            txtAddress = new TextBox { Location = new Point(15, 190), Width = 275, Height = 60, Multiline = true };

            Button btnAdd = new Button { Text = "Müştəri Əlavə Et", Location = new Point(15, 270), Size = new Size(275, 38), BackColor = Color.FromArgb(46, 125, 50), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnDelete = new Button { Text = "Seçilmiş Müştərini Sil", Location = new Point(15, 320), Size = new Size(275, 38), BackColor = Color.FromArgb(198, 40, 40), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };

            btnAdd.Click += BtnAdd_Click;
            btnDelete.Click += BtnDelete_Click;

            grp.Controls.AddRange(new Control[] { l1, txtFullName, l2, txtPhone, l3, txtAddress, btnAdd, btnDelete });

            dgvCustomers = new DataGridView
            {
                Location = new Point(335, 18), Size = new Size(525, 520), BackgroundColor = Color.White,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                ReadOnly = true, AllowUserToAddRows = false, RowHeadersVisible = false
            };
            dgvCustomers.CellClick += (s, e) =>
            {
                if (e.RowIndex >= 0)
                    selectedCustomerId = Convert.ToInt32(dgvCustomers.Rows[e.RowIndex].Cells["ID"].Value);
            };

            this.Controls.AddRange(new Control[] { grp, dgvCustomers });
        }

        private void LoadCustomers()
        {
            dgvCustomers.DataSource = DatabaseHelper.ExecuteQuery("SELECT CustomerID AS [ID], FullName AS [Ad Soyad], Phone AS [Telefon], Address AS [Ünvan] FROM Customers");
        }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtFullName.Text) || string.IsNullOrWhiteSpace(txtPhone.Text))
            {
                MessageBox.Show("Ad və telefon daxil edilməlidir!", "Xəbərdarlıq", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string query = "INSERT INTO Customers (FullName, Phone, Address) VALUES (@name, @phone, @addr)";
            SqlParameter[] p = {
                new SqlParameter("@name", txtFullName.Text.Trim()),
                new SqlParameter("@phone", txtPhone.Text.Trim()),
                new SqlParameter("@addr", txtAddress.Text.Trim())
            };

            DatabaseHelper.ExecuteNonQuery(query, p);
            txtFullName.Clear(); txtPhone.Clear(); txtAddress.Clear();
            LoadCustomers();
        }

        private void BtnDelete_Click(object sender, EventArgs e)
        {
            if (selectedCustomerId == 0) return;
            DatabaseHelper.ExecuteNonQuery("DELETE FROM Customers WHERE CustomerID=@id", new SqlParameter[] { new SqlParameter("@id", selectedCustomerId) });
            selectedCustomerId = 0;
            LoadCustomers();
        }
    }

    public class ReportsForm : Form
    {
        private DateTimePicker dtpFilter;
        private Label lblDailyTotal, lblAllTimeTotal;
        private DataGridView dgvReport;

        public ReportsForm()
        {
            InitializeComponent();
            LoadReport(DateTime.Today, false);
        }

        private void InitializeComponent()
        {
            this.BackColor = Color.FromArgb(250, 245, 248);

            Label lblDate = new Label { Text = "Tarix seçin:", Location = new Point(15, 20), AutoSize = true, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            dtpFilter = new DateTimePicker { Location = new Point(110, 17), Width = 150, Format = DateTimePickerFormat.Short };

            Button btnDaily = new Button { Text = "Gündəlik Hesabat", Location = new Point(275, 15), Size = new Size(155, 32), BackColor = Color.FromArgb(136, 14, 79), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnAll = new Button { Text = "Bütün Satışlar", Location = new Point(440, 15), Size = new Size(155, 32), BackColor = Color.FromArgb(46, 125, 50), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnExport = new Button { Text = "Excel-ə İxrac (CSV)", Location = new Point(605, 15), Size = new Size(165, 32), BackColor = Color.FromArgb(2, 119, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };

            btnDaily.Click += (s, e) => LoadReport(dtpFilter.Value.Date, true);
            btnAll.Click += (s, e) => LoadReport(DateTime.Today, false);
            btnExport.Click += BtnExport_Click;

            lblDailyTotal = new Label { Text = "Seçilmiş gün üzrə satış: 0.00 AZN", Location = new Point(15, 65), AutoSize = true, Font = new Font("Segoe UI", 11, FontStyle.Bold), ForeColor = Color.FromArgb(136, 14, 79) };
            lblAllTimeTotal = new Label { Text = "Ümumi dövriyyə: 0.00 AZN", Location = new Point(380, 65), AutoSize = true, Font = new Font("Segoe UI", 11, FontStyle.Bold), ForeColor = Color.FromArgb(46, 125, 50) };

            dgvReport = new DataGridView
            {
                Location = new Point(15, 105), Size = new Size(845, 450), BackgroundColor = Color.White,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ReadOnly = true,
                AllowUserToAddRows = false, RowHeadersVisible = false
            };

            this.Controls.AddRange(new Control[] { lblDate, dtpFilter, btnDaily, btnAll, btnExport, lblDailyTotal, lblAllTimeTotal, dgvReport });
        }

        private void LoadReport(DateTime date, bool onlySelectedDate)
        {
            string query = @"SELECT o.OrderID AS [Sifariş №], c.FullName AS [Müştəri], f.Name AS [Satılan Gül], 
                             o.Quantity AS [Miqdar], o.UnitPrice AS [Qiymət], o.TotalAmount AS [Cəmi (AZN)], o.OrderDate AS [Tarix]
                             FROM Orders o
                             JOIN Customers c ON o.CustomerID = c.CustomerID
                             JOIN Flowers f ON o.FlowerID = f.FlowerID";

            SqlParameter[] p = null;
            if (onlySelectedDate)
            {
                query += " WHERE CAST(o.OrderDate AS DATE) = @dt";
                p = new SqlParameter[] { new SqlParameter("@dt", date) };
            }

            DataTable dt = DatabaseHelper.ExecuteQuery(query, p);
            dgvReport.DataSource = dt;

            decimal filteredSum = 0;
            foreach (DataRow r in dt.Rows)
                filteredSum += Convert.ToDecimal(r["Cəmi (AZN)"]);

            lblDailyTotal.Text = onlySelectedDate
                ? $"Seçilmiş gün ({date:dd.MM.yyyy}) üzrə satış: {filteredSum:0.00} AZN"
                : $"Göstərilən siyahı üzrə cəm: {filteredSum:0.00} AZN";

            DataTable dtAll = DatabaseHelper.ExecuteQuery("SELECT ISNULL(SUM(TotalAmount),0) FROM Orders");
            lblAllTimeTotal.Text = $"Bütün dövrlər üzrə ümumi gəlir: {Convert.ToDecimal(dtAll.Rows[0][0]):0.00} AZN";
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (dgvReport.Rows.Count == 0) return;
            using (SaveFileDialog sfd = new SaveFileDialog { Filter = "CSV Faylı|*.csv", FileName = "Satis_Hesabati.csv" })
            {
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    StringBuilder sb = new StringBuilder();
                    for (int i = 0; i < dgvReport.Columns.Count; i++)
                        sb.Append(dgvReport.Columns[i].HeaderText + (i < dgvReport.Columns.Count - 1 ? ";" : ""));
                    sb.AppendLine();

                    foreach (DataGridViewRow row in dgvReport.Rows)
                    {
                        for (int i = 0; i < dgvReport.Columns.Count; i++)
                            sb.Append(row.Cells[i].Value?.ToString() + (i < dgvReport.Columns.Count - 1 ? ";" : ""));
                        sb.AppendLine();
                    }
                    File.WriteAllText(sfd.FileName, sb.ToString(), Encoding.UTF8);
                    MessageBox.Show("Hesabat uğurla ixrac edildi!", "Uğurlu", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }
    }
}

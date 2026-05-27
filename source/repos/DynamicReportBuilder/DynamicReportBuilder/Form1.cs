using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;
using iTextSharp.text;
using iTextSharp.text.pdf;
using System.IO;
using DrawingFont = System.Drawing.Font;
using System.Linq;
using System.Net;
using System.Net.Mail;

namespace DynamicReportBuilder
{
    public partial class Form1 : Form
    {
        string connectionString =
            @"Data Source=AASHII\SQLEXPRESS;Initial Catalog=DynamicReportDB;Integrated Security=True";

        ComboBox cmbTemplates;
        ComboBox cmbCompanyUnit;
        CheckedListBox clbCompanyUnit;

        Button btnLoad;
        Button btnGenerate;
        Button btnExportPdf;
        Button btnGenerateAll;
        Button btnSendMail;
        Button btnEditTemplate;

        DataGridView dgvRecords;
        RichTextBox rtbReport;

        Label lblTitle;
        Label lblSearch;
        Label lblCompanyUnit;

        TextBox txtSearch;

        DataTable templatesTable = new DataTable();
        DataTable recordsTable = new DataTable();
        // Pagination
        private int pageSize = 10;
        private int currentPage = 1;
        private int totalPages = 1;

        Button btnPrevPage;
        Button btnNextPage;
        Label lblPageInfo;
        Label lblRecordCount;

        public Form1()
        {
            InitializeComponent();
            CreateUI();
            dgvRecords.CellClick += DgvRecords_CellClick;
        }

        private void DgvRecords_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            var row = dgvRecords.Rows[e.RowIndex];

            if (!dgvRecords.Columns.Contains("RecordId")) return;

            // if clicked the checkbox column, commit edit and persist selection
            if (e.ColumnIndex >= 0 && dgvRecords.Columns[e.ColumnIndex].Name == "Selected")
            {
                try { dgvRecords.CommitEdit(DataGridViewDataErrorContexts.Commit); } catch { }
                SaveCurrentPageSelection();
                BindGridWithPaging();
                return;
            }

            var idObj = row.Cells["RecordId"].Value;
            if (idObj == null) return;

            var master = recordsTable.Rows.Find(idObj);
            if (master == null) return;

            bool current = master.Field<bool>("Selected");
            master["Selected"] = !current;

            // refresh page view
            BindGridWithPaging();
        }

        private void DgvRecords_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {
            if (dgvRecords.IsCurrentCellDirty)
            {
                dgvRecords.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        }

        private void DgvRecords_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;

            var col = dgvRecords.Columns[e.ColumnIndex];
            if (col.Name == "Selected")
            {
                // commit already done in CurrentCellDirtyStateChanged; now persist and refresh
                SaveCurrentPageSelection();
                BindGridWithPaging();
            }
        }

        private void CreateUI()
        {
            // top navigation height reserve
            int topOffset = 45;

            // MenuStrip - top navigation like HRMS
            MenuStrip menu = new MenuStrip();
            menu.Dock = DockStyle.Top;
            menu.BackColor = Color.White;
            menu.RenderMode = ToolStripRenderMode.System;
            menu.Font = new DrawingFont("Segoe UI", 9);

            var dashboardItem = new ToolStripMenuItem("Dashboard");
            dashboardItem.ForeColor = Color.FromArgb(128, 32, 32);

            var mastersItem = new ToolStripMenuItem("Masters");
            mastersItem.ForeColor = Color.FromArgb(128, 32, 32);

            // Masters subitems
            string[] masters = new string[] {
                "Employees", "Role", "Designation", "Department",
                "Review Cycle", "Review Group", "Slab", "PMS Strategy",
                "Performance & Behaviour Weightage", "Template" };

            foreach (var m in masters)
            {
                var it = new ToolStripMenuItem(m);
                // special case Template -> open TemplateManagementForm
                if (m == "Template")
                    it.Click += (s, e) =>
                    {
                        var tm = new TemplateManagementForm(connectionString);
                        tm.ShowDialog();
                    };

                mastersItem.DropDownItems.Add(it);
            }

            menu.Items.Add(dashboardItem);
            menu.Items.Add(mastersItem);

            this.Controls.Add(menu);
            this.Text = "Dynamic Report Builder";
            this.Size = new Size(1250, 1080);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.FromArgb(245, 247, 250);

            lblTitle = new Label();
            lblTitle.Text = "Select Template";
            lblTitle.Location = new Point(30, 30 + topOffset);
            lblTitle.AutoSize = true;
            lblTitle.Font = new DrawingFont("Segoe UI", 11, FontStyle.Bold);

            cmbTemplates = new ComboBox();
            cmbTemplates.Location = new Point(240, 28 + topOffset);
            cmbTemplates.Size = new Size(280, 35);
            cmbTemplates.Font = new DrawingFont("Segoe UI", 10);

            lblCompanyUnit = new Label();
            lblCompanyUnit.Text = "Select Company Unit";
            lblCompanyUnit.Location = new Point(30, 75 + topOffset);
            lblCompanyUnit.AutoSize = true;
            lblCompanyUnit.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);

            clbCompanyUnit = new CheckedListBox();

            clbCompanyUnit.Location = new Point(240, 72 + topOffset);

            clbCompanyUnit.Size = new Size(280, 100);

            clbCompanyUnit.Font =
                new DrawingFont("Segoe UI", 10);

            clbCompanyUnit.Items.Add("NI3SYS001");
            clbCompanyUnit.Items.Add("NI3SYS002");
            clbCompanyUnit.Items.Add("NI3SYS003");
            clbCompanyUnit.Items.Add("Select All");

            clbCompanyUnit.CheckOnClick = true;

            clbCompanyUnit.ItemCheck +=
                ClbCompanyUnit_ItemCheck;

            btnLoad = new Button();
            btnLoad.Text = "Load Data";
            btnLoad.Location = new Point(550, 28 + topOffset);
            btnLoad.Size = new Size(130, 38);
            btnLoad.BackColor = Color.FromArgb(6, 182, 212);
            btnLoad.ForeColor = Color.White;
            btnLoad.FlatStyle = FlatStyle.Flat;
            btnLoad.FlatAppearance.BorderSize = 0;
            btnLoad.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);
            btnLoad.Click += btnLoad_Click;

            lblSearch = new Label();
            lblSearch.Text = "Search";
            lblSearch.Location = new Point(730, 30 + topOffset);
            lblSearch.AutoSize = true;
            lblSearch.Font = new DrawingFont("Segoe UI", 11, FontStyle.Bold);

            txtSearch = new TextBox();
            txtSearch.Location = new Point(820, 28 + topOffset);
            txtSearch.Size = new Size(250, 35);
            txtSearch.Font = new DrawingFont("Segoe UI", 10);
            txtSearch.TextChanged += TxtSearch_TextChanged;

            dgvRecords = new DataGridView();
            dgvRecords.Location = new Point(30, 167 + topOffset);
            dgvRecords.Size = new Size(1220, 300);
            dgvRecords.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            dgvRecords.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgvRecords.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvRecords.BackgroundColor = Color.White;
            // remove outer border so there's no visible line between grid and the action bar
            dgvRecords.BorderStyle = BorderStyle.None;
            dgvRecords.DefaultCellStyle.Font = new DrawingFont("Segoe UI", 10);
            dgvRecords.ColumnHeadersDefaultCellStyle.Font =
                new DrawingFont("Segoe UI", 10, FontStyle.Bold);
            dgvRecords.CurrentCellDirtyStateChanged += DgvRecords_CurrentCellDirtyStateChanged;
            dgvRecords.CellContentClick += DgvRecords_CellContentClick;
           

            btnGenerate = new Button();
            btnGenerate.Text = "Generate Report";
            btnGenerate.Location = new Point(30,530 + topOffset);
            btnGenerate.Size = new Size(180, 42);
            btnGenerate.BackColor = Color.FromArgb(59, 130, 246);
            btnGenerate.ForeColor = Color.White;
            btnGenerate.FlatStyle = FlatStyle.Flat;
            btnGenerate.FlatAppearance.BorderSize = 0;
            btnGenerate.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);
            btnGenerate.Click += btnGenerate_Click;

            btnExportPdf = new Button();
            btnExportPdf.Text = "Export PDF";
            btnExportPdf.Location = new Point(240, 530 + topOffset);
            btnExportPdf.Size = new Size(180, 42);
            btnExportPdf.BackColor = Color.FromArgb(99, 102, 241);
            btnExportPdf.ForeColor = Color.White;
            btnExportPdf.FlatStyle = FlatStyle.Flat;
            btnExportPdf.FlatAppearance.BorderSize = 0;
            btnExportPdf.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);
            btnExportPdf.Click += BtnExportPdf_Click;

            btnGenerateAll = new Button();
            btnGenerateAll.Text = "Generate All";
            btnGenerateAll.Location = new Point(450, 530 + topOffset);
            btnGenerateAll.Size = new Size(180, 42);
            btnGenerateAll.BackColor = Color.FromArgb(16, 185, 129);
            btnGenerateAll.ForeColor = Color.White;
            btnGenerateAll.FlatStyle = FlatStyle.Flat;
            btnGenerateAll.FlatAppearance.BorderSize = 0;
            btnGenerateAll.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);
            btnGenerateAll.Click += BtnGenerateAll_Click;

            btnSendMail = new Button();
            btnSendMail.Text = "Send Mail";
            btnSendMail.Location = new Point(660, 530 + topOffset);
            btnSendMail.Size = new Size(140, 42);
            btnSendMail.BackColor = Color.FromArgb(14, 116, 144);
            btnSendMail.ForeColor = Color.White;
            btnSendMail.FlatStyle = FlatStyle.Flat;
            btnSendMail.FlatAppearance.BorderSize = 0;
            btnSendMail.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);
            btnSendMail.Click += BtnSendMail_Click;

            // Edit Template button removed - Template Management moved to separate module under Masters -> Template


            rtbReport = new RichTextBox();

            // place report box below bottom panel; give smaller height to avoid large empty area
            rtbReport.Location = new Point(30, 630 + topOffset);

            rtbReport.Size = new Size(1220, 260);
            rtbReport.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;

            rtbReport.BackColor =
                Color.FromArgb(255, 255, 255);

            rtbReport.BorderStyle =
                BorderStyle.FixedSingle;

            rtbReport.ForeColor =
                Color.FromArgb(31, 41, 55);

            rtbReport.Font =
                new DrawingFont("Segoe UI", 10);

            this.Controls.Add(lblTitle);
            this.Controls.Add(cmbTemplates);
            this.Controls.Add(lblCompanyUnit);
            this.Controls.Add(cmbCompanyUnit);
            this.Controls.Add(btnLoad);
            this.Controls.Add(lblSearch);
            this.Controls.Add(txtSearch);
            this.Controls.Add(dgvRecords);
            this.Controls.Add(rtbReport);
            this.Controls.Add(clbCompanyUnit);
            // Pagination controls
            btnPrevPage = new Button();
            btnPrevPage.Text = "Previous";
            btnPrevPage.Location = new Point(720, 532 + topOffset);
            btnPrevPage.Size = new Size(100, 36);
            btnPrevPage.BackColor = Color.FromArgb(107, 114, 128);
            btnPrevPage.ForeColor = Color.White;
            btnPrevPage.FlatStyle = FlatStyle.Flat;
            btnPrevPage.FlatAppearance.BorderSize = 0;
            btnPrevPage.Font = new DrawingFont("Segoe UI", 9, FontStyle.Bold);
            btnPrevPage.Click += BtnPrevPage_Click;

            btnNextPage = new Button();
            btnNextPage.Text = "Next";
            btnNextPage.Location = new Point(820, 532 + topOffset);
            btnNextPage.Size = new Size(100, 36);
            btnNextPage.BackColor = Color.FromArgb(16, 185, 129);
            btnNextPage.ForeColor = Color.White;
            btnNextPage.FlatStyle = FlatStyle.Flat;
            btnNextPage.FlatAppearance.BorderSize = 0;
            btnNextPage.Font = new DrawingFont("Segoe UI", 9, FontStyle.Bold);
            btnNextPage.Click += BtnNextPage_Click;

            lblPageInfo = new Label();
            lblPageInfo.Text = "Page 0 of 0";
            lblPageInfo.Location = new Point(980, 538 + topOffset);
            lblPageInfo.AutoSize = true;
            lblPageInfo.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);

            lblRecordCount = new Label();
            lblRecordCount.Text = "Showing 0 of 0 Records";
            lblRecordCount.Location = new Point(620, 538 + topOffset);
            lblRecordCount.AutoSize = true;
            lblRecordCount.Font = new DrawingFont("Segoe UI", 10, FontStyle.Regular);
            lblRecordCount.ForeColor = Color.FromArgb(55, 65, 81);

            // separator removed to avoid visual line between buttons

            // bottom layout: left actions, center record count, right pagination using table layout
            TableLayoutPanel tblBottom = new TableLayoutPanel();
            tblBottom.Location = new Point(30, 532 + topOffset);
            tblBottom.Size = new Size(1220, 56);
            tblBottom.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Bottom;
            tblBottom.ColumnCount = 3;
            tblBottom.RowCount = 1;
            tblBottom.ColumnStyles.Clear();
            tblBottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tblBottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            tblBottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            tblBottom.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            // left: action buttons
            FlowLayoutPanel flLeft = new FlowLayoutPanel();
            flLeft.FlowDirection = FlowDirection.LeftToRight;
            flLeft.AutoSize = true;
            flLeft.WrapContents = false;
            flLeft.Dock = DockStyle.Fill;
            btnGenerate.Size = new Size(140, 38);
            btnExportPdf.Size = new Size(140, 38);
            btnGenerateAll.Size = new Size(140, 38);
            btnGenerate.Margin = new Padding(6, 9, 6, 9);
            btnExportPdf.Margin = new Padding(6, 9, 6, 9);
            btnGenerateAll.Margin = new Padding(6, 9, 6, 9);
            flLeft.Controls.Add(btnGenerate);
            flLeft.Controls.Add(btnExportPdf);
            flLeft.Controls.Add(btnGenerateAll);
            flLeft.Controls.Add(btnSendMail);

            // middle: record count centered
            Panel pnlMiddle = new Panel();
            pnlMiddle.Dock = DockStyle.Fill;
            pnlMiddle.Padding = new Padding(0, 0, 0, 0);
            lblRecordCount.TextAlign = ContentAlignment.MiddleCenter;
            lblRecordCount.Dock = DockStyle.Fill;
            lblRecordCount.AutoSize = false;
            pnlMiddle.Controls.Add(lblRecordCount);

            // right: pagination
            FlowLayoutPanel flRight = new FlowLayoutPanel();
            flRight.FlowDirection = FlowDirection.LeftToRight;
            flRight.AutoSize = true;
            flRight.WrapContents = false;
            flRight.Dock = DockStyle.Fill;
            btnPrevPage.Size = new Size(90, 36);
            btnNextPage.Size = new Size(90, 36);
            btnPrevPage.Margin = new Padding(6, 9, 6, 9);
            btnNextPage.Margin = new Padding(6, 9, 6, 9);
            lblPageInfo.Margin = new Padding(12, 12, 12, 12);
            flRight.Controls.Add(btnPrevPage);
            flRight.Controls.Add(btnNextPage);
            flRight.Controls.Add(lblPageInfo);

            tblBottom.Controls.Add(flLeft, 0, 0);
            tblBottom.Controls.Add(pnlMiddle, 1, 0);
            tblBottom.Controls.Add(flRight, 2, 0);

            this.Controls.Add(tblBottom);
        }

        private void btnLoad_Click(object sender, EventArgs e)
        {
            LoadTemplates();
            LoadRecords();
        }

        private void LoadTemplates()
        {
            using (SqlConnection con = new SqlConnection(connectionString))
            {
                string query =
                    "SELECT TemplateId, TemplateName, TemplateContent FROM Templates";

                SqlDataAdapter da = new SqlDataAdapter(query, con);

                templatesTable.Clear();
                da.Fill(templatesTable);

                cmbTemplates.DataSource = templatesTable;
                cmbTemplates.DisplayMember = "TemplateName";
                cmbTemplates.ValueMember = "TemplateId";
            }
        }

        private void LoadRecords()
        {
            using (SqlConnection con =
                new SqlConnection(connectionString))
            {
                string query =
                    "SELECT * FROM ReportRecords";

                SqlDataAdapter da =
                    new SqlDataAdapter(query, con);

                recordsTable.Clear();

                da.Fill(recordsTable);

                // Add Selected column to persist checkbox selection across pages
                if (!recordsTable.Columns.Contains("Selected"))
                {
                    recordsTable.Columns.Add("Selected", typeof(bool));
                    foreach (DataRow dr in recordsTable.Rows)
                        dr["Selected"] = false;
                }

                // set as primary key if exists
                if (recordsTable.Columns.Contains("RecordId") && (recordsTable.PrimaryKey == null || recordsTable.PrimaryKey.Length == 0))
                    recordsTable.PrimaryKey = new DataColumn[] { recordsTable.Columns["RecordId"] };

                // initialize paging and show first page
                currentPage = 1;
                BindGridWithPaging();
                dgvRecords.RowHeadersVisible = false;

                dgvRecords.Columns["RecordId"].HeaderText =
                    "Record ID";

                dgvRecords.Columns["ClientName"].HeaderText =
                    "Client Name";

                dgvRecords.Columns["ReportTitle"].HeaderText =
                    "Report Title";

                dgvRecords.Columns["ReportDate"].HeaderText =
                    "Report Date";

                dgvRecords.Columns["CreatedBy"].HeaderText =
                    "Created By";

                if (dgvRecords.Columns.Contains("MailStatus"))
                    dgvRecords.Columns["MailStatus"].HeaderText = "Mail Status";

                dgvRecords.Columns["CompanyUnit"].HeaderText =
                    "Company Unit";
                dgvRecords.Columns["RecordId"].Visible = false;
            }
        }

        private void TxtSearch_TextChanged(object sender, EventArgs e)
        {
            ApplyFilters();
        }

        private void ClbCompanyUnit_ItemCheck(
    object sender,
    ItemCheckEventArgs e)
        {
            this.BeginInvoke(new Action(() =>
            {
                ApplyFilters();
            }));
        }
        private void CmbCompanyUnit_SelectedIndexChanged(
     object sender,
     EventArgs e)
        {
            if (recordsTable.Rows.Count == 0)
                return;

            var selectedUnits =
    clbCompanyUnit.CheckedItems
    .Cast<string>()
    .ToList();

        }
         

        private void ApplyFilters()
        {
            if (recordsTable.Rows.Count == 0)
                return;

            // persist selections on current page before filters change
            SaveCurrentPageSelection();

            DataView dv = recordsTable.DefaultView;

            string searchText = txtSearch.Text.Replace("'", "''");

            var selectedUnits =
                clbCompanyUnit.CheckedItems
                .Cast<string>()
                .ToList();

            string filter = "";

            if (!string.IsNullOrWhiteSpace(searchText))
            {
                filter =
                    $"(ClientName LIKE '%{searchText}%' OR Status LIKE '%{searchText}%' OR ReportTitle LIKE '%{searchText}%')";
            }

            if (selectedUnits.Count > 0)
            {
                if (!string.IsNullOrWhiteSpace(filter))
                {
                    filter += " AND ";
                }

                string unitFilter =
                    string.Join(" OR ",
                        selectedUnits.Select(u => $"CompanyUnit = '{u}'"));

                filter += "(" + unitFilter + ")";
            }

            dv.RowFilter = filter;
            // reset to first page and bind paged view
            currentPage = 1;
            BindGridWithPaging();
        }

        private void BindGridWithPaging()
        {
            if (recordsTable.Rows.Count == 0)
            {
                dgvRecords.DataSource = null;
                lblPageInfo.Text = "Page 0 of 0";
                btnPrevPage.Enabled = false;
                btnNextPage.Enabled = false;
                lblRecordCount.Text = "Showing 0 of 0 Records";
                return;
            }

            DataView dv = recordsTable.DefaultView;
            DataTable filtered = dv.ToTable();

            int totalRecords = filtered.Rows.Count;
            totalPages = (int)Math.Ceiling(totalRecords / (double)pageSize);
            if (totalPages == 0) totalPages = 1;

            if (currentPage < 1) currentPage = 1;
            if (currentPage > totalPages) currentPage = totalPages;

            int startIndex = (currentPage - 1) * pageSize;

            DataTable pageTable = filtered.Clone();
            for (int i = startIndex; i < startIndex + pageSize && i < totalRecords; i++)
            {
                pageTable.ImportRow(filtered.Rows[i]);
            }

            // add a serial number column for display and keep RecordId hidden for mapping
            DataTable displayTable = pageTable.Copy();
            if (!displayTable.Columns.Contains("SNo"))
                displayTable.Columns.Add("SNo", typeof(int));

            for (int i = 0; i < displayTable.Rows.Count; i++)
            {
                displayTable.Rows[i]["SNo"] = startIndex + i + 1;
            }

            dgvRecords.DataSource = displayTable;

            // ensure RecordId is present but hidden
            if (dgvRecords.Columns.Contains("RecordId"))
                dgvRecords.Columns["RecordId"].Visible = false;

            // hide Selected column (we track selection in master table)
            // add a checkbox column at the end bound to Selected for visual feedback
            if (displayTable.Columns.Contains("Selected") && !dgvRecords.Columns.Contains("Selected"))
            {
                DataGridViewCheckBoxColumn c = new DataGridViewCheckBoxColumn();
                c.Name = "Selected";
                c.DataPropertyName = "Selected";
                c.HeaderText = "";
                c.Width = 40;
                c.DisplayIndex = dgvRecords.Columns.Count; // end
                dgvRecords.Columns.Add(c);
            }

            // move SNo to first column
            if (dgvRecords.Columns.Contains("SNo"))
            {
                dgvRecords.Columns["SNo"].DisplayIndex = 0;
                dgvRecords.Columns["SNo"].HeaderText = "#";
                dgvRecords.Columns["SNo"].Width = 40;
            }

            lblPageInfo.Text = $"Page {currentPage} of {totalPages}";
            btnPrevPage.Enabled = currentPage > 1;
            btnNextPage.Enabled = currentPage < totalPages;

            // update record count: visible rows on this page and total rows in the master table
            int visible = pageTable.Rows.Count;
            int total = recordsTable.Rows.Count;
            lblRecordCount.Text = $"Showing {visible} of {total} Records";
        }

        private void BtnPrevPage_Click(object sender, EventArgs e)
        {
            SaveCurrentPageSelection();
            if (currentPage > 1)
            {
                currentPage--;
                BindGridWithPaging();
            }
        }

        private void BtnNextPage_Click(object sender, EventArgs e)
        {
            SaveCurrentPageSelection();
            if (currentPage < totalPages)
            {
                currentPage++;
                BindGridWithPaging();
            }
        }

        private void BtnEditTemplate_Click(object sender, EventArgs e)
        {
            if (cmbTemplates.SelectedIndex == -1)
            {
                MessageBox.Show("Please select a template first.");
                return;
            }

            DataRowView selectedTemplate = cmbTemplates.SelectedItem as DataRowView;

            string templateId = selectedTemplate["TemplateId"].ToString();
            string templateName = selectedTemplate["TemplateName"].ToString();
            string templateContent = selectedTemplate["TemplateContent"].ToString();

            TemplateEditorForm editor =
                new TemplateEditorForm(templateId, templateName, templateContent, connectionString);

            editor.ShowDialog();

            LoadTemplates();
        }

        private void BtnSendMail_Click(object sender, EventArgs e)
        {
            if (cmbTemplates.SelectedIndex == -1)
            {
                MessageBox.Show("Please select a template.");
                return;
            }

            // persist current page checkbox states so selections across pages are honored
            SaveCurrentPageSelection();

            int selectedCount = 0;
            foreach (DataRow dr in recordsTable.Rows)
            {
                if (dr.Table.Columns.Contains("Selected") && dr.Field<bool>("Selected") == true)
                    selectedCount++;
            }

            if (selectedCount == 0)
            {
                MessageBox.Show("Please select at least one employee.");
                return;
            }

            DialogResult result = MessageBox.Show(
                "Are you sure you want to send mail to selected employee(s)?",
                "Confirm Send Mail",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (result == DialogResult.No)
                return;


            int successCount = 0;
            int failCount = 0;
            var failures = new System.Text.StringBuilder();

            using (SqlConnection con = new SqlConnection(connectionString))
            {
                con.Open();

                foreach (DataRow dr in recordsTable.Rows)
                {
                    if (!(dr.Table.Columns.Contains("Selected") && dr.Field<bool>("Selected") == true))
                        continue;

                    string email = dr.Table.Columns.Contains("Email") ? dr["Email"].ToString() : string.Empty;
                    string clientName = dr.Table.Columns.Contains("ClientName") ? dr["ClientName"].ToString() : string.Empty;
                    string reportTitle = dr.Table.Columns.Contains("ReportTitle") ? dr["ReportTitle"].ToString() : string.Empty;

                    // prefer CompanyName if present, otherwise CompanyUnit
                    string companyName = "";
                    if (dr.Table.Columns.Contains("CompanyName")) companyName = dr["CompanyName"].ToString();
                    else if (dr.Table.Columns.Contains("CompanyUnit")) companyName = dr["CompanyUnit"].ToString();

                    if (string.IsNullOrWhiteSpace(email))
                    {
                        failCount++;
                        failures.AppendLine($"(no email) RecordId={dr["RecordId"]}");
                        continue;
                    }

                    // validate email format
                    try
                    {
                        var _ = new MailAddress(email);
                    }
                    catch (Exception ex)
                    {
                        failCount++;
                        failures.AppendLine($"{email}: Invalid email ({ex.Message})");
                        continue;
                    }

                    string body =
                        "Dear " + clientName + ",\n\n" +
                        $"Your report has been generated successfully for {companyName}.\n\n" +
                        "Report Title: " + reportTitle + "\n\n" +
                        "Regards,\nNI3 Systems";

                    try
                    {
                        SendEmail(email, "NI3 Report Notification", body);

                        // update MailStatus in database for this record
                        if (dr.Table.Columns.Contains("RecordId"))
                        {
                            int recordId = Convert.ToInt32(dr["RecordId"]);
                            string query = "UPDATE ReportRecords SET MailStatus = 'Sent' WHERE RecordId = @RecordId";
                            using (SqlCommand cmd = new SqlCommand(query, con))
                            {
                                cmd.Parameters.AddWithValue("@RecordId", recordId);
                                cmd.ExecuteNonQuery();
                            }
                        }

                        successCount++;
                    }
                    catch (Exception ex)
                    {
                        failCount++;
                        failures.AppendLine($"{email}: {ex.Message}");
                    }
                }

                con.Close();
            }

            string summary = $"Mail sending completed. Successful: {successCount}, Failed: {failCount}.";
            if (failCount > 0)
            {
                summary += "\n\nFailures:\n" + failures.ToString();
                // show full details in a separate dialog so messagebox isn't cramped
                MessageBox.Show(summary, "Send Mail Results", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else
            {
                MessageBox.Show(summary, "Send Mail Results", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }

            // reload data to reflect updated MailStatus
            LoadRecords();
        }

        private void SendEmail(
            string toEmail,
            string subject,
            string body)
        {
            // use provided SMTP credentials
            var smtpUser = "demoo101113@gmail.com";
            var smtpPass = "epoiqvixlvmujmsi";

            using (var mail = new MailMessage())
            {
                mail.From = new MailAddress(smtpUser);
                mail.To.Add(toEmail);
                mail.Subject = subject;
                mail.Body = body;

                using (var smtp = new SmtpClient("smtp.gmail.com", 587))
                {
                    smtp.UseDefaultCredentials = false;
                    smtp.Credentials = new NetworkCredential(smtpUser, smtpPass);
                    smtp.DeliveryMethod = SmtpDeliveryMethod.Network;
                    smtp.EnableSsl = true;
                    smtp.Timeout = 30000; // 30s

                    smtp.Send(mail);
                }
            }
        }

        private void SaveCurrentPageSelection()
        {
            try
            {
                dgvRecords.EndEdit();
            }
            catch { }

            var pageTable = dgvRecords.DataSource as DataTable;
            if (pageTable == null) return;

            if (!pageTable.Columns.Contains("RecordId") || !recordsTable.Columns.Contains("RecordId"))
                return;

            foreach (DataRow pr in pageTable.Rows)
            {
                var id = pr["RecordId"];
                var master = recordsTable.Rows.Find(id);
                if (master != null && pageTable.Columns.Contains("Selected"))
                {
                    var val = pr["Selected"];
                    if (val == DBNull.Value || val == null)
                        master["Selected"] = false;
                    else
                    {
                        try
                        {
                            master["Selected"] = Convert.ToBoolean(val);
                        }
                        catch
                        {
                            master["Selected"] = false;
                        }
                    }
                }
            }
        }

        private void btnGenerate_Click(object sender, EventArgs e)
        {
            if (cmbTemplates.SelectedIndex == -1)
            {
                MessageBox.Show("Please select template");
                return;
            }

            // check master table for any selected rows under current filter
            bool anyChecked = recordsTable.AsEnumerable().Any(r => r.Table.Columns.Contains("Selected") && r.Field<bool>("Selected") == true && (string.IsNullOrWhiteSpace(txtSearch.Text) || r.Field<string>("ClientName").Contains(txtSearch.Text)));

            if (!anyChecked)
            {
                MessageBox.Show("Please select at least one checkbox row");
                return;
            }

            rtbReport.Clear();

            foreach (DataGridViewRow row in dgvRecords.Rows)
            {
                if (row.IsNewRow)
                    continue;

                // map to master record selection using RecordId
                if (!dgvRecords.Columns.Contains("RecordId"))
                    continue;

                var idObj = row.Cells["RecordId"].Value;
                if (idObj == null) continue;

                var master = recordsTable.Rows.Find(idObj);
                if (master == null) continue;

                bool isChecked = master.Table.Columns.Contains("Selected") && master.Field<bool>("Selected");
                if (!isChecked) continue;

                string clientName = row.Cells["ClientName"].Value.ToString();
                string reportTitle = row.Cells["ReportTitle"].Value.ToString();

                string reportDate =
                    Convert.ToDateTime(row.Cells["ReportDate"].Value)
                    .ToString("dd-MM-yyyy");

                string amount =
                    Convert.ToDecimal(row.Cells["Amount"].Value)
                    .ToString("N2");

                decimal amt =
                    Convert.ToDecimal(row.Cells["Amount"].Value);

                string category;

                if (amt < 50000)
                {
                    category = "Bonus Report";
                }
                else if (amt >= 50000 && amt <= 100000)
                {
                    category = "Hike Report";
                }
                else
                {
                    category = "Bonus + Hike Report";
                }

                string companyUnit = row.Cells["CompanyUnit"].Value.ToString();
                string status = row.Cells["Status"].Value.ToString();
                string createdBy = row.Cells["CreatedBy"].Value.ToString();

                rtbReport.SelectionAlignment = HorizontalAlignment.Center;
                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 18, FontStyle.Bold);
                rtbReport.SelectionColor =
                    Color.FromArgb(37, 99, 235);

                rtbReport.AppendText("NI3 SYSTEMS PVT. LTD.\n\n");

                rtbReport.SelectionAlignment = HorizontalAlignment.Left;
                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 11, FontStyle.Bold);
                rtbReport.SelectionColor =
                    Color.FromArgb(55, 65, 81);

                rtbReport.AppendText("Employee Details\n");

                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 10);
                rtbReport.SelectionColor = Color.Black;

                rtbReport.AppendText("\nEmployee Name : " + clientName);
                rtbReport.AppendText("\nCompany Unit  : " + companyUnit);
                rtbReport.AppendText("\nReport Title  : " + reportTitle);
                rtbReport.AppendText("\nCategory      : " + category);
                rtbReport.AppendText("\nAmount        : INR " + amount);
                rtbReport.AppendText("\nStatus        : " + status);
                rtbReport.AppendText("\nReport Date   : " + reportDate);

                rtbReport.AppendText("\n\n");

                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 11, FontStyle.Bold);
                rtbReport.SelectionColor =
                    Color.FromArgb(37, 99, 235);

                rtbReport.AppendText("System Information\n");

                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 10);
                rtbReport.SelectionColor = Color.Black;

                rtbReport.AppendText("\nGenerated By : " + createdBy);
                rtbReport.AppendText("\nGenerated Through : NI3 Dynamic Report System");
                rtbReport.AppendText("\nDocument Type : Enterprise Internal Report");

                rtbReport.AppendText("\n\n");

                rtbReport.SelectionAlignment = HorizontalAlignment.Center;
                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 9, FontStyle.Italic);
                rtbReport.SelectionColor = Color.Gray;

                rtbReport.AppendText("Confidential • Internal Company Use Only");

                rtbReport.AppendText("\n\n====================================================\n\n");
            }
        }
        private void BtnGenerateAll_Click(object sender, EventArgs e)
        {
            if (cmbTemplates.SelectedIndex == -1)
            {
                MessageBox.Show("Please select template first");
                return;
            }

            DialogResult result = MessageBox.Show(
                "Are you sure you want to generate reports for all visible records?",
                "Confirm Generate All",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (result == DialogResult.No)
            {
                return;
            }

            rtbReport.Clear();

            foreach (DataGridViewRow row in dgvRecords.Rows)
            {
                if (row.IsNewRow)
                    continue;

                string clientName = row.Cells["ClientName"].Value.ToString();
                string reportTitle = row.Cells["ReportTitle"].Value.ToString();

                string reportDate =
                    Convert.ToDateTime(row.Cells["ReportDate"].Value)
                    .ToString("dd-MM-yyyy");

                string amount =
                    Convert.ToDecimal(row.Cells["Amount"].Value)
                    .ToString("N2");

                decimal amt =
                    Convert.ToDecimal(row.Cells["Amount"].Value);

                string category;

                if (amt < 50000)
                {
                    category = "Bonus Report";
                }
                else if (amt >= 50000 && amt <= 100000)
                {
                    category = "Hike Report";
                }
                else
                {
                    category = "Bonus + Hike Report";
                }

                string companyUnit = row.Cells["CompanyUnit"].Value.ToString();
                string status = row.Cells["Status"].Value.ToString();
                string createdBy = row.Cells["CreatedBy"].Value.ToString();

                rtbReport.SelectionAlignment = HorizontalAlignment.Center;
                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 18, FontStyle.Bold);
                rtbReport.SelectionColor =
                    Color.FromArgb(37, 99, 235);

                rtbReport.AppendText("NI3 SYSTEMS PVT. LTD.\n\n");

                rtbReport.SelectionAlignment = HorizontalAlignment.Left;
                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 11, FontStyle.Bold);
                rtbReport.SelectionColor =
                    Color.FromArgb(55, 65, 81);

                rtbReport.AppendText("Employee Details\n");

                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 10);
                rtbReport.SelectionColor = Color.Black;

                rtbReport.AppendText("\nEmployee Name : " + clientName);
                rtbReport.AppendText("\nCompany Unit  : " + companyUnit);
                rtbReport.AppendText("\nReport Title  : " + reportTitle);
                rtbReport.AppendText("\nCategory      : " + category);
                rtbReport.AppendText("\nAmount        : INR " + amount);
                rtbReport.AppendText("\nStatus        : " + status);
                rtbReport.AppendText("\nReport Date   : " + reportDate);

                rtbReport.AppendText("\n\n");

                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 11, FontStyle.Bold);
                rtbReport.SelectionColor =
                    Color.FromArgb(37, 99, 235);

                rtbReport.AppendText("System Information\n");

                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 10);
                rtbReport.SelectionColor = Color.Black;

                rtbReport.AppendText("\nGenerated By : " + createdBy);
                rtbReport.AppendText("\nGenerated Through : NI3 Dynamic Report System");
                rtbReport.AppendText("\nDocument Type : Enterprise Internal Report");

                rtbReport.AppendText("\n\n");

                rtbReport.SelectionAlignment = HorizontalAlignment.Center;
                rtbReport.SelectionFont =
                    new DrawingFont("Segoe UI", 9, FontStyle.Italic);
                rtbReport.SelectionColor = Color.Gray;

                rtbReport.AppendText("Confidential • Internal Company Use Only");

                rtbReport.AppendText("\n\n====================================================\n\n");
            }

            MessageBox.Show("Reports generated successfully for all visible records.");
        }
        private void BtnExportPdf_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(rtbReport.Text))
            {
                MessageBox.Show("Generate report first");
                return;
            }

            SaveFileDialog save = new SaveFileDialog();
            save.Filter = "PDF Files|*.pdf";
            save.Title = "Save Report PDF";
            save.FileName = "DynamicReport.pdf";

            if (save.ShowDialog() == DialogResult.OK)
            {
                Document doc = new Document(PageSize.A4);

                PdfWriter.GetInstance(
                    doc,
                    new FileStream(save.FileName, FileMode.Create));

                doc.Open();

                Paragraph title = new Paragraph(
                    "Dynamic Report",
                    FontFactory.GetFont(FontFactory.HELVETICA_BOLD, 20));

                title.Alignment = Element.ALIGN_CENTER;
                title.SpacingAfter = 20f;

                doc.Add(title);

                Paragraph content = new Paragraph(
                    rtbReport.Text,
                    FontFactory.GetFont(FontFactory.HELVETICA, 12));

                doc.Add(content);
                doc.Close();

                MessageBox.Show("PDF Exported Successfully");
            }
        }
    }
}
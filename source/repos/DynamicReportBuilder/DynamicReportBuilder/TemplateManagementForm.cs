using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using DrawingFont = System.Drawing.Font;

namespace DynamicReportBuilder
{
    public class TemplateManagementForm : Form
    {
        private string connectionString;
        private TextBox txtSearchName;
        private ComboBox cmbEntity;
        private Button btnSearch;
        private DataGridView dgvTemplates;
        private BindingSource bs = new BindingSource();
        private DataTable templates = new DataTable();
        // master table holds all records; pageTable holds current page rows
        private DataTable templatesFull = new DataTable();
        private DataTable pageTable = new DataTable();
        private int pageSize = 5;
        private int currentPage = 1;
        private int totalPages = 1;
        private Button btnPrev;
        private Button btnNext;
        private Label lblPageNumber;
        private Button btnSaveChanges;
        private Label lblRecordCount;

        public TemplateManagementForm(string connectionString)
        {
            this.connectionString = connectionString;
            // initialize form components
            InitializeComponent();

            // additional UI creation hook (kept for consistency)
            CreateUI();

            // load dropdowns and data
            LoadEntities();
            LoadTemplates();
        }

        private void DgvTemplates_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            // when a cell in the current page is edited, copy its values back to templatesFull
            if (e.RowIndex < 0) return;
            if (pageTable == null || templatesFull == null) return;

            try
            {
                var editedRow = pageTable.Rows[e.RowIndex];
                // determine global index using SrNo
                int globalIndex = 0;
                if (editedRow.Table.Columns.Contains("SrNo") && int.TryParse(editedRow["SrNo"].ToString(), out int s))
                    globalIndex = s - 1; // zero-based

                if (globalIndex >= 0 && globalIndex < templatesFull.Rows.Count)
                {
                    var dest = templatesFull.Rows[globalIndex];
                    // copy editable columns
                    string[] editable = new[] { "Subject", "FromEmail", "ToEmail", "CC", "BCC", "IncludeSection", "Status" };
                    foreach (var col in editable)
                    {
                        if (editedRow.Table.Columns.Contains(col) && templatesFull.Columns.Contains(col))
                            dest[col] = editedRow[col] ?? DBNull.Value;
                    }
                }
            }
            catch { /* ignore sync errors */ }
        }

        private void BindPage()
        {
            if (templatesFull == null) return;

            // clear and import rows for current page
            pageTable.Rows.Clear();

            int total = templatesFull.Rows.Count;
            int start = (currentPage - 1) * pageSize;
            int end = Math.Min(start + pageSize, total);

            for (int i = start; i < end; i++)
            {
                var src = templatesFull.Rows[i];
                var dest = pageTable.NewRow();
                dest.ItemArray = src.ItemArray.Clone() as object[];
                pageTable.Rows.Add(dest);
            }

            // ensure SrNo shows overall numbering
            for (int i = 0; i < pageTable.Rows.Count; i++)
            {
                int globalIndex = start + i + 1;
                pageTable.Rows[i]["SrNo"] = globalIndex;
            }

            lblPageNumber.Text = $"Page {currentPage} of {totalPages}";
            int showingFrom = (pageTable.Rows.Count == 0) ? 0 : start + 1;
            int showingTo = start + pageTable.Rows.Count;
            lblRecordCount.Text = $"Showing {showingFrom} to {showingTo} of {total} entries";
        }

        // kept for constructor ordering; current InitializeComponent builds UI already
        private void CreateUI()
        {
            // No-op: UI is created in InitializeComponent. This method ensures constructor order.
        }

        private void InitializeComponent()
        {
            this.Text = "Template Management";
            this.Size = new Size(1350, 800);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new DrawingFont("Segoe UI", 9);

            // breadcrumb + title
            Label lblBreadcrumb = new Label();
            lblBreadcrumb.Text = "Home / Master / Template";
            lblBreadcrumb.AutoSize = true;
            lblBreadcrumb.Location = new Point(16, 12);
            lblBreadcrumb.Font = new DrawingFont("Segoe UI", 9);

            Label lblTitle = new Label();
            lblTitle.Text = "Template Search";
            lblTitle.AutoSize = true;
            lblTitle.Location = new Point(16, 36);
            lblTitle.Font = new DrawingFont("Segoe UI", 14, FontStyle.Bold);

            // filters
            Label lblName = new Label();
            lblName.Text = "Template Name";
            lblName.Location = new Point(16, 76);
            lblName.AutoSize = true;

            txtSearchName = new TextBox();
            txtSearchName.Location = new Point(120, 72);
            txtSearchName.Size = new Size(360, 28);


            Label lblEntity = new Label();
            lblEntity.Text = "Entity";
            lblEntity.Location = new Point(500, 76);
            lblEntity.AutoSize = true;

            cmbEntity = new ComboBox();
            cmbEntity.Location = new Point(560, 72);
            cmbEntity.Size = new Size(200, 28);

            btnSearch = new Button();
            btnSearch.Text = "Search";
            btnSearch.Location = new Point(780, 72);
            btnSearch.Size = new Size(90, 30);
            btnSearch.BackColor = Color.FromArgb(153, 27, 27);
            btnSearch.ForeColor = Color.White;
            btnSearch.FlatStyle = FlatStyle.Flat;
            btnSearch.Click += (s, e) => { currentPage = 1; LoadTemplates(); };

            // grid
            dgvTemplates = new DataGridView();
            dgvTemplates.Location = new Point(16, 120);
            dgvTemplates.Size = new Size(1280, 540);
            dgvTemplates.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            dgvTemplates.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgvTemplates.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvTemplates.AllowUserToAddRows = false;
            dgvTemplates.AllowUserToDeleteRows = false;
            dgvTemplates.EditMode = DataGridViewEditMode.EditOnEnter;
            dgvTemplates.BackgroundColor = Color.White;
            dgvTemplates.EnableHeadersVisualStyles = false;
            dgvTemplates.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(245, 245, 245);
            dgvTemplates.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(51, 51, 51);
            dgvTemplates.ColumnHeadersDefaultCellStyle.Font = new DrawingFont("Segoe UI", 9, FontStyle.Bold);
            dgvTemplates.RowHeadersVisible = false;
            dgvTemplates.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(250, 250, 250);

            btnSaveChanges = new Button();
            btnSaveChanges.Text = "Save Changes";
            btnSaveChanges.Location = new Point(1160, 680);
            btnSaveChanges.Size = new Size(150, 36);
            btnSaveChanges.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnSaveChanges.BackColor = Color.FromArgb(16, 185, 129);
            btnSaveChanges.ForeColor = Color.White;
            btnSaveChanges.FlatStyle = FlatStyle.Flat;
            btnSaveChanges.Click += BtnSaveChanges_Click;

            // pagination controls
            btnPrev = new Button();
            btnPrev.Text = "<<";
            btnPrev.Location = new Point(1040, 680);
            btnPrev.Size = new Size(40, 36);
            btnPrev.BackColor = Color.White;
            btnPrev.FlatStyle = FlatStyle.Flat;
            btnPrev.Click += (s, e) => { if (currentPage > 1) { currentPage--; BindPage(); } };

            btnNext = new Button();
            btnNext.Text = ">>";
            btnNext.Location = new Point(1100, 680);
            btnNext.Size = new Size(40, 36);
            btnNext.BackColor = Color.White;
            btnNext.FlatStyle = FlatStyle.Flat;
            btnNext.Click += (s, e) => { if (currentPage < totalPages) { currentPage++; BindPage(); } };

            lblPageNumber = new Label();
            lblPageNumber.AutoSize = true;
            lblPageNumber.Location = new Point(1086, 665);
            lblPageNumber.Font = new DrawingFont("Segoe UI", 9);
            lblPageNumber.Text = "";

            // record count label
            lblRecordCount = new Label();
            lblRecordCount.AutoSize = true;
            lblRecordCount.Location = new Point(16, 670);
            lblRecordCount.Font = new DrawingFont("Segoe UI", 9);
            this.Controls.Add(lblRecordCount);

            this.Controls.Add(lblBreadcrumb);
            this.Controls.Add(lblTitle);
            this.Controls.Add(lblName);
            this.Controls.Add(txtSearchName);
            this.Controls.Add(lblEntity);
            this.Controls.Add(cmbEntity);
            this.Controls.Add(btnSearch);
            this.Controls.Add(dgvTemplates);
            this.Controls.Add(btnSaveChanges);
            this.Controls.Add(btnPrev);
            this.Controls.Add(btnNext);
            this.Controls.Add(lblPageNumber);
        }

        private void LoadEntities()
        {
            // For demo, populate with company units from main app or static list
            cmbEntity.Items.Clear();
            cmbEntity.Items.Add("All");
            cmbEntity.Items.Add("NI3SYS001");
            cmbEntity.Items.Add("NI3SYS002");
            cmbEntity.Items.Add("NI3SYS003");
            cmbEntity.SelectedIndex = 0;
        }

        private void LoadTemplates()
        {
            try
            {
                // ensure grid is initialized
                if (dgvTemplates == null)
                {
                    MessageBox.Show("Template grid is not initialized.");
                    return;
                }
                // ensure any pending edits are committed
                try { dgvTemplates.EndEdit(); } catch { }
                // copy current page edits into templatesFull
                try
                {
                    if (pageTable != null && templatesFull != null)
                    {
                        for (int i = 0; i < pageTable.Rows.Count; i++)
                        {
                            int globalIdx = 0;
                            var r = pageTable.Rows[i];
                            if (r.Table.Columns.Contains("SrNo") && int.TryParse(Convert.ToString(r["SrNo"]), out int s))
                                globalIdx = s - 1;
                            if (globalIdx >= 0 && globalIdx < templatesFull.Rows.Count)
                            {
                                var dest = templatesFull.Rows[globalIdx];
                                string[] editable = new[] { "Subject", "FromEmail", "ToEmail", "CC", "BCC", "IncludeSection", "Status" };
                                foreach (var col in editable)
                                {
                                    if (r.Table.Columns.Contains(col) && templatesFull.Columns.Contains(col))
                                        dest[col] = r[col] ?? DBNull.Value;
                                }
                            }
                        }
                    }
                }
                catch { }

                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();
                    string query = "SELECT TemplateId, Entity, TemplateName, Subject, FromEmail, ToEmail, CC, BCC, IncludeSection, Status FROM Templates";

                    // apply filters
                    string where = "";
                    if (txtSearchName != null && !string.IsNullOrWhiteSpace(txtSearchName.Text))
                        where += " AND TemplateName LIKE @Name";
                    if (cmbEntity != null && cmbEntity.SelectedItem != null && cmbEntity.SelectedItem.ToString() != "All")
                        where += " AND Entity = @Entity";

                    if (!string.IsNullOrWhiteSpace(where))
                        query += " WHERE 1=1 " + where;

                    using (SqlCommand cmd = new SqlCommand(query, con))
                    {
                        if (txtSearchName != null && !string.IsNullOrWhiteSpace(txtSearchName.Text))
                            cmd.Parameters.AddWithValue("@Name", "%" + txtSearchName.Text + "%");
                        if (cmbEntity != null && cmbEntity.SelectedItem != null && cmbEntity.SelectedItem.ToString() != "All")
                            cmd.Parameters.AddWithValue("@Entity", cmbEntity.SelectedItem.ToString());

                        SqlDataAdapter da = new SqlDataAdapter(cmd);
                        // master data
                        templatesFull = new DataTable();
                        da.Fill(templatesFull);

                        // add SrNo column to master
                        if (!templatesFull.Columns.Contains("SrNo"))
                            templatesFull.Columns.Add("SrNo", typeof(int));

                        for (int i = 0; i < templatesFull.Rows.Count; i++)
                            templatesFull.Rows[i]["SrNo"] = i + 1;

                        // compute paging
                        int total = templatesFull.Rows.Count;
                        totalPages = (int)Math.Ceiling(total / (double)pageSize);
                        if (totalPages == 0) totalPages = 1;
                        if (currentPage < 1) currentPage = 1;
                        if (currentPage > totalPages) currentPage = totalPages;

                        // prepare page table schema same as master
                        pageTable = templatesFull.Clone();
                        bs.DataSource = pageTable;
                        dgvTemplates.AutoGenerateColumns = false;
                        dgvTemplates.Columns.Clear();
                        dgvTemplates.DataSource = bs;

                        BindPage();

                        // Build explicit columns in order: Edit, SrNo, Entity, TemplateName, Subject, From, To, CC, BCC, Include, Status, TemplateId(hidden)
                        var editCol = new DataGridViewButtonColumn();
                        editCol.Name = "Edit";
                        editCol.HeaderText = "Edit";
                        editCol.Text = "✎";
                        editCol.UseColumnTextForButtonValue = true;
                        editCol.Width = 40;
                        dgvTemplates.Columns.Add(editCol);

                        var snoCol = new DataGridViewTextBoxColumn();
                        snoCol.Name = "SrNo";
                        snoCol.HeaderText = "Sr No";
                        snoCol.DataPropertyName = "SrNo";
                        snoCol.ReadOnly = true;
                        snoCol.Width = 60;
                        dgvTemplates.Columns.Add(snoCol);

                        var entCol = new DataGridViewTextBoxColumn();
                        entCol.Name = "Entity";
                        entCol.HeaderText = "Entity";
                        entCol.DataPropertyName = "Entity";
                        entCol.ReadOnly = true;
                        dgvTemplates.Columns.Add(entCol);

                        var nameCol = new DataGridViewTextBoxColumn();
                        nameCol.Name = "TemplateName";
                        nameCol.HeaderText = "Template Name / Format";
                        nameCol.DataPropertyName = "TemplateName";
                        nameCol.ReadOnly = true;
                        nameCol.FillWeight = 200;
                        dgvTemplates.Columns.Add(nameCol);

                        var subjCol = new DataGridViewTextBoxColumn();
                        subjCol.Name = "Subject";
                        subjCol.HeaderText = "Subject";
                        subjCol.DataPropertyName = "Subject";
                        subjCol.FillWeight = 150;
                        dgvTemplates.Columns.Add(subjCol);

                        var fromCol = new DataGridViewTextBoxColumn();
                        fromCol.Name = "FromEmail";
                        fromCol.HeaderText = "From";
                        fromCol.DataPropertyName = "FromEmail";
                        dgvTemplates.Columns.Add(fromCol);

                        var toCol = new DataGridViewTextBoxColumn();
                        toCol.Name = "ToEmail";
                        toCol.HeaderText = "To";
                        toCol.DataPropertyName = "ToEmail";
                        dgvTemplates.Columns.Add(toCol);

                        var ccCol = new DataGridViewTextBoxColumn();
                        ccCol.Name = "CC";
                        ccCol.HeaderText = "CC";
                        ccCol.DataPropertyName = "CC";
                        dgvTemplates.Columns.Add(ccCol);

                        var bccCol = new DataGridViewTextBoxColumn();
                        bccCol.Name = "BCC";
                        bccCol.HeaderText = "BCC";
                        bccCol.DataPropertyName = "BCC";
                        dgvTemplates.Columns.Add(bccCol);

                        var incCol = new DataGridViewTextBoxColumn();
                        incCol.Name = "IncludeSection";
                        incCol.HeaderText = "Include";
                        incCol.DataPropertyName = "IncludeSection";
                        dgvTemplates.Columns.Add(incCol);

                        var statusCol = new DataGridViewComboBoxColumn();
                        statusCol.Name = "Status";
                        statusCol.HeaderText = "Status";
                        statusCol.DataPropertyName = "Status";
                        statusCol.Items.AddRange(new string[] { "Active", "Inactive" });
                        dgvTemplates.Columns.Add(statusCol);

                        var idCol = new DataGridViewTextBoxColumn();
                        idCol.Name = "TemplateId";
                        idCol.DataPropertyName = "TemplateId";
                        idCol.Visible = false;
                        dgvTemplates.Columns.Add(idCol);

                        // set editable columns
                        string[] editable = new[] { "Subject", "FromEmail", "ToEmail", "CC", "BCC", "IncludeSection" };
                        foreach (var c in editable)
                        {
                            if (dgvTemplates.Columns.Contains(c))
                                dgvTemplates.Columns[c].ReadOnly = false;
                        }

                        dgvTemplates.CellClick -= DgvTemplates_CellClick;
                        dgvTemplates.CellClick += DgvTemplates_CellClick;
                        dgvTemplates.CellEndEdit -= DgvTemplates_CellEndEdit;
                        dgvTemplates.CellEndEdit += DgvTemplates_CellEndEdit;

                        // record count is updated in BindPage
                    }

                    con.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading templates: " + ex.Message);
            }
        }

        private void DgvTemplates_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            if (dgvTemplates.Columns[e.ColumnIndex].Name == "Edit")
            {
                // open editor for full content
                var idCell = dgvTemplates.Rows[e.RowIndex].Cells["TemplateId"];
                var nameCell = dgvTemplates.Rows[e.RowIndex].Cells["TemplateName"];
                var contentCell = dgvTemplates.Columns.Contains("TemplateContent") ? dgvTemplates.Rows[e.RowIndex].Cells["TemplateContent"] : null;

                string id = idCell?.Value?.ToString() ?? string.Empty;
                string name = nameCell?.Value?.ToString() ?? string.Empty;
                string content = contentCell?.Value?.ToString() ?? string.Empty;

                TemplateEditorForm editor = new TemplateEditorForm(id, name, content, connectionString);
                editor.ShowDialog();

                LoadTemplates();
            }
        }

        private void BtnSaveChanges_Click(object sender, EventArgs e)
        {
            // persist changes back to DB
            try
            {
                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();

                    foreach (DataRow dr in templatesFull.Rows)
                    {
                        if (dr["TemplateId"] == DBNull.Value) continue;

                        // validation per spec
                        string subject = dr.Table.Columns.Contains("Subject") ? Convert.ToString(dr["Subject"]) : string.Empty;
                        string fromEmail = dr.Table.Columns.Contains("FromEmail") ? Convert.ToString(dr["FromEmail"]) : string.Empty;
                        string status = dr.Table.Columns.Contains("Status") ? Convert.ToString(dr["Status"]) : string.Empty;

                        if (string.IsNullOrWhiteSpace(subject))
                        {
                            MessageBox.Show("Subject cannot be empty.");
                            return;
                        }

                        if (string.IsNullOrWhiteSpace(fromEmail))
                        {
                            MessageBox.Show("From email cannot be empty.");
                            return;
                        }

                        if (string.IsNullOrWhiteSpace(status))
                        {
                            MessageBox.Show("Status cannot be empty.");
                            return;
                        }

                        string query = @"
UPDATE Templates
SET
Subject = @Subject,
FromEmail = @FromEmail,
ToEmail = @ToEmail,
CC = @CC,
BCC = @BCC,
IncludeSection = @IncludeSection,
Status = @Status
WHERE TemplateId = @TemplateId";

                        using (SqlCommand cmd = new SqlCommand(query, con))
                        {
                            cmd.Parameters.AddWithValue("@Subject", subject);
                            cmd.Parameters.AddWithValue("@FromEmail", fromEmail);
                            cmd.Parameters.AddWithValue("@ToEmail", dr.Table.Columns.Contains("ToEmail") ? Convert.ToString(dr["ToEmail"]) : string.Empty);
                            cmd.Parameters.AddWithValue("@CC", dr.Table.Columns.Contains("CC") ? Convert.ToString(dr["CC"]) : string.Empty);
                            cmd.Parameters.AddWithValue("@BCC", dr.Table.Columns.Contains("BCC") ? Convert.ToString(dr["BCC"]) : string.Empty);
                            cmd.Parameters.AddWithValue("@IncludeSection", dr.Table.Columns.Contains("IncludeSection") ? Convert.ToString(dr["IncludeSection"]) : string.Empty);
                            cmd.Parameters.AddWithValue("@Status", status);
                            cmd.Parameters.AddWithValue("@TemplateId", dr["TemplateId"]);

                            cmd.ExecuteNonQuery();
                        }
                    }

                    con.Close();
                }

                MessageBox.Show("Templates updated successfully.");
                LoadTemplates();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error saving templates: " + ex.Message);
            }
        }
    }
}

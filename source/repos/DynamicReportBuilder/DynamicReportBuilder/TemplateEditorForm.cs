using System;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Windows.Forms;
using DrawingFont = System.Drawing.Font;

namespace DynamicReportBuilder
{
    public class TemplateEditorForm : Form
    {
        string templateId;
        string connectionString;

        TextBox txtTemplateName;
        TextBox txtSubject;
        TextBox txtCC;
        RichTextBox rtbContent;
        Button btnSave;
        Button btnCancel;

        public TemplateEditorForm(string templateId, string name, string content, string connectionString)
        {
            this.templateId = templateId;
            this.connectionString = connectionString;

            InitializeComponent();

            txtTemplateName.Text = name;
            rtbContent.Text = content;

            LoadAdditionalFields();
        }

        private void InitializeComponent()
        {
            this.Text = "Edit Template";
            this.Size = new Size(820, 620);
            this.StartPosition = FormStartPosition.CenterParent;

            var tbl = new TableLayoutPanel();
            tbl.Dock = DockStyle.Fill;
            tbl.Padding = new Padding(12);
            tbl.ColumnCount = 2;
            tbl.RowCount = 5;
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150F));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            tbl.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
            tbl.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
            tbl.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
            tbl.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            tbl.RowStyles.Add(new RowStyle(SizeType.Absolute, 60F));

            Label lblName = new Label();
            lblName.Text = "Template Name";
            lblName.Dock = DockStyle.Fill;
            lblName.TextAlign = ContentAlignment.MiddleLeft;
            lblName.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);

            txtTemplateName = new TextBox();
            txtTemplateName.Dock = DockStyle.Fill;
            txtTemplateName.Font = new DrawingFont("Segoe UI", 10);

            Label lblSubject = new Label();
            lblSubject.Text = "Subject";
            lblSubject.Dock = DockStyle.Fill;
            lblSubject.TextAlign = ContentAlignment.MiddleLeft;
            lblSubject.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);

            txtSubject = new TextBox();
            txtSubject.Dock = DockStyle.Fill;
            txtSubject.Font = new DrawingFont("Segoe UI", 10);

            Label lblCC = new Label();
            lblCC.Text = "CC";
            lblCC.Dock = DockStyle.Fill;
            lblCC.TextAlign = ContentAlignment.MiddleLeft;
            lblCC.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);

            txtCC = new TextBox();
            txtCC.Dock = DockStyle.Fill;
            txtCC.Font = new DrawingFont("Segoe UI", 10);

            Label lblContent = new Label();
            lblContent.Text = "Template Content";
            lblContent.Dock = DockStyle.Fill;
            lblContent.TextAlign = ContentAlignment.MiddleLeft;
            lblContent.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);

            rtbContent = new RichTextBox();
            rtbContent.Dock = DockStyle.Fill;
            rtbContent.Font = new DrawingFont("Segoe UI", 10);

            btnSave = new Button();
            btnSave.Text = "Save";
            btnSave.Size = new Size(100, 36);
            btnSave.BackColor = Color.FromArgb(16, 185, 129);
            btnSave.ForeColor = Color.White;
            btnSave.FlatStyle = FlatStyle.Flat;
            btnSave.FlatAppearance.BorderSize = 0;
            btnSave.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);
            btnSave.Click += BtnSave_Click;

            btnCancel = new Button();
            btnCancel.Text = "Cancel";
            btnCancel.Size = new Size(100, 36);
            btnCancel.BackColor = Color.FromArgb(107, 114, 128);
            btnCancel.ForeColor = Color.White;
            btnCancel.FlatStyle = FlatStyle.Flat;
            btnCancel.FlatAppearance.BorderSize = 0;
            btnCancel.Font = new DrawingFont("Segoe UI", 10, FontStyle.Bold);
            btnCancel.Click += (s, e) => this.Close();

            // add controls to table
            tbl.Controls.Add(lblName, 0, 0);
            tbl.Controls.Add(txtTemplateName, 1, 0);
            tbl.Controls.Add(lblSubject, 0, 1);
            tbl.Controls.Add(txtSubject, 1, 1);
            tbl.Controls.Add(lblCC, 0, 2);
            tbl.Controls.Add(txtCC, 1, 2);
            tbl.Controls.Add(lblContent, 0, 3);
            tbl.Controls.Add(rtbContent, 1, 3);

            // buttons panel
            FlowLayoutPanel fl = new FlowLayoutPanel();
            fl.FlowDirection = FlowDirection.RightToLeft;
            fl.Dock = DockStyle.Fill;
            fl.Padding = new Padding(0, 10, 0, 0);
            fl.Controls.Add(btnCancel);
            fl.Controls.Add(btnSave);

            tbl.Controls.Add(fl, 0, 4);
            tbl.SetColumnSpan(fl, 2);

            this.Controls.Add(tbl);
        }

        private void LoadAdditionalFields()
        {
            // load subject and cc if present in DB
            try
            {
                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();
                    string query = "SELECT Subject, CC FROM Templates WHERE TemplateId = @TemplateId";
                    using (SqlCommand cmd = new SqlCommand(query, con))
                    {
                        cmd.Parameters.AddWithValue("@TemplateId", templateId);
                        using (SqlDataReader rdr = cmd.ExecuteReader())
                        {
                            if (rdr.Read())
                            {
                                txtSubject.Text = rdr["Subject"] != DBNull.Value ? rdr["Subject"].ToString() : string.Empty;
                                txtCC.Text = rdr["CC"] != DBNull.Value ? rdr["CC"].ToString() : string.Empty;
                            }
                        }
                    }
                    con.Close();
                }
            }
            catch { }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtTemplateName.Text))
            {
                MessageBox.Show("Template name cannot be empty.");
                return;
            }

            if (string.IsNullOrWhiteSpace(rtbContent.Text))
            {
                MessageBox.Show("Template content cannot be empty.");
                return;
            }

            try
            {
                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();
                    string query = "UPDATE Templates SET TemplateName = @Name, TemplateContent = @Content, Subject = @Subject, CC = @CC WHERE TemplateId = @TemplateId";
                    using (SqlCommand cmd = new SqlCommand(query, con))
                    {
                        cmd.Parameters.AddWithValue("@Name", txtTemplateName.Text);
                        cmd.Parameters.AddWithValue("@Content", rtbContent.Text);
                        cmd.Parameters.AddWithValue("@Subject", txtSubject.Text ?? string.Empty);
                        cmd.Parameters.AddWithValue("@CC", txtCC.Text ?? string.Empty);
                        cmd.Parameters.AddWithValue("@TemplateId", templateId);

                        int rows = cmd.ExecuteNonQuery();
                        if (rows > 0)
                        {
                            MessageBox.Show("Template updated successfully.");
                            this.Close();
                        }
                        else
                        {
                            MessageBox.Show("Template update failed.");
                        }
                    }
                    con.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error updating template: " + ex.Message);
            }
        }
    }
}

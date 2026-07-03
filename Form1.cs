using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;

namespace BudgetMateApp
{
    public partial class Form1 : Form
    {
        private readonly List<Transaction> transactions = new List<Transaction>();
        private readonly string filePath = Path.Combine(Application.StartupPath, "transactions.txt");

        private ComboBox cmbType = null!;
        private TextBox txtDescription = null!;
        private TextBox txtCategory = null!;
        private TextBox txtAmount = null!;
        private DataGridView dgvTransactions = null!;

        private Label lblIncome = null!;
        private Label lblExpense = null!;
        private Label lblBalance = null!;

        public Form1()
        {
            BuildInterface();
            LoadTransactions();
            RefreshTable();
            UpdateSummary();
        }

        private void BuildInterface()
        {
            Text = "BudgetMate - Income & Expense Tracker";
            Size = new Size(1000, 650);
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(900, 600);
            BackColor = Color.FromArgb(245, 247, 250);
            Font = new Font("Segoe UI", 10);

            Label title = new Label
            {
                Text = "BudgetMate",
                Font = new Font("Segoe UI", 24, FontStyle.Bold),
                ForeColor = Color.FromArgb(20, 30, 45),
                AutoSize = true,
                Location = new Point(35, 25)
            };
            Controls.Add(title);

            Label subtitle = new Label
            {
                Text = "Income && Expense Tracker",
                Font = new Font("Segoe UI", 10, FontStyle.Regular),
                ForeColor = Color.Gray,
                AutoSize = true,
                Location = new Point(40, 75)
            };
            Controls.Add(subtitle);

            GroupBox inputBox = new GroupBox
            {
                Text = "Add Transaction",
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Location = new Point(35, 110),
                Size = new Size(915, 125),
                BackColor = Color.White
            };
            Controls.Add(inputBox);

            Label lblTypeTitle = new Label
            {
                Text = "Type",
                Location = new Point(20, 35),
                AutoSize = true
            };
            inputBox.Controls.Add(lblTypeTitle);

            cmbType = new ComboBox
            {
                Location = new Point(20, 60),
                Size = new Size(130, 28),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            cmbType.Items.Add("Income");
            cmbType.Items.Add("Expense");
            cmbType.SelectedIndex = 0;
            inputBox.Controls.Add(cmbType);

            Label lblDescriptionTitle = new Label
            {
                Text = "Description",
                Location = new Point(170, 35),
                AutoSize = true
            };
            inputBox.Controls.Add(lblDescriptionTitle);

            txtDescription = new TextBox
            {
                Location = new Point(170, 60),
                Size = new Size(210, 28)
            };
            inputBox.Controls.Add(txtDescription);

            Label lblCategoryTitle = new Label
            {
                Text = "Category",
                Location = new Point(400, 35),
                AutoSize = true
            };
            inputBox.Controls.Add(lblCategoryTitle);

            txtCategory = new TextBox
            {
                Location = new Point(400, 60),
                Size = new Size(150, 28)
            };
            inputBox.Controls.Add(txtCategory);

            Label lblAmountTitle = new Label
            {
                Text = "Amount",
                Location = new Point(570, 35),
                AutoSize = true
            };
            inputBox.Controls.Add(lblAmountTitle);

            txtAmount = new TextBox
            {
                Location = new Point(570, 60),
                Size = new Size(120, 28)
            };
            inputBox.Controls.Add(txtAmount);

            Button btnAdd = new Button
            {
                Text = "Add",
                Location = new Point(720, 55),
                Size = new Size(85, 36),
                BackColor = Color.FromArgb(40, 167, 69),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnAdd.FlatAppearance.BorderSize = 0;
            btnAdd.Click += BtnAdd_Click;
            inputBox.Controls.Add(btnAdd);

            Button btnDelete = new Button
            {
                Text = "Delete",
                Location = new Point(820, 55),
                Size = new Size(85, 36),
                BackColor = Color.FromArgb(220, 53, 69),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnDelete.FlatAppearance.BorderSize = 0;
            btnDelete.Click += BtnDelete_Click;
            inputBox.Controls.Add(btnDelete);

            dgvTransactions = new DataGridView
            {
                Location = new Point(35, 260),
                Size = new Size(915, 260),
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                AutoGenerateColumns = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                EnableHeadersVisualStyles = false,
                ColumnHeadersHeight = 35
            };

            dgvTransactions.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10, FontStyle.Bold);
            dgvTransactions.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(240, 240, 240);
            dgvTransactions.ColumnHeadersDefaultCellStyle.ForeColor = Color.Black;
            dgvTransactions.DefaultCellStyle.Font = new Font("Segoe UI", 10);

            dgvTransactions.Columns.Add(new DataGridViewTextBoxColumn
            {
                HeaderText = "Type",
                DataPropertyName = "Type",
                FillWeight = 90
            });

            dgvTransactions.Columns.Add(new DataGridViewTextBoxColumn
            {
                HeaderText = "Description",
                DataPropertyName = "Description",
                FillWeight = 160
            });

            dgvTransactions.Columns.Add(new DataGridViewTextBoxColumn
            {
                HeaderText = "Category",
                DataPropertyName = "Category",
                FillWeight = 120
            });

            dgvTransactions.Columns.Add(new DataGridViewTextBoxColumn
            {
                HeaderText = "Amount",
                DataPropertyName = "Amount",
                FillWeight = 100
            });

            dgvTransactions.Columns.Add(new DataGridViewTextBoxColumn
            {
                HeaderText = "Date",
                DataPropertyName = "Date",
                FillWeight = 140,
                DefaultCellStyle = new DataGridViewCellStyle
                {
                    Format = "yyyy-MM-dd HH:mm"
                }
            });

            Controls.Add(dgvTransactions);

            Panel summaryPanel = new Panel
            {
                Location = new Point(35, 545),
                Size = new Size(915, 60),
                BackColor = Color.White
            };
            Controls.Add(summaryPanel);

            lblIncome = new Label
            {
                Text = "Income: 0",
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                ForeColor = Color.FromArgb(40, 167, 69),
                Location = new Point(20, 20),
                AutoSize = true
            };
            summaryPanel.Controls.Add(lblIncome);

            lblExpense = new Label
            {
                Text = "Expense: 0",
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                ForeColor = Color.FromArgb(220, 53, 69),
                Location = new Point(330, 20),
                AutoSize = true
            };
            summaryPanel.Controls.Add(lblExpense);

            lblBalance = new Label
            {
                Text = "Balance: 0",
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                ForeColor = Color.FromArgb(0, 123, 255),
                Location = new Point(650, 20),
                AutoSize = true
            };
            summaryPanel.Controls.Add(lblBalance);
        }

        private void BtnAdd_Click(object? sender, EventArgs e)
        {
            string type = cmbType.Text;
            string description = txtDescription.Text.Trim();
            string category = txtCategory.Text.Trim();
            string amountText = txtAmount.Text.Trim().Replace(",", ".");

            if (description == "" || category == "" || amountText == "")
            {
                MessageBox.Show(
                    "Please fill in all fields.",
                    "Warning",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
                return;
            }

            bool isValidAmount = decimal.TryParse(
                amountText,
                NumberStyles.Number,
                CultureInfo.InvariantCulture,
                out decimal amount
            );

            if (!isValidAmount || amount <= 0)
            {
                MessageBox.Show(
                    "Please enter a valid amount.",
                    "Warning",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
                return;
            }

            Transaction transaction = new Transaction
            {
                Type = type,
                Description = CleanText(description),
                Category = CleanText(category),
                Amount = amount,
                Date = DateTime.Now
            };

            transactions.Add(transaction);

            SaveTransactions();
            RefreshTable();
            UpdateSummary();
            ClearInputs();
        }

        private void BtnDelete_Click(object? sender, EventArgs e)
        {
            if (dgvTransactions.SelectedRows.Count == 0)
            {
                MessageBox.Show(
                    "Please select a transaction to delete.",
                    "Warning",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
                return;
            }

            Transaction? selectedTransaction =
                dgvTransactions.SelectedRows[0].DataBoundItem as Transaction;

            if (selectedTransaction == null)
            {
                return;
            }

            DialogResult result = MessageBox.Show(
                "Are you sure you want to delete this transaction?",
                "Delete Transaction",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );

            if (result == DialogResult.Yes)
            {
                transactions.Remove(selectedTransaction);

                SaveTransactions();
                RefreshTable();
                UpdateSummary();
            }
        }

        private void RefreshTable()
        {
            dgvTransactions.DataSource = null;
            dgvTransactions.DataSource = transactions;

            foreach (DataGridViewColumn column in dgvTransactions.Columns)
            {
                column.SortMode = DataGridViewColumnSortMode.NotSortable;
            }
        }

        private void UpdateSummary()
        {
            decimal totalIncome = 0;
            decimal totalExpense = 0;

            foreach (Transaction transaction in transactions)
            {
                if (transaction.Type == "Income")
                {
                    totalIncome += transaction.Amount;
                }
                else if (transaction.Type == "Expense")
                {
                    totalExpense += transaction.Amount;
                }
            }

            decimal balance = totalIncome - totalExpense;

            lblIncome.Text = $"Income: {totalIncome}";
            lblExpense.Text = $"Expense: {totalExpense}";
            lblBalance.Text = $"Balance: {balance}";
        }

        private void ClearInputs()
        {
            txtDescription.Clear();
            txtCategory.Clear();
            txtAmount.Clear();
            cmbType.SelectedIndex = 0;
            txtDescription.Focus();
        }

        private void SaveTransactions()
        {
            List<string> lines = new List<string>();

            foreach (Transaction transaction in transactions)
            {
                string line =
                    transaction.Type + "|" +
                    transaction.Description + "|" +
                    transaction.Category + "|" +
                    transaction.Amount.ToString(CultureInfo.InvariantCulture) + "|" +
                    transaction.Date.ToString("yyyy-MM-dd HH:mm:ss");

                lines.Add(line);
            }

            File.WriteAllLines(filePath, lines);
        }

        private void LoadTransactions()
        {
            if (!File.Exists(filePath))
            {
                return;
            }

            string[] lines = File.ReadAllLines(filePath);

            foreach (string line in lines)
            {
                string[] parts = line.Split('|');

                if (parts.Length != 5)
                {
                    continue;
                }

                bool amountParsed = decimal.TryParse(
                    parts[3],
                    NumberStyles.Number,
                    CultureInfo.InvariantCulture,
                    out decimal amount
                );

                bool dateParsed = DateTime.TryParse(
                    parts[4],
                    out DateTime date
                );

                if (!amountParsed || !dateParsed)
                {
                    continue;
                }

                Transaction transaction = new Transaction
                {
                    Type = parts[0],
                    Description = parts[1],
                    Category = parts[2],
                    Amount = amount,
                    Date = date
                };

                transactions.Add(transaction);
            }
        }

        private string CleanText(string text)
        {
            return text.Replace("|", "-").Trim();
        }
    }

    public class Transaction
    {
        public string Type { get; set; } = "";
        public string Description { get; set; } = "";
        public string Category { get; set; } = "";
        public decimal Amount { get; set; }
        public DateTime Date { get; set; }
    }
}
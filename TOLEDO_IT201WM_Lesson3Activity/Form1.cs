using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TOLEDO_IT201WM_Lesson3Activity
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            while (dataGridView1.Rows.Count < 7)
            {
                dataGridView1.Rows.Add();
            }

            ciscoLabFee.Text = 4500.00m.ToString("N2");
            examBookletFee.Text = 450.00m.ToString("N2");
            sapFee.Text = 2000.00m.ToString("N2");

            if (mode.Items.Contains("installment"))
            {
                mode.SelectedItem = "installment";
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            ComputeFees();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            ClearSchedule();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            ClearStudentInformation();
        }

        private void ClearSchedule()
        {
            dataGridView1.Rows.Clear();
            while (dataGridView1.Rows.Count < 7)
            {
                dataGridView1.Rows.Add();
            }

            totalCredUnits.Text = string.Empty;
            totalTuitionFee.Text = string.Empty;
            miscellaneousFee.Text = string.Empty;
            comLabFee.Text = string.Empty;
            ciscoLabFee.Text = string.Empty;
            examBookletFee.Text = string.Empty;
            sapFee.Text = string.Empty;
            totalOthFee.Text = string.Empty;
            totalTuitionAndFee.Text = string.Empty;
            installment1.Text = string.Empty;
            installment2.Text = string.Empty;
            installment3.Text = string.Empty;
            downpayment.Text = string.Empty;
            modeOfPayment.Text = string.Empty;
            installmentCharge.Text = string.Empty;
            amountDue.Text = string.Empty;
            grandTotal.Text = string.Empty;
            discount.Text = string.Empty;
        }

        private void ClearStudentInformation()
        {
            student_name.Text = string.Empty;
            studentNo.Text = string.Empty;
            if (program.Items.Count > 0) program.SelectedIndex = -1;
            if (yearLevel.Items.Count > 0) yearLevel.SelectedIndex = -1;
            if (scholar.Items.Count > 0) scholar.SelectedIndex = -1;
            dateTimePicker1.Value = DateTime.Now;
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void label18_Click(object sender, EventArgs e)
        {

        }

        private void label17_Click(object sender, EventArgs e)
        {

        }

        private void textBox11_TextChanged(object sender, EventArgs e)
        {

        }

        private void button4_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void student_name_TextChanged(object sender, EventArgs e)
        {

        }

        private void mode_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (mode.SelectedItem == null) return;
            string selectedMode = mode.SelectedItem.ToString();
            if (string.Equals(selectedMode, "installment", StringComparison.OrdinalIgnoreCase))
            {
                modeOfPayment.Text = "Installment";
                downpayment.Text = 8000.00m.ToString("N2");

                decimal totalTuitionAndFees = 0m;
                decimal.TryParse(totalTuitionAndFee.Text, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, out totalTuitionAndFees);

                decimal remaining = totalTuitionAndFees - 8000.00m;
                if (remaining < 0) remaining = 0m;
                decimal perInstallment = Math.Round(remaining / 3m, 2);
                installment1.Text = perInstallment.ToString("N2");
                installment2.Text = perInstallment.ToString("N2");
                installment3.Text = perInstallment.ToString("N2");
            }
        }

        private void dataGridView1_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string rowNumber = (e.RowIndex + 1).ToString();

            using (SolidBrush brush = new SolidBrush(dataGridView1.RowHeadersDefaultCellStyle.ForeColor))
            {
                e.Graphics.DrawString(rowNumber,
                    this.Font,
                    brush,
                    e.RowBounds.Location.X + 15,
                    e.RowBounds.Location.Y + 4);
            }
        }

        private void ComputeFees()
        {
            decimal sumLec = 0m;
            decimal sumLab = 0m;

            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                if (row.IsNewRow) continue;

                decimal lec = 0m, lab = 0m;
                var lecCell = row.Cells["lec_unit"].Value;
                var labCell = row.Cells["lab_unit"].Value;

                if (lecCell != null && decimal.TryParse(lecCell.ToString(), out var parsedLec))
                    lec = parsedLec;
                if (labCell != null && decimal.TryParse(labCell.ToString(), out var parsedLab))
                    lab = parsedLab;

                sumLec += lec;
                sumLab += lab;

                try
                {
                    row.Cells["cred_unit"].Value = (lec + lab).ToString();
                }
                catch { }
            }

            decimal totalCred = sumLec + sumLab;
            var totalCredText = totalCred.ToString("0.##");
            if (totalCredUnits.Text != totalCredText)
            {
                totalCredUnits.Text = totalCredText;
            }

            decimal lectureFee = 1500.00m;
            decimal laboratoryFee = 2500.00m;
            decimal ciscoFee = 4500.00m;
            decimal examFee = 450.00m;
            decimal sapFeeVal = 2000.00m;

            decimal tuitionTotal = sumLec * lectureFee;
            totalTuitionFee.Text = tuitionTotal.ToString("N2");

            decimal compLabTotal = sumLab * laboratoryFee;
            comLabFee.Text = compLabTotal.ToString("N2");

            ciscoLabFee.Text = ciscoFee.ToString("N2");
            examBookletFee.Text = examFee.ToString("N2");
            sapFee.Text = sapFeeVal.ToString("N2");

            decimal otherTotal = compLabTotal + ciscoFee + examFee + sapFeeVal;
            totalOthFee.Text = otherTotal.ToString("N2");
            miscellaneousFee.Text = otherTotal.ToString("N2");

            decimal overall = tuitionTotal + otherTotal;
            totalTuitionAndFee.Text = overall.ToString("N2");

            decimal discountVal = 0.00m;
            discount.Text = discountVal.ToString("N2");

            decimal grand = overall - discountVal;
            if (grand < 0m) grand = 0m;
            grandTotal.Text = grand.ToString("N2");

            decimal amountDueVal = grand;
            if (mode.SelectedItem != null && string.Equals(mode.SelectedItem.ToString(), "installment", StringComparison.OrdinalIgnoreCase))
            {
                amountDueVal = 8000.00m;
                downpayment.Text = amountDueVal.ToString("N2");
            }
            amountDue.Text = amountDueVal.ToString("N2");

            if (mode.SelectedItem != null && string.Equals(mode.SelectedItem.ToString(), "installment", StringComparison.OrdinalIgnoreCase))
            {
                downpayment.Text = 8000.00m.ToString("N2");
                decimal remaining = overall - 8000.00m;
                if (remaining < 0) remaining = 0m;
                decimal per = Math.Round(remaining / 3m, 2);
                installment1.Text = per.ToString("N2");
                installment2.Text = per.ToString("N2");
                installment3.Text = per.ToString("N2");
            }
        }

        private void label7_Click(object sender, EventArgs e)
        {

        }
    }
}

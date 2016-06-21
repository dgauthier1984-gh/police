using System;
using System.Globalization;
using System.Windows.Forms;

namespace EmailPoliceReport
{
    public partial class FormSendEmailPolice : Form
    {
        public FormSendEmailPolice()
        {
            InitializeComponent();
            InitForm();
        }

        private void InitForm()
        {
            cbGender.Items.Add("Male");
            cbGender.Items.Add("Femelle");
            ClearFields();
            cbGender.SelectedIndex = 0;
        }

        public string Path { get; set; }

        private void btnAdd_Click(object sender, EventArgs e)
        {
            try
            {
                btnAdd.Enabled = false;

                ConfigFile config = new ConfigFile();
                config.Path = Path;
                config.Read();

                var item = new UseItemDeclaration
                {
                    Date = txtDate.Value,
                    Address = txtAddress.Text,
                    AmountPaid = Convert.ToDouble(txtAmountPaid.Text),
                    BirthDate = txtBirthDay.Value,
                    Brand = txtBrand.Text,
                    CommisName = txtCommisName.Text,
                    Color = txtColor.Text,
                    Description = txtDescription.Text,
                    FirstName = txtFName.Text,
                    Gender = cbGender.SelectedItem as string,
                    Height = float.Parse(txtHeight.Text, CultureInfo.InvariantCulture),
                    IdentityNumber = txtNoIdentification.Text,
                    ItemCode = txtItemCode.Text,
                    ItemName = txtItemName.Text,
                    LastName = txtLName.Text,
                    Model = txtModel.Text,
                    SerialNumber = txtSerialNumber.Text,
                    BundleNumber = config.BundleNumber,
                    Weigth = float.Parse(txtWeight.Text, CultureInfo.InvariantCulture)
                };
                UseItemExporter.Add(item, DateTime.Now);
                ClearFields();

                MessageBox.Show("Item ajouté", "Item ajouté", MessageBoxButtons.OK, MessageBoxIcon.Information,
                    MessageBoxDefaultButton.Button1, MessageBoxOptions.DefaultDesktopOnly);

            }
            finally
            {
                btnAdd.Enabled = true;
            }
        }

        private void ClearFields()
        {
            txtDate.Value = DateTime.Now;
            txtAddress.Text = "";
            txtAmountPaid.Text = Convert.ToString(0) ;
            txtBirthDay.Value = DateTime.Now;
            txtBrand.Text = "";
            txtCommisName.Text = "";
            txtColor.Text = "";
            txtDescription.Text = "";
            txtFName.Text = "";
            cbGender.SelectedIndex = 0;
            txtHeight.Text = Convert.ToString(0);
            txtNoIdentification.Text = "";
            txtItemCode.Text = "";
            txtItemName.Text = "";
            txtLName.Text = "";
            txtModel.Text = "";
            txtSerialNumber.Text = "";
            txtWeight.Text = Convert.ToString(0);
        }
    }
}
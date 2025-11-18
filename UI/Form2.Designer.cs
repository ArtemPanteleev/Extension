
namespace ProjectAddIn_Vega_v._1
{
    partial class FormApprovalReport
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormApprovalReport));
            this.openFileDialogReport = new System.Windows.Forms.OpenFileDialog();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.buttonCreateOutlookTask = new System.Windows.Forms.Button();
            this.buttonSendMail = new System.Windows.Forms.Button();
            this.buttonUpdateProject = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TextBoxNumKHR = new System.Windows.Forms.TextBox();
            this.DateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.LabelNumberKHR = new System.Windows.Forms.Label();
            this.TextBoxNumberReport = new System.Windows.Forms.TextBox();
            this.LabelNumberData = new System.Windows.Forms.Label();
            this.ButtonPathReport = new System.Windows.Forms.Button();
            this.TextBoxPathReport = new System.Windows.Forms.TextBox();
            this.LabelPathFileReport = new System.Windows.Forms.Label();
            this.comboBoxBasePlanUpdate = new System.Windows.Forms.ComboBox();
            this.LabelBasePlanUpdate = new System.Windows.Forms.Label();
            this.buttonOpenFile = new System.Windows.Forms.Button();
            this.groupBox2.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.buttonCreateOutlookTask);
            this.groupBox2.Controls.Add(this.buttonSendMail);
            this.groupBox2.Location = new System.Drawing.Point(970, 27);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.RightToLeft = System.Windows.Forms.RightToLeft.Yes;
            this.groupBox2.Size = new System.Drawing.Size(140, 128);
            this.groupBox2.TabIndex = 3;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "Работа с Outlook";
            // 
            // buttonCreateOutlookTask
            // 
            this.buttonCreateOutlookTask.Location = new System.Drawing.Point(15, 79);
            this.buttonCreateOutlookTask.Name = "buttonCreateOutlookTask";
            this.buttonCreateOutlookTask.Size = new System.Drawing.Size(110, 40);
            this.buttonCreateOutlookTask.TabIndex = 4;
            this.buttonCreateOutlookTask.Text = "Создать задачи в Outlook";
            this.buttonCreateOutlookTask.UseVisualStyleBackColor = true;
            this.buttonCreateOutlookTask.Click += new System.EventHandler(this.buttonCreateOutlookTask_Click);
            // 
            // buttonSendMail
            // 
            this.buttonSendMail.Location = new System.Drawing.Point(15, 24);
            this.buttonSendMail.Name = "buttonSendMail";
            this.buttonSendMail.Size = new System.Drawing.Size(110, 40);
            this.buttonSendMail.TabIndex = 3;
            this.buttonSendMail.Text = "Отправить файл изм. по Outlook";
            this.buttonSendMail.UseVisualStyleBackColor = true;
            this.buttonSendMail.Click += new System.EventHandler(this.buttonSendMail_Click);
            // 
            // buttonUpdateProject
            // 
            this.buttonUpdateProject.Location = new System.Drawing.Point(845, 106);
            this.buttonUpdateProject.Name = "buttonUpdateProject";
            this.buttonUpdateProject.Size = new System.Drawing.Size(110, 40);
            this.buttonUpdateProject.TabIndex = 2;
            this.buttonUpdateProject.Text = "Утвердить задачи в проекте";
            this.buttonUpdateProject.UseVisualStyleBackColor = true;
            this.buttonUpdateProject.Click += new System.EventHandler(this.buttonUpdateProject_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TextBoxNumKHR);
            this.groupBox1.Controls.Add(this.DateTimePicker1);
            this.groupBox1.Controls.Add(this.LabelNumberKHR);
            this.groupBox1.Controls.Add(this.TextBoxNumberReport);
            this.groupBox1.Controls.Add(this.LabelNumberData);
            this.groupBox1.Controls.Add(this.ButtonPathReport);
            this.groupBox1.Controls.Add(this.TextBoxPathReport);
            this.groupBox1.Controls.Add(this.LabelPathFileReport);
            this.groupBox1.Controls.Add(this.comboBoxBasePlanUpdate);
            this.groupBox1.Controls.Add(this.LabelBasePlanUpdate);
            this.groupBox1.Location = new System.Drawing.Point(445, 12);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(385, 142);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // TextBoxNumKHR
            // 
            this.TextBoxNumKHR.Location = new System.Drawing.Point(84, 64);
            this.TextBoxNumKHR.Name = "TextBoxNumKHR";
            this.TextBoxNumKHR.Size = new System.Drawing.Size(134, 20);
            this.TextBoxNumKHR.TabIndex = 1;
            // 
            // DateTimePicker1
            // 
            this.DateTimePicker1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DateTimePicker1.Location = new System.Drawing.Point(240, 64);
            this.DateTimePicker1.MaxDate = new System.DateTime(2050, 12, 31, 0, 0, 0, 0);
            this.DateTimePicker1.MinDate = new System.DateTime(2015, 1, 1, 0, 0, 0, 0);
            this.DateTimePicker1.Name = "DateTimePicker1";
            this.DateTimePicker1.Size = new System.Drawing.Size(130, 20);
            this.DateTimePicker1.TabIndex = 3;
            // 
            // LabelNumberKHR
            // 
            this.LabelNumberKHR.AutoSize = true;
            this.LabelNumberKHR.Location = new System.Drawing.Point(10, 65);
            this.LabelNumberKHR.Name = "LabelNumberKHR";
            this.LabelNumberKHR.Size = new System.Drawing.Size(68, 13);
            this.LabelNumberKHR.TabIndex = 0;
            this.LabelNumberKHR.Text = "Номер КХР:";
            // 
            // TextBoxNumberReport
            // 
            this.TextBoxNumberReport.Location = new System.Drawing.Point(240, 35);
            this.TextBoxNumberReport.Name = "TextBoxNumberReport";
            this.TextBoxNumberReport.Size = new System.Drawing.Size(130, 20);
            this.TextBoxNumberReport.TabIndex = 2;
            // 
            // LabelNumberData
            // 
            this.LabelNumberData.AutoSize = true;
            this.LabelNumberData.Location = new System.Drawing.Point(237, 15);
            this.LabelNumberData.Name = "LabelNumberData";
            this.LabelNumberData.Size = new System.Drawing.Size(138, 13);
            this.LabelNumberData.TabIndex = 0;
            this.LabelNumberData.Text = "Номер и дата изменений:";
            // 
            // ButtonPathReport
            // 
            this.ButtonPathReport.Location = new System.Drawing.Point(240, 93);
            this.ButtonPathReport.Name = "ButtonPathReport";
            this.ButtonPathReport.Size = new System.Drawing.Size(130, 40);
            this.ButtonPathReport.TabIndex = 4;
            this.ButtonPathReport.Text = "Указать файл изменений";
            this.ButtonPathReport.UseVisualStyleBackColor = true;
            this.ButtonPathReport.Click += new System.EventHandler(this.ButtonPathReport_Click);
            // 
            // TextBoxPathReport
            // 
            this.TextBoxPathReport.Location = new System.Drawing.Point(10, 113);
            this.TextBoxPathReport.Name = "TextBoxPathReport";
            this.TextBoxPathReport.Size = new System.Drawing.Size(208, 20);
            this.TextBoxPathReport.TabIndex = 0;
            this.TextBoxPathReport.TabStop = false;
            // 
            // LabelPathFileReport
            // 
            this.LabelPathFileReport.AutoSize = true;
            this.LabelPathFileReport.Location = new System.Drawing.Point(8, 94);
            this.LabelPathFileReport.Name = "LabelPathFileReport";
            this.LabelPathFileReport.Size = new System.Drawing.Size(212, 13);
            this.LabelPathFileReport.TabIndex = 0;
            this.LabelPathFileReport.Text = "Путь к файлу утверждённых изменений:";
            // 
            // comboBoxBasePlanUpdate
            // 
            this.comboBoxBasePlanUpdate.FormattingEnabled = true;
            this.comboBoxBasePlanUpdate.Items.AddRange(new object[] {
            "Базовый план 1",
            "Базовый план 2",
            "Базовый план 3",
            "Базовый план 4",
            "Базовый план 5",
            "Базовый план 6",
            "Базовый план 7",
            "Базовый план 8",
            "Базовый план 9",
            "Базовый план 10"});
            this.comboBoxBasePlanUpdate.Location = new System.Drawing.Point(10, 35);
            this.comboBoxBasePlanUpdate.Name = "comboBoxBasePlanUpdate";
            this.comboBoxBasePlanUpdate.Size = new System.Drawing.Size(208, 21);
            this.comboBoxBasePlanUpdate.TabIndex = 0;
            this.comboBoxBasePlanUpdate.TabStop = false;
            // 
            // LabelBasePlanUpdate
            // 
            this.LabelBasePlanUpdate.AutoSize = true;
            this.LabelBasePlanUpdate.Location = new System.Drawing.Point(8, 15);
            this.LabelBasePlanUpdate.Name = "LabelBasePlanUpdate";
            this.LabelBasePlanUpdate.Size = new System.Drawing.Size(166, 13);
            this.LabelBasePlanUpdate.TabIndex = 0;
            this.LabelBasePlanUpdate.Text = "Базовый план для обновления:\r\n";
            // 
            // buttonOpenFile
            // 
            this.buttonOpenFile.Location = new System.Drawing.Point(845, 51);
            this.buttonOpenFile.Name = "buttonOpenFile";
            this.buttonOpenFile.Size = new System.Drawing.Size(110, 40);
            this.buttonOpenFile.TabIndex = 1;
            this.buttonOpenFile.Text = "Открыть файл .khr";
            this.buttonOpenFile.UseVisualStyleBackColor = true;
            this.buttonOpenFile.Click += new System.EventHandler(this.buttonOpenFile_Click);
            // 
            // FormApprovalReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1124, 642);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.buttonUpdateProject);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.buttonOpenFile);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.Name = "FormApprovalReport";
            this.Text = "Утверждение изменений";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FormApprovalReport_FormClosing);
            this.VisibleChanged += new System.EventHandler(this.FormApprovalReport_VisibleChanged);
            this.KeyUp += new System.Windows.Forms.KeyEventHandler(this.FormApprovalReport_KeyUp);
            this.groupBox2.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.ComboBox comboBoxBasePlanUpdate;
        private System.Windows.Forms.Label LabelBasePlanUpdate;
        private System.Windows.Forms.Button buttonOpenFile;
        private System.Windows.Forms.Button ButtonPathReport;
        private System.Windows.Forms.TextBox TextBoxPathReport;
        private System.Windows.Forms.Label LabelPathFileReport;
        private System.Windows.Forms.TextBox TextBoxNumberReport;
        private System.Windows.Forms.Label LabelNumberData;
        private System.Windows.Forms.Button buttonUpdateProject;
        private System.Windows.Forms.OpenFileDialog openFileDialogReport;
        private System.Windows.Forms.DateTimePicker DateTimePicker1;
        private System.Windows.Forms.Button buttonSendMail;
        private System.Windows.Forms.Button buttonCreateOutlookTask;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label LabelNumberKHR;
        private System.Windows.Forms.TextBox TextBoxNumKHR;
    }
}
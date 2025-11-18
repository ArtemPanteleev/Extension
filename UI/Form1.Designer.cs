
namespace ProjectAddIn_Vega_v._1
{
    partial class FormLoadReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormLoadReport));
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.ButtonOpenFile = new System.Windows.Forms.Button();
            this.ButtonSaveFile = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.textBoxNumOrder = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.textBoxNumKHR = new System.Windows.Forms.TextBox();
            this.textBoxResponsible = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.textBoxOtdel = new System.Windows.Forms.TextBox();
            this.ButtonLoadWord = new System.Windows.Forms.Button();
            this.groupBox2.SuspendLayout();
            this.SuspendLayout();
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // ButtonOpenFile
            // 
            this.ButtonOpenFile.Location = new System.Drawing.Point(788, 61);
            this.ButtonOpenFile.Name = "ButtonOpenFile";
            this.ButtonOpenFile.Size = new System.Drawing.Size(122, 30);
            this.ButtonOpenFile.TabIndex = 3;
            this.ButtonOpenFile.Text = "Открыть файл .khr";
            this.ButtonOpenFile.UseVisualStyleBackColor = true;
            this.ButtonOpenFile.Click += new System.EventHandler(this.ButtonOpenFile_Click);
            // 
            // ButtonSaveFile
            // 
            this.ButtonSaveFile.Location = new System.Drawing.Point(788, 19);
            this.ButtonSaveFile.Name = "ButtonSaveFile";
            this.ButtonSaveFile.Size = new System.Drawing.Size(122, 30);
            this.ButtonSaveFile.TabIndex = 2;
            this.ButtonSaveFile.Text = "Сохранить файл .khr";
            this.ButtonSaveFile.UseVisualStyleBackColor = true;
            this.ButtonSaveFile.Click += new System.EventHandler(this.ButtonSaveFile_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.textBoxNumOrder);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.textBoxNumKHR);
            this.groupBox2.Controls.Add(this.textBoxResponsible);
            this.groupBox2.Controls.Add(this.label4);
            this.groupBox2.Controls.Add(this.label5);
            this.groupBox2.Controls.Add(this.textBoxOtdel);
            this.groupBox2.Location = new System.Drawing.Point(445, 12);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(305, 137);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(15, 15);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(80, 13);
            this.label2.TabIndex = 0;
            this.label2.Text = "Номер заказа";
            // 
            // textBoxNumOrder
            // 
            this.textBoxNumOrder.Location = new System.Drawing.Point(15, 35);
            this.textBoxNumOrder.Name = "textBoxNumOrder";
            this.textBoxNumOrder.Size = new System.Drawing.Size(100, 20);
            this.textBoxNumOrder.TabIndex = 0;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(15, 80);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(65, 13);
            this.label3.TabIndex = 0;
            this.label3.Text = "Номер КХР";
            // 
            // textBoxNumKHR
            // 
            this.textBoxNumKHR.Location = new System.Drawing.Point(15, 100);
            this.textBoxNumKHR.Name = "textBoxNumKHR";
            this.textBoxNumKHR.Size = new System.Drawing.Size(100, 20);
            this.textBoxNumKHR.TabIndex = 1;
            // 
            // textBoxResponsible
            // 
            this.textBoxResponsible.Location = new System.Drawing.Point(140, 100);
            this.textBoxResponsible.Name = "textBoxResponsible";
            this.textBoxResponsible.Size = new System.Drawing.Size(150, 20);
            this.textBoxResponsible.TabIndex = 3;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(140, 15);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(155, 13);
            this.label4.TabIndex = 0;
            this.label4.Text = "Подразделение исполнитель";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(140, 80);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(151, 13);
            this.label5.TabIndex = 0;
            this.label5.Text = "ФИО исполнителя, телефон";
            // 
            // textBoxOtdel
            // 
            this.textBoxOtdel.Location = new System.Drawing.Point(140, 35);
            this.textBoxOtdel.Name = "textBoxOtdel";
            this.textBoxOtdel.Size = new System.Drawing.Size(150, 20);
            this.textBoxOtdel.TabIndex = 2;
            // 
            // ButtonLoadWord
            // 
            this.ButtonLoadWord.Location = new System.Drawing.Point(788, 101);
            this.ButtonLoadWord.Name = "ButtonLoadWord";
            this.ButtonLoadWord.Size = new System.Drawing.Size(122, 40);
            this.ButtonLoadWord.TabIndex = 4;
            this.ButtonLoadWord.Text = "Сформировать документ MS Word";
            this.ButtonLoadWord.UseVisualStyleBackColor = true;
            this.ButtonLoadWord.Click += new System.EventHandler(this.ButtonLoadWord_Click);
            // 
            // FormLoadReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.AutoSize = true;
            this.ClientSize = new System.Drawing.Size(944, 642);
            this.Controls.Add(this.ButtonOpenFile);
            this.Controls.Add(this.ButtonSaveFile);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.ButtonLoadWord);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.Name = "FormLoadReport";
            this.Text = " Формирование предложений";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FormLoadReport_FormClosing);
            this.Shown += new System.EventHandler(this.FormLoadReport_Shown);
            this.KeyUp += new System.Windows.Forms.KeyEventHandler(this.FormLoadReport_KeyUp);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion
        private System.Windows.Forms.Button ButtonSaveFile;
        private System.Windows.Forms.Button ButtonOpenFile;
        private System.Windows.Forms.Button ButtonLoadWord;
        private System.Windows.Forms.TextBox textBoxOtdel;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox textBoxNumKHR;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox textBoxNumOrder;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox textBoxResponsible;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
    }
}
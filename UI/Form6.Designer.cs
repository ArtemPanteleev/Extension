
namespace ProjectAddIn_Vega_v._1
{
    partial class FormCreateOutlookTask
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormCreateOutlookTask));
            this.ButtonCreateTasks = new System.Windows.Forms.Button();
            this.ButtonCancel = new System.Windows.Forms.Button();
            this.CheckBoxSelectAll = new System.Windows.Forms.CheckBox();
            this.LabelNumberKHR = new System.Windows.Forms.Label();
            this.TextBoxNumberKHR = new System.Windows.Forms.TextBox();
            this.LabelDaysReminder = new System.Windows.Forms.Label();
            this.TextBoxDaysReminder = new System.Windows.Forms.TextBox();
            this.SuspendLayout();
            // 
            // ButtonCreateTasks
            // 
            this.ButtonCreateTasks.Location = new System.Drawing.Point(986, 389);
            this.ButtonCreateTasks.Name = "ButtonCreateTasks";
            this.ButtonCreateTasks.Size = new System.Drawing.Size(110, 40);
            this.ButtonCreateTasks.TabIndex = 1;
            this.ButtonCreateTasks.Text = "Создать задачи";
            this.ButtonCreateTasks.UseVisualStyleBackColor = true;
            this.ButtonCreateTasks.Click += new System.EventHandler(this.ButtonCreateTasks_Click);
            // 
            // ButtonCancel
            // 
            this.ButtonCancel.Location = new System.Drawing.Point(832, 389);
            this.ButtonCancel.Name = "ButtonCancel";
            this.ButtonCancel.Size = new System.Drawing.Size(110, 40);
            this.ButtonCancel.TabIndex = 0;
            this.ButtonCancel.Text = "Отмена";
            this.ButtonCancel.UseVisualStyleBackColor = true;
            // 
            // CheckBoxSelectAll
            // 
            this.CheckBoxSelectAll.AutoSize = true;
            this.CheckBoxSelectAll.Location = new System.Drawing.Point(204, 392);
            this.CheckBoxSelectAll.Name = "CheckBoxSelectAll";
            this.CheckBoxSelectAll.Size = new System.Drawing.Size(135, 17);
            this.CheckBoxSelectAll.TabIndex = 2;
            this.CheckBoxSelectAll.Text = "Выделить все задачи";
            this.CheckBoxSelectAll.UseVisualStyleBackColor = true;
            this.CheckBoxSelectAll.CheckStateChanged += new System.EventHandler(this.CheckBoxSelectAll_CheckStateChanged);
            // 
            // LabelNumberKHR
            // 
            this.LabelNumberKHR.AutoSize = true;
            this.LabelNumberKHR.Location = new System.Drawing.Point(685, 392);
            this.LabelNumberKHR.Name = "LabelNumberKHR";
            this.LabelNumberKHR.Size = new System.Drawing.Size(65, 13);
            this.LabelNumberKHR.TabIndex = 3;
            this.LabelNumberKHR.Text = "Номер КХР";
            // 
            // TextBoxNumberKHR
            // 
            this.TextBoxNumberKHR.Location = new System.Drawing.Point(685, 409);
            this.TextBoxNumberKHR.Name = "TextBoxNumberKHR";
            this.TextBoxNumberKHR.Size = new System.Drawing.Size(100, 20);
            this.TextBoxNumberKHR.TabIndex = 4;
            // 
            // LabelDaysReminder
            // 
            this.LabelDaysReminder.AutoSize = true;
            this.LabelDaysReminder.Location = new System.Drawing.Point(409, 392);
            this.LabelDaysReminder.Name = "LabelDaysReminder";
            this.LabelDaysReminder.Size = new System.Drawing.Size(234, 13);
            this.LabelDaysReminder.TabIndex = 5;
            this.LabelDaysReminder.Text = "Установка напоминания, дней до окончания";
            // 
            // TextBoxDaysReminder
            // 
            this.TextBoxDaysReminder.Location = new System.Drawing.Point(412, 409);
            this.TextBoxDaysReminder.Name = "TextBoxDaysReminder";
            this.TextBoxDaysReminder.Size = new System.Drawing.Size(76, 20);
            this.TextBoxDaysReminder.TabIndex = 6;
            // 
            // FormCreateOutlookTask
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1129, 450);
            this.Controls.Add(this.TextBoxDaysReminder);
            this.Controls.Add(this.LabelDaysReminder);
            this.Controls.Add(this.TextBoxNumberKHR);
            this.Controls.Add(this.LabelNumberKHR);
            this.Controls.Add(this.CheckBoxSelectAll);
            this.Controls.Add(this.ButtonCreateTasks);
            this.Controls.Add(this.ButtonCancel);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.Name = "FormCreateOutlookTask";
            this.Text = "Создание задач в Outlook ответственным исполнителям";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FormCreateOutlookTask_FormClosing);
            this.Shown += new System.EventHandler(this.FormCreateOutlookTask_Shown);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button ButtonCancel;
        private System.Windows.Forms.Button ButtonCreateTasks;
        private System.Windows.Forms.CheckBox CheckBoxSelectAll;
        private System.Windows.Forms.Label LabelNumberKHR;
        private System.Windows.Forms.TextBox TextBoxNumberKHR;
        private System.Windows.Forms.Label LabelDaysReminder;
        private System.Windows.Forms.TextBox TextBoxDaysReminder;
    }
}
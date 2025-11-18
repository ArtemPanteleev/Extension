namespace ProjectAddIn_Vega_v._1
{
    partial class FormOutlookMessage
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormOutlookMessage));
            this.label1 = new System.Windows.Forms.Label();
            this.textBoxMailTo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.textBoxMailSubject = new System.Windows.Forms.TextBox();
            this.textBoxBody = new System.Windows.Forms.TextBox();
            this.textBoxMailAttachment = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.buttonMailSent = new System.Windows.Forms.Button();
            this.buttonCancel = new System.Windows.Forms.Button();
            this.buttonTestAddress = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(204)));
            this.label1.Location = new System.Drawing.Point(13, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(36, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Кому:";
            // 
            // textBoxMailTo
            // 
            this.textBoxMailTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(204)));
            this.textBoxMailTo.Location = new System.Drawing.Point(79, 20);
            this.textBoxMailTo.Name = "textBoxMailTo";
            this.textBoxMailTo.Size = new System.Drawing.Size(709, 20);
            this.textBoxMailTo.TabIndex = 2;
            // 
            // buttonTestAddress
            // 
            this.buttonTestAddress.Location = new System.Drawing.Point(79, 45);
            this.buttonTestAddress.Name = "buttonTestAddress";
            this.buttonTestAddress.Size = new System.Drawing.Size(120, 23);
            this.buttonTestAddress.TabIndex = 9;
            this.buttonTestAddress.Text = "Тестовый адрес";
            this.buttonTestAddress.UseVisualStyleBackColor = true;
            this.buttonTestAddress.Click += new System.EventHandler(this.buttonTestAddress_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(204)));
            this.label2.Location = new System.Drawing.Point(12, 78);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(37, 13);
            this.label2.TabIndex = 2;
            this.label2.Text = "Тема:";
            // 
            // textBoxMailSubject
            // 
            this.textBoxMailSubject.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(204)));
            this.textBoxMailSubject.Location = new System.Drawing.Point(79, 78);
            this.textBoxMailSubject.Name = "textBoxMailSubject";
            this.textBoxMailSubject.Size = new System.Drawing.Size(709, 20);
            this.textBoxMailSubject.TabIndex = 3;
            // 
            // textBoxBody
            // 
            this.textBoxBody.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(204)));
            this.textBoxBody.Location = new System.Drawing.Point(16, 148);
            this.textBoxBody.Multiline = true;
            this.textBoxBody.Name = "textBoxBody";
            this.textBoxBody.Size = new System.Drawing.Size(772, 188);
            this.textBoxBody.TabIndex = 1;
            // 
            // textBoxMailAttachment
            // 
            this.textBoxMailAttachment.Enabled = false;
            this.textBoxMailAttachment.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(204)));
            this.textBoxMailAttachment.Location = new System.Drawing.Point(79, 113);
            this.textBoxMailAttachment.Name = "textBoxMailAttachment";
            this.textBoxMailAttachment.Size = new System.Drawing.Size(709, 20);
            this.textBoxMailAttachment.TabIndex = 0;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(204)));
            this.label3.Location = new System.Drawing.Point(12, 113);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(61, 13);
            this.label3.TabIndex = 6;
            this.label3.Text = "Вложение:";
            // 
            // buttonMailSent
            // 
            this.buttonMailSent.Location = new System.Drawing.Point(678, 357);
            this.buttonMailSent.Name = "buttonMailSent";
            this.buttonMailSent.Size = new System.Drawing.Size(110, 40);
            this.buttonMailSent.TabIndex = 7;
            this.buttonMailSent.Text = "Отправить";
            this.buttonMailSent.UseVisualStyleBackColor = true;
            this.buttonMailSent.Click += new System.EventHandler(this.buttonMailSent_Click);
            // 
            // buttonCancel
            // 
            this.buttonCancel.Location = new System.Drawing.Point(515, 357);
            this.buttonCancel.Name = "buttonCancel";
            this.buttonCancel.Size = new System.Drawing.Size(110, 40);
            this.buttonCancel.TabIndex = 8;
            this.buttonCancel.Text = "Отмена";
            this.buttonCancel.UseVisualStyleBackColor = true;
            this.buttonCancel.Click += new System.EventHandler(this.buttonCancel_Click);
            // 
            // FormOutlookMessage
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(800, 414);
            this.Controls.Add(this.buttonTestAddress);
            this.Controls.Add(this.buttonCancel);
            this.Controls.Add(this.buttonMailSent);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.textBoxMailAttachment);
            this.Controls.Add(this.textBoxBody);
            this.Controls.Add(this.textBoxMailSubject);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.textBoxMailTo);
            this.Controls.Add(this.label1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.Name = "FormOutlookMessage";
            this.RightToLeftLayout = true;
            this.Text = "Отправка файла изменений по списку рассылки";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox textBoxMailTo;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox textBoxMailSubject;
        private System.Windows.Forms.TextBox textBoxBody;
        private System.Windows.Forms.TextBox textBoxMailAttachment;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button buttonMailSent;
        private System.Windows.Forms.Button buttonCancel;
        private System.Windows.Forms.Button buttonTestAddress;
    }
}
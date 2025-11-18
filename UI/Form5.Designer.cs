
namespace ProjectAddIn_Vega_v._1
{
    partial class FormHistoryChanges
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormHistoryChanges));
            this.SuspendLayout();
            // 
            // FormHistoryChanges
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(714, 362);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.Name = "FormHistoryChanges";
            this.Text = "История изменений";
            this.Activated += new System.EventHandler(this.FormHistoryChanges_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FormHistoryChanges_FormClosing);
            this.Shown += new System.EventHandler(this.FormHistoryChanges_Shown);
            this.ResumeLayout(false);

        }

        #endregion
    }
}
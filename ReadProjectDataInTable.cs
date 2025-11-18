using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
using System.Security;
using System.IO;
using MSProject = Microsoft.Office.Interop.MSProject;

//enum NameColumns : int
//{
//    WBS = 0,
//TaskName = 1,
//    CodeIzm = 2,
//    Start = 3,
//    End = 4,
//    BaseStart = 5,
//    BaseEnd = 6,
//    EndKHR = 7,
//    Predecessors = 8,
//    Successors = 9,
//    Resources = 10,
//    Work = 11,
//    BaseWork = 12,
//    CurrentFactWork = 13,
//    ActualWork = 14,
//    RemainingWork = 15,
//    ApprovedRemainingWork = 16,
//    EmailsForReport = 17,
//    EmailsContact = 18
//}

public static class NameColumns
{
    public const int WBS = 0;   //"СДР"=0
    public const int TaskName = 1;  //"Название работы"=1
    public const int CodeIzm = 2;   //"Код изм."=2
    public const int Start = 3; //"Начало"=3
    public const int End = 4;   //"Окончание"=4
    public const int BaseStart = 5; //"Утв. начало"=5
    public const int BaseEnd = 6;   //"Утв. окончание"=6
    public const int EndKHR = 7;    //"Окончание по КХР"=7
    public const int Predecessors = 8;  //"Предшественники"=8
    public const int Successors = 9;    //"Последователи"=9
    public const int Resources = 10;    //"Ресурсы"=10
    public const int Work = 11; //"Трудозатраты"=11
    public const int BaseWork = 12; //"Утв. трудозатраты"=12
    public const int CurrentFactWork = 13;  //"Трудозатраты за отчётный период"=13
    public const int ActualWork = 14;   //"Фактические трудозатраты"=14
    public const int CalculatedRemainingWork = 15;  //"Рассчитанные оставшиеся трудозатраты"=15
    public const int RemainingWork = 16; //"Текущие оставшиеся трудозатраты"=16
    public const int ApprovedRemainingWork = 17;    //"Утв. оставшиеся трудозатраты"=17
    public const int EmailsForReport = 18;  //"Адреса рассылки отчётов"=18
    public const int EmailsContact = 19;    //"Ответственные исполнители"=19
}

namespace ProjectAddIn_Vega_v._1
{
    public partial class DataTableForm : Form
    {
        //System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormLoadReport));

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


        protected GroupBox groupBoxCodes = new System.Windows.Forms.GroupBox();
        protected CheckBox checkBoxCode1 = new System.Windows.Forms.CheckBox();
        protected CheckBox checkBoxCode2 = new System.Windows.Forms.CheckBox();
        protected CheckBox checkBoxCode3 = new System.Windows.Forms.CheckBox();
        protected CheckBox checkBoxCode3a = new System.Windows.Forms.CheckBox();
        protected CheckBox checkBoxCode4 = new System.Windows.Forms.CheckBox();
        protected CheckBox checkBoxCode5 = new System.Windows.Forms.CheckBox();
        protected CheckBox checkBoxCode6 = new System.Windows.Forms.CheckBox();
        protected Label labelZagrUtvSrokiIz = new System.Windows.Forms.Label();
        protected ComboBox comboBoxBasePlan = new System.Windows.Forms.ComboBox();
        protected CheckBox checkBoxAddForLoad = new System.Windows.Forms.CheckBox();

        protected StatusStrip statusStrip1 = new System.Windows.Forms.StatusStrip();
        protected ToolStripStatusLabel toolStripStatusLabel1 = new System.Windows.Forms.ToolStripStatusLabel();
        protected ToolStripProgressBar toolStripProgressBar1 = new System.Windows.Forms.ToolStripProgressBar();
        protected ToolStripDropDownButton toolStripDropDownButton1 = new System.Windows.Forms.ToolStripDropDownButton();
        protected ToolStripMenuItem PredecessorsToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem SuccessorsToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem ResourcesToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem WorkToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem UpdateWorkToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem CurrentFactWorkToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem ActualWorkToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem CalculatedRemainingWorkToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem RemainingWorkToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem ApprovedRemainingWorkToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem EmailsForReportToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem EmailsContactToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
        protected ToolStripMenuItem AllToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();

        protected DataGridView dataGridViewTasks = new System.Windows.Forms.DataGridView();

        protected Button buttonLoadDataInTable = new System.Windows.Forms.Button();



        protected void InitializeComponentDataTableForm()
        {
            ((System.ComponentModel.ISupportInitialize)(dataGridViewTasks)).BeginInit();

            statusStrip1.SuspendLayout();
            SuspendLayout();

            //
            // groupBoxCodes
            // 
            Controls.Add(groupBoxCodes);
            groupBoxCodes.Controls.Add(checkBoxCode1);
            groupBoxCodes.Controls.Add(checkBoxCode2);
            groupBoxCodes.Controls.Add(checkBoxCode3);
            groupBoxCodes.Controls.Add(checkBoxCode3a);
            groupBoxCodes.Controls.Add(checkBoxCode4);
            groupBoxCodes.Controls.Add(checkBoxCode5);
            groupBoxCodes.Controls.Add(checkBoxCode6);
            groupBoxCodes.Location = new System.Drawing.Point(15, 12);  
            groupBoxCodes.Name = "groupBoxCodes";
            groupBoxCodes.Size = new System.Drawing.Size(200, 142);
            groupBoxCodes.TabIndex = 0;
            groupBoxCodes.TabStop = false;
            groupBoxCodes.Text = "Код изменения";

            // 
            // checkBoxCode1
            // 
            checkBoxCode1.AutoSize = true;
            checkBoxCode1.Location = new System.Drawing.Point(6, 15);
            checkBoxCode1.Name = "checkBoxCode1";
            checkBoxCode1.Size = new System.Drawing.Size(127, 17);
            checkBoxCode1.TabIndex = 0;
            checkBoxCode1.TabStop = false;
            checkBoxCode1.Text = "1 - введение новой задачи";
            checkBoxCode1.UseVisualStyleBackColor = true;
            checkBoxCode1.CheckedChanged += new System.EventHandler(this.CheckBoxCode1_CheckedChanged);
            // 
            // checkBoxCode2
            // 
            checkBoxCode2.AutoSize = true;
            checkBoxCode2.Location = new System.Drawing.Point(6, 32);
            checkBoxCode2.Name = "checkBoxCode2";
            checkBoxCode2.Size = new System.Drawing.Size(122, 17);
            checkBoxCode2.TabIndex = 0;
            checkBoxCode2.TabStop = false;
            checkBoxCode2.Text = "2 - изменение сроков";
            checkBoxCode2.UseVisualStyleBackColor = true;
            checkBoxCode2.CheckedChanged += new System.EventHandler(this.CheckBoxCode2_CheckedChanged);
            // 
            // checkBoxCode3
            // 
            checkBoxCode3.AutoSize = true;
            checkBoxCode3.Location = new System.Drawing.Point(6, 49);
            checkBoxCode3.Name = "checkBoxCode3";
            checkBoxCode3.Size = new System.Drawing.Size(128, 17);
            checkBoxCode3.TabIndex = 0;
            checkBoxCode3.TabStop = false;
            checkBoxCode3.Text = "3 - закрытие задачи";
            checkBoxCode3.UseVisualStyleBackColor = true;
            checkBoxCode3.CheckedChanged += new System.EventHandler(this.CheckBoxCode3_CheckedChanged);
            // 
            // checkBoxCode3a
            // 
            checkBoxCode3a.AutoSize = true;
            checkBoxCode3a.Location = new System.Drawing.Point(6, 66);
            checkBoxCode3a.Name = "checkBoxCode3a";
            checkBoxCode3a.Size = new System.Drawing.Size(150, 17);
            checkBoxCode3a.TabIndex = 0;
            checkBoxCode3a.TabStop = false;
            checkBoxCode3a.Text = "3а - частичное закрытие";
            checkBoxCode3a.UseVisualStyleBackColor = true;
            checkBoxCode3a.CheckedChanged += new System.EventHandler(this.CheckBoxCode3a_CheckedChanged);
            // 
            // checkBoxCode4
            // 
            checkBoxCode4.AutoSize = true;
            checkBoxCode4.Location = new System.Drawing.Point(6, 83);
            checkBoxCode4.Name = "checkBoxCode4";
            checkBoxCode4.Size = new System.Drawing.Size(175, 17);
            checkBoxCode4.TabIndex = 0;
            checkBoxCode4.TabStop = false;
            checkBoxCode4.Text = "4 - изменение формулировки";
            checkBoxCode4.UseVisualStyleBackColor = true;
            checkBoxCode4.CheckedChanged += new System.EventHandler(this.CheckBoxCode4_CheckedChanged);
            // 
            // checkBoxCode5
            // 
            checkBoxCode5.AutoSize = true;
            checkBoxCode5.Location = new System.Drawing.Point(6, 100);
            checkBoxCode5.Name = "checkBoxCode5";
            checkBoxCode5.Size = new System.Drawing.Size(114, 17);
            checkBoxCode5.TabIndex = 0;
            checkBoxCode5.TabStop = false;
            checkBoxCode5.Text = "5 - исключение задачи";
            checkBoxCode5.UseVisualStyleBackColor = true;
            checkBoxCode5.CheckedChanged += new System.EventHandler(this.CheckBoxCode5_CheckedChanged);
            // 
            // checkBoxCode6
            // 
            checkBoxCode6.AutoSize = true;
            checkBoxCode6.Location = new System.Drawing.Point(6, 117);
            checkBoxCode6.Name = "checkBoxCode6";
            checkBoxCode6.Size = new System.Drawing.Size(162, 17);
            checkBoxCode6.TabIndex = 0;
            checkBoxCode6.TabStop = false;
            checkBoxCode6.Text = "6 - изменение трудозатрат";
            checkBoxCode6.UseVisualStyleBackColor = true;
            checkBoxCode6.CheckedChanged += new System.EventHandler(this.CheckBoxCode6_CheckedChanged);
            // 
            // labelZagrUtvSrokiIz
            // 
            labelZagrUtvSrokiIz.AutoSize = true;
            labelZagrUtvSrokiIz.Location = new System.Drawing.Point(227, 25);
            labelZagrUtvSrokiIz.Name = "label1";
            labelZagrUtvSrokiIz.Size = new System.Drawing.Size(187, 13);
            labelZagrUtvSrokiIz.TabIndex = 0;
            labelZagrUtvSrokiIz.Text = "Загрузить утверждённые сроки из:";
            // 
            // comboBoxBasePlan
            // 
            comboBoxBasePlan.FormattingEnabled = true;
            comboBoxBasePlan.IntegralHeight = false;
            comboBoxBasePlan.Items.AddRange(new object[] {
            "Базовый план",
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
            comboBoxBasePlan.Location = new System.Drawing.Point(230, 45);
            comboBoxBasePlan.Name = "comboBoxBasePlan";
            comboBoxBasePlan.Size = new System.Drawing.Size(200, 21);
            comboBoxBasePlan.TabIndex = 0;
            comboBoxBasePlan.TabStop = false;
            // 
            // checkBoxAddForLoad
            // 
            checkBoxAddForLoad.AutoSize = true;
            checkBoxAddForLoad.Location = new System.Drawing.Point(230, 76);
            checkBoxAddForLoad.Name = "checkBoxAddForLoad";
            checkBoxAddForLoad.Size = new System.Drawing.Size(204, 17);
            checkBoxAddForLoad.TabIndex = 0;
            checkBoxAddForLoad.TabStop = false;
            checkBoxAddForLoad.Text = "Добавить к загруженным задачам";
            checkBoxAddForLoad.UseVisualStyleBackColor = true;
            // 
            // buttonLoadDataInTable
            // 
            buttonLoadDataInTable.Location = new System.Drawing.Point(230, 104);
            buttonLoadDataInTable.Name = "buttonLoadDataInTable";
            buttonLoadDataInTable.Size = new System.Drawing.Size(200, 40);
            buttonLoadDataInTable.TabIndex = 0;
            buttonLoadDataInTable.TabStop = false;
            buttonLoadDataInTable.Text = "Загрузить данные по \r\nвыделенным задачам";
            buttonLoadDataInTable.UseVisualStyleBackColor = true;
            buttonLoadDataInTable.Click += new System.EventHandler(buttonLoadDataInTable_Click);
            // 
            // dataGridViewTasks
            // 
            dataGridViewTasks.AllowUserToAddRows = false;
            dataGridViewTasks.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            dataGridViewTasks.Location = new System.Drawing.Point(15, 166);
            dataGridViewTasks.Name = "dataGridViewTasks";
            dataGridViewTasks.Size = new System.Drawing.Size(920, 455);    //Size(1020, 455);
            dataGridViewTasks.TabIndex = 0;
            dataGridViewTasks.TabStop = false;
            // 
            // statusStrip1
            // 
            statusStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            toolStripStatusLabel1,
            toolStripProgressBar1,
            toolStripDropDownButton1});
            statusStrip1.Location = new System.Drawing.Point(0, 610);
            statusStrip1.Name = "statusStrip1";
            statusStrip1.Size = new System.Drawing.Size(1044, 22);
            statusStrip1.SizingGrip = false;
            statusStrip1.TabIndex = 0;
            statusStrip1.Text = "statusStrip1";
            // 
            // toolStripStatusLabel1
            // 
            toolStripStatusLabel1.AutoSize = false;
            toolStripStatusLabel1.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            toolStripStatusLabel1.Name = "toolStripStatusLabel1";
            toolStripStatusLabel1.Size = new System.Drawing.Size(260, 17);
            toolStripStatusLabel1.TextAlign = ContentAlignment.MiddleLeft;
            toolStripStatusLabel1.Text = "Количество загруженных строк: 0";
            // 
            // toolStripProgressBar1
            // 
            toolStripProgressBar1.Name = "toolStripProgressBar1";
            toolStripProgressBar1.Size = new System.Drawing.Size(100, 16);
            // 
            // toolStripDropDownButton1
            // 
            toolStripDropDownButton1.DisplayStyle = System.Windows.Forms.ToolStripItemDisplayStyle.Text;
            toolStripDropDownButton1.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            PredecessorsToolStripMenuItem,
            SuccessorsToolStripMenuItem,
            ResourcesToolStripMenuItem,
            WorkToolStripMenuItem,
            UpdateWorkToolStripMenuItem,
            CurrentFactWorkToolStripMenuItem,
            ActualWorkToolStripMenuItem,
            CalculatedRemainingWorkToolStripMenuItem,
            RemainingWorkToolStripMenuItem,
            ApprovedRemainingWorkToolStripMenuItem,
            EmailsForReportToolStripMenuItem,
            EmailsContactToolStripMenuItem,
            AllToolStripMenuItem});
            //toolStripDropDownButton1.Image = ((System.Drawing.Image)(resources.GetObject("toolStripDropDownButton1.Image")));
            toolStripDropDownButton1.ImageTransparentColor = System.Drawing.Color.Magenta;
            toolStripDropDownButton1.Name = "toolStripDropDownButton1";
            toolStripDropDownButton1.Size = new System.Drawing.Size(121, 20);
            toolStripDropDownButton1.Text = "Показать столбцы";
            // 
            // PredecessorsToolStripMenuItem
            // 
            PredecessorsToolStripMenuItem.Name = "PredecessorsToolStripMenuItem";
            PredecessorsToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            PredecessorsToolStripMenuItem.Text = "Предшественники";
            PredecessorsToolStripMenuItem.Click += new System.EventHandler(PredecessorsToolStripMenuItem_Click);
            // 
            // SuccessorsToolStripMenuItem
            // 
            SuccessorsToolStripMenuItem.Name = "SuccessorsToolStripMenuItem";
            SuccessorsToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            SuccessorsToolStripMenuItem.Text = "Последователи";
            SuccessorsToolStripMenuItem.Click += new System.EventHandler(SuccessorsToolStripMenuItem_Click);
            // 
            // ResourcesToolStripMenuItem
            // 
            ResourcesToolStripMenuItem.Checked = true;
            ResourcesToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;
            ResourcesToolStripMenuItem.Name = "ResourcesToolStripMenuItem";
            ResourcesToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            ResourcesToolStripMenuItem.Text = "Ресурсы";
            ResourcesToolStripMenuItem.Click += new System.EventHandler(ResourcesToolStripMenuItem_Click);
            // 
            // WorkToolStripMenuItem
            // 
            WorkToolStripMenuItem.Name = "WorkToolStripMenuItem";
            WorkToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            WorkToolStripMenuItem.Text = "Трудозатраты";
            WorkToolStripMenuItem.Click += new System.EventHandler(WorkToolStripMenuItem_Click);
            // 
            // UpdateWorkToolStripMenuItem
            // 
            UpdateWorkToolStripMenuItem.Checked = true;
            UpdateWorkToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;
            UpdateWorkToolStripMenuItem.Name = "UpdateWorkToolStripMenuItem";
            UpdateWorkToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            UpdateWorkToolStripMenuItem.Text = "Утв. трудозатраты";
            UpdateWorkToolStripMenuItem.Click += new System.EventHandler(UpdateWorkToolStripMenuItem_Click);
            // 
            // CurrentFactWorkToolStripMenuItem
            // 
            //CurrentFactWorkToolStripMenuItem.Checked = true;
            //CurrentFactWorkToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;
            CurrentFactWorkToolStripMenuItem.Name = "CurrentFactWorkToolStripMenuItem";
            CurrentFactWorkToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            CurrentFactWorkToolStripMenuItem.Text = "Трудозатраты за отчётный период";
            CurrentFactWorkToolStripMenuItem.Click += new System.EventHandler(CurrentFactWorkToolStripMenuItem_Click);
            // 
            // ActualWorkToolStripMenuItem
            // 
            //ActualWorkToolStripMenuItem.Checked = true;
            //ActualWorkToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;
            ActualWorkToolStripMenuItem.Name = "ActualWorkToolStripMenuItem";
            ActualWorkToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            ActualWorkToolStripMenuItem.Text = "Фактические трудозатраты";
            ActualWorkToolStripMenuItem.Click += new System.EventHandler(ActualWorkToolStripMenuItem_Click);
            // 
            // CalculatedRemainingWorkToolStripMenuItem
            // 
            //CalculatedRemainingWorkToolStripMenuItem.Checked = true;
            //CalculatedRemainingWorkToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;
            CalculatedRemainingWorkToolStripMenuItem.Name = "CalculatedRemainingWorkToolStripMenuItem";
            CalculatedRemainingWorkToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            CalculatedRemainingWorkToolStripMenuItem.Text = "Рассчитанные оставшиеся трудозатраты";
            CalculatedRemainingWorkToolStripMenuItem.Click += new System.EventHandler(CalculatedRemainingWorkToolStripMenuItem_Click);
            //
            //RemainingWorkToolStripMenuItem
            //
            //RemainingWorkToolStripMenuItem.Checked = true;
            //RemainingWorkToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;
            RemainingWorkToolStripMenuItem.Name = "RemainingWorkToolStripMenuItem";
            RemainingWorkToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            RemainingWorkToolStripMenuItem.Text = "Текущие оставшиеся трудозатраты";
            RemainingWorkToolStripMenuItem.Click += new System.EventHandler(RemainingWorkToolStripMenuItem_Click);
            //
            //ApprovedRemainingWorkToolStripMenuItem
            //
            //ApprovedRemainingWorkToolStripMenuItem.Checked = true;
            //ApprovedRemainingWorkToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;
            ApprovedRemainingWorkToolStripMenuItem.Name = "ApprovedRemainingWorkToolStripMenuItem";
            ApprovedRemainingWorkToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            ApprovedRemainingWorkToolStripMenuItem.Text = "Утв. оставшиеся трудозатраты";
            ApprovedRemainingWorkToolStripMenuItem.Click += new System.EventHandler(ApprovedRemainingWorkToolStripMenuItem_Click);
            //
            //EmailsForReportToolStripMenuItem,
            //
            //EmailsForReportToolStripMenuItem.Checked = true;
            //EmailsForReportToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;
            EmailsForReportToolStripMenuItem.Name = "EmailsForReportToolStripMenuItem";
            EmailsForReportToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            EmailsForReportToolStripMenuItem.Text = "Адреса рассылки отчётов";
            EmailsForReportToolStripMenuItem.Click += new System.EventHandler(EmailsForReportToolStripMenuItem_Click);
            //
            //EmailsContactToolStripMenuItem
            //
            //EmailsContactToolStripMenuItem.Checked = true;
            //EmailsContactToolStripMenuItem.CheckState = System.Windows.Forms.CheckState.Checked;
            EmailsContactToolStripMenuItem.Name = "EmailsContactToolStripMenuItem";
            EmailsContactToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            EmailsContactToolStripMenuItem.Text = "Ответственные исполнители";
            EmailsContactToolStripMenuItem.Click += new System.EventHandler(EmailsContactToolStripMenuItem_Click);
            // 
            // AllToolStripMenuItem
            // 
            AllToolStripMenuItem.Name = "AllToolStripMenuItem";
            AllToolStripMenuItem.Size = new System.Drawing.Size(222, 22);
            AllToolStripMenuItem.Text = "Показать все";
            AllToolStripMenuItem.Click += new System.EventHandler(AllToolStripMenuItem_Click);
            

            Controls.Add(labelZagrUtvSrokiIz);
            Controls.Add(comboBoxBasePlan);
            Controls.Add(checkBoxAddForLoad);
            Controls.Add(statusStrip1);
            Controls.Add(dataGridViewTasks);
            Controls.Add(buttonLoadDataInTable);
            ((System.ComponentModel.ISupportInitialize)(dataGridViewTasks)).EndInit();
            statusStrip1.ResumeLayout(false);
            statusStrip1.PerformLayout();
            ResumeLayout(false);
            PerformLayout();
            this.VisibleChanged += new System.EventHandler(this.DataTableForm_VisibleChanged);

        }

        //===========Обработчик события Shown формы, чтобы проставить дату последнего сохранения для базовых планов 
        private void DataTableForm_VisibleChanged(object sender, EventArgs e)
        {
            //Приложение MS Project - объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;

            if ((ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline]) is DateTime)
                comboBoxBasePlan.Items[0] = "Базовый план (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[0] = "Базовый план";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline1] is DateTime)
                comboBoxBasePlan.Items[1] = "Базовый план 1 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline1].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[1] = "Базовый план 1";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline2] is DateTime)
                comboBoxBasePlan.Items[2] = "Базовый план 2 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline2].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[2] = "Базовый план 2";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline3] is DateTime)
                comboBoxBasePlan.Items[3] = "Базовый план 3 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline3].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[3] = "Базовый план 3";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline4] is DateTime)
                comboBoxBasePlan.Items[4] = "Базовый план 4 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline4].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[4] = "Базовый план 4";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline5] is DateTime)
                comboBoxBasePlan.Items[5] = "Базовый план 5 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline5].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[5] = "Базовый план 5";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline6] is DateTime)
                comboBoxBasePlan.Items[6] = "Базовый план 6 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline6].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[6] = "Базовый план 6";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline7] is DateTime)
                comboBoxBasePlan.Items[7] = "Базовый план 7 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline7].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[7] = "Базовый план 7";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline8] is DateTime)
                comboBoxBasePlan.Items[8] = "Базовый план 8 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline8].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[8] = "Базовый план 8";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline9] is DateTime)
                comboBoxBasePlan.Items[9] = "Базовый план 9 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline9].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[9] = "Базовый план 9";
            if (ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline10] is DateTime)
                comboBoxBasePlan.Items[10] = "Базовый план 10 (" + ActiveMSproject.BaselineSavedDate[MSProject.PjBaselines.pjBaseline10].ToString("dd.MM.yyyy") + ")";
            else
                comboBoxBasePlan.Items[10] = "Базовый план 10";
        }

        //===========Функция доступности checkBox - изменение доступности CheckBox в зависимости от выбора других CheckBox===========
        static void CheckBoxCodesIzm(CheckBox checkBoxCode1, CheckBox checkBoxCode2, CheckBox checkBoxCode3, CheckBox checkBoxCode3a, CheckBox checkBoxCode4,
            CheckBox checkBoxCode5, CheckBox checkBoxCode6)
        {
            //Проверка кодов изменений для блокировк доступности checkBox
            //Проверка "1"
            if (checkBoxCode1.Checked)
            {
                checkBoxCode2.Enabled = false;
                checkBoxCode3.Enabled = false;
                checkBoxCode3a.Enabled = false;
                checkBoxCode4.Enabled = false;
                checkBoxCode5.Enabled = false;
                checkBoxCode6.Enabled = false;
            }
            else
            {
                //Проверка "2"
                if (checkBoxCode2.Checked)
                {
                    checkBoxCode1.Enabled = false;
                    checkBoxCode3.Enabled = false;
                    checkBoxCode3a.Enabled = false;
                }
                else
                {
                    //Проверка "3"
                    if (checkBoxCode3.Checked)
                    {
                        checkBoxCode1.Enabled = false;
                        checkBoxCode2.Enabled = false;
                        checkBoxCode3a.Enabled = false;
                        checkBoxCode5.Enabled = false;
                    }
                    else
                    {
                        //Проверка "3a"
                        if (checkBoxCode3a.Checked)
                        {
                            checkBoxCode1.Enabled = false;
                            checkBoxCode2.Enabled = false;
                            checkBoxCode3.Enabled = false;
                            checkBoxCode5.Enabled = false;
                            //checkBoxCode6.Enabled = false;    //Вроде как можно делать коды "3а" и "6" одновременно
                        }
                        else
                        {
                            //Проверка "4"
                            if (checkBoxCode4.Checked)
                            {
                                checkBoxCode1.Enabled = false;
                                checkBoxCode2.Enabled = true; // Разблокируем "2"
                                checkBoxCode3.Enabled = true; // Разблокируем "3"
                                checkBoxCode3a.Enabled = true; // Разблокируем "3a"
                                checkBoxCode5.Enabled = true; // Разблокируем "5"
                                checkBoxCode6.Enabled = true; // Разблокируем "6"
                                                              //Проверка "5"
                                if (checkBoxCode5.Checked)
                                {
                                    checkBoxCode3.Enabled = false;
                                    checkBoxCode3a.Enabled = false;
                                }
                                else
                                {
                                    if (checkBoxCode6.Checked)
                                    {
                                        // checkBoxCode3a.Enabled = false; //Вроде как можно делать коды "3а" и "6" одновременно
                                        checkBoxCode3a.Enabled = true; // Разблокируем "3a", т.к. вроде как можно делать коды "3а" и "6" одновременно
                                    }
                                    else
                                    {
                                        checkBoxCode3.Enabled = true;
                                        checkBoxCode3a.Enabled = true; // Разблокируем "3a", т.к. вроде как можно делать коды "3а" и "6" одновременно
                                    }

                                }

                            }
                            else
                            {
                                //Проверка "5"
                                if (checkBoxCode5.Checked)
                                {
                                    checkBoxCode1.Enabled = false;
                                    checkBoxCode3.Enabled = false;
                                    checkBoxCode3a.Enabled = false;
                                }
                                else
                                {
                                    //Проверка "6"
                                    if (checkBoxCode6.Checked)
                                    {
                                        checkBoxCode1.Enabled = false;
                                        checkBoxCode2.Enabled = true; // Разблокируем "2"
                                        checkBoxCode3.Enabled = true; // Разблокируем "3"
                                        // checkBoxCode3a.Enabled = false; // Лучше сделать эти коды отдельно, чтобы не путаться  //Вроде как можно делать коды "3а" и "6" одновременно
                                        checkBoxCode3a.Enabled = true; // Разблокируем "3a", т.к. вроде как можно делать коды "3а" и "6" одновременно
                                        checkBoxCode4.Enabled = true; // Разблокируем "4"
                                        checkBoxCode5.Enabled = true; // Разблокируем "5"
                                    }
                                    else
                                    {
                                        // Разблокируем всё
                                        checkBoxCode1.Enabled = true;
                                        checkBoxCode2.Enabled = true;
                                        checkBoxCode3.Enabled = true;
                                        checkBoxCode3a.Enabled = true;
                                        checkBoxCode4.Enabled = true;
                                        checkBoxCode5.Enabled = true;
                                        checkBoxCode6.Enabled = true;
                                    }
                                }

                            }

                        }

                    }

                }
            }

            return;
        }

        //===========Обработчики для checkBox===========
        private void CheckBoxCode1_CheckedChanged(object sender, EventArgs e)
        {
            CheckBoxCodesIzm(checkBoxCode1, checkBoxCode2, checkBoxCode3, checkBoxCode3a, checkBoxCode4, checkBoxCode5, checkBoxCode6);
        }
        private void CheckBoxCode2_CheckedChanged(object sender, EventArgs e)
        {
            CheckBoxCodesIzm(checkBoxCode1, checkBoxCode2, checkBoxCode3, checkBoxCode3a, checkBoxCode4, checkBoxCode5, checkBoxCode6);
        }

        private void CheckBoxCode3_CheckedChanged(object sender, EventArgs e)
        {
            CheckBoxCodesIzm(checkBoxCode1, checkBoxCode2, checkBoxCode3, checkBoxCode3a, checkBoxCode4, checkBoxCode5, checkBoxCode6);
        }

        private void CheckBoxCode4_CheckedChanged(object sender, EventArgs e)
        {
            CheckBoxCodesIzm(checkBoxCode1, checkBoxCode2, checkBoxCode3, checkBoxCode3a, checkBoxCode4, checkBoxCode5, checkBoxCode6);
        }

        private void CheckBoxCode5_CheckedChanged(object sender, EventArgs e)
        {
            CheckBoxCodesIzm(checkBoxCode1, checkBoxCode2, checkBoxCode3, checkBoxCode3a, checkBoxCode4, checkBoxCode5, checkBoxCode6);
        }

        private void CheckBoxCode6_CheckedChanged(object sender, EventArgs e)
        {
            CheckBoxCodesIzm(checkBoxCode1, checkBoxCode2, checkBoxCode3, checkBoxCode3a, checkBoxCode4, checkBoxCode5, checkBoxCode6);
        }

        private void CheckBoxCode3a_CheckedChanged(object sender, EventArgs e)
        {
            CheckBoxCodesIzm(checkBoxCode1, checkBoxCode2, checkBoxCode3, checkBoxCode3a, checkBoxCode4, checkBoxCode5, checkBoxCode6);
        }

        //===========Функция проверки условия наличия всех флажков на кнопках ToolStripMenuItem===========
        private bool IsAllStripMenuItemChecked()
        {
            if (PredecessorsToolStripMenuItem.Checked & SuccessorsToolStripMenuItem.Checked & ResourcesToolStripMenuItem.Checked & WorkToolStripMenuItem.Checked & UpdateWorkToolStripMenuItem.Checked &
                    CurrentFactWorkToolStripMenuItem.Checked & ActualWorkToolStripMenuItem.Checked & CalculatedRemainingWorkToolStripMenuItem.Checked & RemainingWorkToolStripMenuItem.Checked &
                    ApprovedRemainingWorkToolStripMenuItem.Checked & EmailsForReportToolStripMenuItem.Checked & EmailsContactToolStripMenuItem.Checked)
            { return true; }
            else { return false; }
        }

        //===========Функция скрытия/или показа нужного столбца таблицы для обработчиков кнопок ToolStripMenuItem===========
        private void ToolStripMenuItemClick(ToolStripMenuItem CurrentToolStripMenuItem, int ColIndex)
        {
            if (CurrentToolStripMenuItem.Checked)
            {
                dataGridViewTasks.Columns[ColIndex].Visible = false;
                CurrentToolStripMenuItem.Checked = false;
                AllToolStripMenuItem.Checked = false;
            }
            else
            {
                dataGridViewTasks.Columns[ColIndex].Visible = true;
                CurrentToolStripMenuItem.Checked = true;
                if (IsAllStripMenuItemChecked())
                { AllToolStripMenuItem.Checked = true; }
            }
            dataGridViewTasks.AutoResizeColumnHeadersHeight(); //подгоняем высоту строки заголовков под содержимое
            dataGridViewTasks.AutoResizeRows(); //подгоняем высоту строк под содержимое
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Предшественники"===========
        private void PredecessorsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(PredecessorsToolStripMenuItem, NameColumns.Predecessors);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Последователи"===========
        private void SuccessorsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(SuccessorsToolStripMenuItem, NameColumns.Successors);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Ресурсы"===========
        private void ResourcesToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(ResourcesToolStripMenuItem, NameColumns.Resources);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Трудозатраты"===========
        private void WorkToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(WorkToolStripMenuItem, NameColumns.Work);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Утв. трудозатраты"===========
        private void UpdateWorkToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(UpdateWorkToolStripMenuItem, NameColumns.BaseWork);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Трудозатраты за текущий период"===========
        private void CurrentFactWorkToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(CurrentFactWorkToolStripMenuItem, NameColumns.CurrentFactWork);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Фактические трудозатраты"===========
        private void ActualWorkToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(ActualWorkToolStripMenuItem, NameColumns.ActualWork);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Рассчитанные оставшиеся трудозатраты"===========
        private void CalculatedRemainingWorkToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(CalculatedRemainingWorkToolStripMenuItem, NameColumns.CalculatedRemainingWork);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Текущие оставшиеся трудозатраты"===========
        private void RemainingWorkToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(RemainingWorkToolStripMenuItem, NameColumns.RemainingWork);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Утв. оставшиеся трудозатраты"===========
        private void ApprovedRemainingWorkToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(ApprovedRemainingWorkToolStripMenuItem, NameColumns.ApprovedRemainingWork);
        }
        
        //===========Обработчик нажатия кнопки "Показать столбцы" - "Адреса рассылки отчётов"===========
        private void EmailsForReportToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(EmailsForReportToolStripMenuItem, NameColumns.EmailsForReport);
        }

        //===========Обработчик нажатия кнопки "Показать столбцы" - "Ответственные исполнители"===========
        private void EmailsContactToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ToolStripMenuItemClick(EmailsContactToolStripMenuItem, NameColumns.EmailsContact);
        }
        
        //===========Обработчик нажатия кнопки "Показать столбцы" - "Показать все"===========
        private void AllToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (AllToolStripMenuItem.Checked)
            {
                dataGridViewTasks.Columns[NameColumns.Predecessors].Visible = false;
                PredecessorsToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.Successors].Visible = false;
                SuccessorsToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.Resources].Visible = false;
                ResourcesToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.Work].Visible = false;
                WorkToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.BaseWork].Visible = false;
                UpdateWorkToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.CurrentFactWork].Visible = false;
                CurrentFactWorkToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.ActualWork].Visible = false;
                ActualWorkToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.CalculatedRemainingWork].Visible = false;
                CalculatedRemainingWorkToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.RemainingWork].Visible = false;
                RemainingWorkToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.ApprovedRemainingWork].Visible = false;
                ApprovedRemainingWorkToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.EmailsForReport].Visible = false;
                EmailsForReportToolStripMenuItem.Checked = false;
                dataGridViewTasks.Columns[NameColumns.EmailsContact].Visible = false;
                EmailsContactToolStripMenuItem.Checked = false;
                AllToolStripMenuItem.Checked = false;
            }
            else
            {
                dataGridViewTasks.Columns[NameColumns.Predecessors].Visible = true;
                PredecessorsToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.Successors].Visible = true;
                SuccessorsToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.Resources].Visible = true;
                ResourcesToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.Work].Visible = true;
                WorkToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.BaseWork].Visible = true;
                UpdateWorkToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.CurrentFactWork].Visible = true;
                CurrentFactWorkToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.ActualWork].Visible = true;
                ActualWorkToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.CalculatedRemainingWork].Visible = true;
                CalculatedRemainingWorkToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.RemainingWork].Visible = true;
                RemainingWorkToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.ApprovedRemainingWork].Visible = true;
                ApprovedRemainingWorkToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.EmailsForReport].Visible = true;
                EmailsForReportToolStripMenuItem.Checked = true;
                dataGridViewTasks.Columns[NameColumns.EmailsContact].Visible = true;
                EmailsContactToolStripMenuItem.Checked = true;
                AllToolStripMenuItem.Checked = true;

            }
            dataGridViewTasks.AutoResizeColumnHeadersHeight(); //подгоняем высоту строки заголовков под содержимое
            dataGridViewTasks.AutoResizeRows(); //подгоняем высоту строк под содержимое

        }

        //===========Функция отображения заголовка таблицы===========
        protected void HeaderTableVisible (DataGridView dataGridViewTasks)
        {
            dataGridViewTasks.RowHeadersVisible = false; //делаем невидимыми заголовки строк
            dataGridViewTasks.RowsDefaultCellStyle.WrapMode = DataGridViewTriState.True; // разрешаем многострочный режим в ячейках
            dataGridViewTasks.ColumnCount = 20;
            dataGridViewTasks.Columns[NameColumns.WBS].Name = "СДР";
            dataGridViewTasks.Columns[0].Width = 40;
            dataGridViewTasks.Columns[0].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.TaskName].Name = "Название работы";
            dataGridViewTasks.Columns[1].Width = 330; //495
            dataGridViewTasks.Columns[1].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.CodeIzm].Name = "Код изм.";
            dataGridViewTasks.Columns[2].Width = 50;
            dataGridViewTasks.Columns[NameColumns.Start].Name = "Начало";
            dataGridViewTasks.Columns[3].Width = 70;
            dataGridViewTasks.Columns[3].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.End].Name = "Окончание";
            dataGridViewTasks.Columns[4].Width = 70;
            dataGridViewTasks.Columns[4].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.BaseStart].Name = "Утв. начало";
            dataGridViewTasks.Columns[5].Width = 70;
            dataGridViewTasks.Columns[5].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.BaseEnd].Name = "Утв. окончание";
            dataGridViewTasks.Columns[6].Width = 70;
            dataGridViewTasks.Columns[6].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.EndKHR].Name = "Окончание по КХР";
            dataGridViewTasks.Columns[7].Width = 70;
            dataGridViewTasks.Columns[7].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.Predecessors].Name = "Предшественники";
            dataGridViewTasks.Columns[8].Width = 105;
            dataGridViewTasks.Columns[8].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.Successors].Name = "Последователи";
            dataGridViewTasks.Columns[9].Width = 90;
            dataGridViewTasks.Columns[9].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.Resources].Name = "Ресурсы";
            dataGridViewTasks.Columns[10].Width = 60;
            dataGridViewTasks.Columns[10].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.Work].Name = "Трудозатраты";
            dataGridViewTasks.Columns[11].Width = 85;
            dataGridViewTasks.Columns[11].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.BaseWork].Name = "Утв. трудозатраты";
            dataGridViewTasks.Columns[12].Width = 85;
            dataGridViewTasks.Columns[12].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.CurrentFactWork].Name = "Трудозатраты за отчётный период";
            dataGridViewTasks.Columns[13].Width = 90;
            dataGridViewTasks.Columns[13].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.ActualWork].Name = "Фактические трудозатраты";
            dataGridViewTasks.Columns[14].Width = 85;
            dataGridViewTasks.Columns[14].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.CalculatedRemainingWork].Name = "Рассчитанные оставшиеся трудозатраты";
            dataGridViewTasks.Columns[15].Width = 85;
            dataGridViewTasks.Columns[15].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.RemainingWork].Name = "Текущие оставшиеся трудозатраты";
            dataGridViewTasks.Columns[16].Width = 85;
            dataGridViewTasks.Columns[16].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.ApprovedRemainingWork].Name = "Утв. оставшиеся трудозатраты";
            dataGridViewTasks.Columns[17].Width = 85;
            dataGridViewTasks.Columns[17].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.EmailsForReport].Name = "Адреса рассылки отчётов";
            dataGridViewTasks.Columns[18].Width = 150;
            dataGridViewTasks.Columns[18].ReadOnly = true;
            dataGridViewTasks.Columns[NameColumns.EmailsContact].Name = "Ответственные исполнители";
            dataGridViewTasks.Columns[19].Width = 150;
            dataGridViewTasks.Columns[19].ReadOnly = true;

            //Закрепляем первый столбец с номером СДР
            dataGridViewTasks.Columns[0].Frozen=true;
            dataGridViewTasks.AutoResizeColumnHeadersHeight(); //подгоняем высоту строки заголовков под содержимое
        }

        //===========Функция выключения видимости столбцов таблицы в соответствии с флажками кнопок ToolStrip===========
        protected void TableColunmsVisible(DataGridView dataGridViewTasks)
        {
            // Скрываем ненужные столбцы в таблице
            dataGridViewTasks.Columns[8].Visible = PredecessorsToolStripMenuItem.Checked;  // Предшественники
            dataGridViewTasks.Columns[9].Visible = SuccessorsToolStripMenuItem.Checked;    // Последователи
            dataGridViewTasks.Columns[10].Visible = ResourcesToolStripMenuItem.Checked;    // Ресурсы
            dataGridViewTasks.Columns[11].Visible = WorkToolStripMenuItem.Checked;         // Трудозатраты
            dataGridViewTasks.Columns[12].Visible = UpdateWorkToolStripMenuItem.Checked;   // Утв. трудозатраты
            dataGridViewTasks.Columns[13].Visible = CurrentFactWorkToolStripMenuItem.Checked; // Трудозатраты за отчётный период
            dataGridViewTasks.Columns[14].Visible = ActualWorkToolStripMenuItem.Checked;   // Фактические трудозатраты
            dataGridViewTasks.Columns[15].Visible = CalculatedRemainingWorkToolStripMenuItem.Checked; // Рассчитанные оставшиеся трудозатраты
            dataGridViewTasks.Columns[16].Visible = RemainingWorkToolStripMenuItem.Checked; // Текущие оставшиеся трудозатраты
            dataGridViewTasks.Columns[17].Visible = ApprovedRemainingWorkToolStripMenuItem.Checked; // Утв. оставшиеся трудозатраты
            dataGridViewTasks.Columns[18].Visible = EmailsForReportToolStripMenuItem.Checked; // Адреса рассылки отчётов
            dataGridViewTasks.Columns[19].Visible = EmailsContactToolStripMenuItem.Checked; // Ответственные исполнители
        }

        // Методы для Form6 (FormCreateOutlookTask)
        protected void HeaderTableVisibleForChanges(DataGridView dataGridViewOutlookTasks)
        {
            dataGridViewOutlookTasks.RowHeadersVisible = false; //делаем невидимыми заголовки строк
            dataGridViewOutlookTasks.RowsDefaultCellStyle.WrapMode = DataGridViewTriState.True; // разрешаем многострочный режим в ячейках
        }

        protected void InitValueDataGrid(DataGridView dataGridViewOutlookTasks, DataGridView dataGridViewTasks)
        {
            int RowNumber;
            dataGridViewOutlookTasks.RowCount = dataGridViewTasks.RowCount;
            
            for (RowNumber = 0; RowNumber < dataGridViewTasks.RowCount; RowNumber++)
            {
                dataGridViewOutlookTasks[NameColumnsTask.EmailsContact, RowNumber].Value = dataGridViewTasks[NameColumns.EmailsContact, RowNumber].Value;
                dataGridViewOutlookTasks[NameColumnsTask.WBS, RowNumber].Value = dataGridViewTasks[NameColumns.WBS, RowNumber].Value;
                dataGridViewOutlookTasks[NameColumnsTask.TaskName, RowNumber].Value = dataGridViewTasks[NameColumns.TaskName, RowNumber].Value;
                dataGridViewOutlookTasks[NameColumnsTask.CodeIzm, RowNumber].Value = dataGridViewTasks[NameColumns.CodeIzm, RowNumber].Value;
                dataGridViewOutlookTasks[NameColumnsTask.BaseStart, RowNumber].Value = dataGridViewTasks[NameColumns.BaseStart, RowNumber].Value;
                dataGridViewOutlookTasks[NameColumnsTask.BaseEnd, RowNumber].Value = dataGridViewTasks[NameColumns.BaseEnd, RowNumber].Value;
                dataGridViewOutlookTasks[NameColumnsTask.Resources, RowNumber].Value = dataGridViewTasks[NameColumns.Resources, RowNumber].Value;
                dataGridViewOutlookTasks[NameColumnsTask.ApprovedRemainingWork, RowNumber].Value = dataGridViewTasks[NameColumns.ApprovedRemainingWork, RowNumber].Value;
            }
            //Сортируем строки по алфавиту эл. почты ответственных лиц
            dataGridViewOutlookTasks.Sort(dataGridViewOutlookTasks.Columns[0], ListSortDirection.Ascending);

            //Заменяем в строчках с повторами ответственных лиц флажки на пустые текстовые ячейки
            for (RowNumber = 1; RowNumber < dataGridViewOutlookTasks.RowCount; RowNumber++)
            {
                if (IsRepeatedCellValue(dataGridViewOutlookTasks, RowNumber, 0))
                {
                    dataGridViewOutlookTasks[1, RowNumber].Value = false;
                    dataGridViewOutlookTasks[1, RowNumber] = new DataGridViewTextBoxCell();
                    dataGridViewOutlookTasks[1, RowNumber].Value = "";
                }               
            }
        }

        protected bool IsRepeatedCellValue(DataGridView dataGridView, int rowIndex, int colIndex)
        {
            if (dataGridView.Rows[rowIndex].Cells[0].Value.Equals(dataGridView.Rows[rowIndex - 1].Cells[0].Value))
            { return true; }
            else { return false; }
        }

        protected void dataGridViewOutlookTasks_CellPainting(DataGridView dataGridView, DataGridViewCellPaintingEventArgs e)
        {
            e.AdvancedBorderStyle.Bottom = DataGridViewAdvancedCellBorderStyle.None;
                      
            //Пропуск заголовкаов, колонок и строк, и первой строки
            if (e.RowIndex < 1)
                return;

            if (IsRepeatedCellValue(dataGridView, e.RowIndex, e.ColumnIndex) && e.ColumnIndex < 2)
            {
                e.AdvancedBorderStyle.Top = DataGridViewAdvancedCellBorderStyle.None;
            }
        }

        protected void dataGridViewOutlookTasks_CellFormatting(DataGridView dataGridView, DataGridViewCellFormattingEventArgs e)
        {
            //Первую строку всегда показывать
            if (e.RowIndex == 0)
                return;

            if (IsRepeatedCellValue(dataGridView, e.RowIndex, e.ColumnIndex) && e.ColumnIndex < 2)
            {
                e.Value = "";
                e.FormattingApplied = true;
            }
        }

        //===========Функция замены строки "НД" для дат на прочерк ("-") и "обрезка" даты до 10 символов===========
        static string SubDataString(string DataString)
        {
            if (DataString.IndexOf("НД", 0, NameColumns.CodeIzm) == -1)
                DataString = DataString.Substring(0, 10);
            else
            {
                DataString = "-";
                //   MessageBox.Show("Задайте базовый план!");  //======добавить обработку исключения
            }
            return DataString;
        }

        //===========Функция форматирования строк предшественников и последователей===========
        static string SubWBSPredSuc(string WBSPredSucString)
        {
            int startpos = -1;
            int endpos = -1;
            int i = 0;
            // Ставим прочерк для нулевой строки
            if (WBSPredSucString == "") WBSPredSucString = "-";
            // Удаляем значения в "[ ]"
            while (i < WBSPredSucString.Length)
            {
                if (startpos == -1)
                    startpos = WBSPredSucString.IndexOf("[", i, 1);
                else
                {
                    if (endpos == -1)
                        endpos = WBSPredSucString.IndexOf("]", i, 1);
                }
                if (startpos != -1 & endpos != -1)
                {
                    WBSPredSucString = WBSPredSucString.Remove(startpos, endpos - startpos + 1);
                    startpos = -1;
                    endpos = -1;
                    i = 0;
                }
                i++;
            }
            //добавляем пробел после ";"
            WBSPredSucString = WBSPredSucString.Replace(";", "; ");

            return WBSPredSucString;
        }

        //===========Функция считывания кодов изм. из таблицы в массив и формирования строки кодов изм.===========
        protected string FormingCodesString(DataGridView dataGridViewTasks)
        {
            int rownumber = 0; //номер строки с задачами
            int[] index = new int[10];    //Существующие коды изменений в списке задач в таблице
            string kod = "";    //Строка кодов изменений

            //Считываем какие были коды в массив bool[] index
            for (rownumber = 0; rownumber < dataGridViewTasks.RowCount; rownumber++)
            {
                char[] mas = dataGridViewTasks[NameColumns.CodeIzm, rownumber].Value.ToString().ToCharArray();

                foreach (char h in mas)
                {
                    if (char.IsDigit(h) == true)
                    {
                        index[(int)(h - '0')]++;
                    }

                    if (h == 'а')
                    {
                        index[9]++;
                        index[3]--;
                    }

                }

            }

            //Формируем строку kod с известными кодами в таблице
            for (int k = 0; k < 10; k++)
            {
                if (index[k] > 0)
                {
                    if (k == 9)
                        kod += "3а";
                    else
                    {
                        kod += k.ToString();
                    }
                    kod += ", ";
                }
            }
            kod = kod.TrimEnd(',', ' ');
            return kod;
        }

        static DateTime TaskStart, TaskFinish;  //текущее начало и окончание ("новые сроки")
        static string TaskBaseFinish = "";      // "окончание по КХР" - базовое окончание
        static string TaskBaseStartNow = "";    // утверждённое начало из базового плана ("старое" начало)
        static string TaskBaseFinishNow = "";   // утверждённое окончание из базового плана ("старое" окончание)
        static string resourcesString = ""; //строка ресурсов
        static string workString = ""; //строка трудозатрат ресурсов
        static string BaseworkString = ""; //строка трудозатрат ресурсов из утверждённого базового плана на данный момент
        static string StrCodeIzm = ""; //строка кодов изменений
        static string CurrentFactWorkString = "";//строка трудозатрат, списываемых в отчётном периоде
        static string ActualWorkString = "";//строка фактических трудозатрат
        static string CalculatedRemainingWorkString = "";//строка рассчитанных оставшихся трудозатрат
        static string RemainingWorkString = "";//строка текущих оставшихся трудозатрат
        static string ApprovedRemainingWorkString = ""; //строка утверждённых оставшихся трудозатрат 
        static string EmailsForReport = ""; //считываемое значение адресов электронной почты для ресурсов
        static string[] ArraycodeIzm = new string[7] { "", "", "", "", "", "", "" }; //массив кодов изменений

        //===========Функция заполнения строк таблицы при чтении данных из проекта MS Project при выделении строк===========
        protected static void ReadDataMSProject(MSProject.Application MSproject, ComboBox comboBoxBasePlan, DataGridView dataGridViewTasks, int rownumber, int rounumberGrid)
        {
            int i = 0;

            TaskStart = MSproject.ActiveSelection.Tasks[rownumber + 1].Start; 
            TaskFinish = MSproject.ActiveSelection.Tasks[rownumber + 1].Finish;
            TaskBaseFinish = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].BaselineFinish.ToString());

            //====== добавить обработчик исключения если базовый план не утверждён и пустой
            switch (comboBoxBasePlan.SelectedIndex)
            {
                case 0:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].BaselineStart.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].BaselineFinish.ToString());
                    break;
                case 1:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline1Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline1Finish.ToString());
                    break;
                case 2:

                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline2Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline2Finish.ToString());
                    break;
                case 3:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline3Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline3Finish.ToString());
                    break;
                case 4:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline4Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline4Finish.ToString());
                    break;
                case 5:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline5Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline5Finish.ToString());
                    break;
                case 6:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline6Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline6Finish.ToString());
                    break;
                case 7:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline7Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline7Finish.ToString());
                    break;
                case 8:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline8Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline8Finish.ToString());
                    break;
                case 9:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline9Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline9Finish.ToString());
                    break;
                case 10:
                    TaskBaseStartNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline10Start.ToString());
                    TaskBaseFinishNow = SubDataString(MSproject.ActiveSelection.Tasks[rownumber + 1].Baseline10Finish.ToString());
                    break;
                default:
                    for (i = 0; i <= 6; i++) ArraycodeIzm[i] = "";  // Обнуляем массив кодов изменений
                    StrCodeIzm = ""; // обнуляем строку кодов изменений
                    MessageBox.Show("Выберите утверждёный базовый план для загрузки сроков!", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
            }
            int j = 0;
            double WorkForString = 0; //считываемое значение трудозатрат для каждого ресурса в задаче
            double BaseWorkForString = 0; //считываемое значение базовых трудозатрат для каждого ресурса в задаче
            double CurrentFactWorkForString = 0;//считываемое значение трудозатрат в отчётном периоде для каждого ресурса в задаче
            double ActualWorkForString = 0; //считываемое значение фактических трудозатрат для каждого ресурса в задаче
            double CalculatedRemainingWorkForString; //считываемое значение текущих оставшихся трудозатрат для каждого ресурса в задаче минус трудозатраты в отчётном периоде
            double RemainingWorkForString; //считываемое значение текущих оставшихся трудозатрат для каждого ресурса в задаче
            double ApprovedRemainingWorkForString;  //считываемое значение выбранных базовых трудозатрат для каждого ресурса в задаче минус фактические трудозатраты
            foreach (var B in MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments)
            {
                j++;
                resourcesString = resourcesString + MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].ResourceName + "\n";
                switch (comboBoxBasePlan.SelectedIndex)
                {
                    case 0:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].BaselineWork / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 1:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline1Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 2:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline2Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 3:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline3Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 4:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline4Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 5:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline5Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 6:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline6Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 7:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline7Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 8:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline8Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 9:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline9Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 10:
                        BaseWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Baseline10Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    default: return;
                }
                BaseworkString = BaseworkString + BaseWorkForString.ToString() + "\n";
                //Округляем значение, т.к. делим на 60 (в MS Project работа хранится в минутах)
                WorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Work / 60, 0, MidpointRounding.ToEven);
                CurrentFactWorkForString = MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Number1;   //не округляем, т.к. работу в поле "Number1" пишем в часах
                ActualWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].ActualWork / 60, 0, MidpointRounding.ToEven);
                CalculatedRemainingWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].RemainingWork / 60, 0, MidpointRounding.ToEven) - MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].Number1;
                RemainingWorkForString = Math.Round(MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].RemainingWork / 60, 0, MidpointRounding.ToEven);
                ApprovedRemainingWorkForString = BaseWorkForString  - ActualWorkForString;
                workString = workString + WorkForString.ToString() + "\n";
                CurrentFactWorkString = CurrentFactWorkString + CurrentFactWorkForString.ToString() + "\n";
                ActualWorkString = ActualWorkString + ActualWorkForString.ToString() + "\n";
                CalculatedRemainingWorkString = CalculatedRemainingWorkString + CalculatedRemainingWorkForString.ToString() + "\n";
                RemainingWorkString = RemainingWorkString + RemainingWorkForString.ToString() + "\n";
                ApprovedRemainingWorkString = ApprovedRemainingWorkString + ApprovedRemainingWorkForString.ToString() + "\n";
                EmailsForReport = EmailsForReport + MSproject.ActiveProject.Resources[MSproject.ActiveSelection.Tasks[rownumber + 1].Assignments[j].ResourceName].Text1 + ";";
            }
            //удаляем \n (символ перевода строки) и \r (символ перевода каретки) в конце каждой строки ресурсов, трудоёмкости, утв. трудоёмкости и списка адресов для рассылки отчётов.
            resourcesString = resourcesString.TrimEnd('\n');
            workString = workString.TrimEnd('\n', '\r');
            BaseworkString = BaseworkString.TrimEnd('\n', '\r');
            CurrentFactWorkString = CurrentFactWorkString.TrimEnd('\n', '\r');
            ActualWorkString = ActualWorkString.TrimEnd('\n', '\r');
            CalculatedRemainingWorkString = CalculatedRemainingWorkString.TrimEnd('\n', '\r');
            RemainingWorkString = RemainingWorkString.TrimEnd('\n', '\r');
            ApprovedRemainingWorkString = ApprovedRemainingWorkString.TrimEnd('\n', '\r');
            EmailsForReport = string.Join(";\n", EmailsForReport.Split(';').Distinct().ToArray()); //Удаляем повторяющиеся адреса для рассылки отчёта для задач и разбиваем построчно адреса
            EmailsForReport = EmailsForReport.TrimEnd('\n', '\r');
            //Заполняем строки
            dataGridViewTasks[NameColumns.WBS, rounumberGrid].Value = MSproject.ActiveSelection.Tasks[rownumber + 1].WBS;
            dataGridViewTasks[NameColumns.TaskName, rounumberGrid].Value = MSproject.ActiveSelection.Tasks[rownumber + 1].Name;
            dataGridViewTasks[NameColumns.CodeIzm, rounumberGrid].Value = StrCodeIzm;
            dataGridViewTasks[NameColumns.Start, rounumberGrid].Value = TaskStart.ToShortDateString();
            dataGridViewTasks[NameColumns.End, rounumberGrid].Value = TaskFinish.ToShortDateString();
            dataGridViewTasks[NameColumns.BaseStart, rounumberGrid].Value = TaskBaseStartNow;
            dataGridViewTasks[NameColumns.BaseEnd, rounumberGrid].Value = TaskBaseFinishNow;
            dataGridViewTasks[NameColumns.EndKHR, rounumberGrid].Value = TaskBaseFinish;
            dataGridViewTasks[NameColumns.Predecessors, rounumberGrid].Value = SubWBSPredSuc(MSproject.ActiveSelection.Tasks[rownumber + 1].WBSPredecessors);
            dataGridViewTasks[NameColumns.Successors, rounumberGrid].Value = SubWBSPredSuc(MSproject.ActiveSelection.Tasks[rownumber + 1].WBSSuccessors);
            dataGridViewTasks[NameColumns.Resources, rounumberGrid].Value = resourcesString;
            dataGridViewTasks[NameColumns.Work, rounumberGrid].Value = workString;
            dataGridViewTasks[NameColumns.BaseWork, rounumberGrid].Value = BaseworkString;
            dataGridViewTasks[NameColumns.CurrentFactWork, rounumberGrid].Value = CurrentFactWorkString;
            dataGridViewTasks[NameColumns.ActualWork, rounumberGrid].Value = ActualWorkString;
            dataGridViewTasks[NameColumns.CalculatedRemainingWork, rounumberGrid].Value = CalculatedRemainingWorkString;
            dataGridViewTasks[NameColumns.RemainingWork, rounumberGrid].Value = RemainingWorkString;
            dataGridViewTasks[NameColumns.ApprovedRemainingWork, rounumberGrid].Value = ApprovedRemainingWorkString;
            dataGridViewTasks[NameColumns.EmailsForReport, rounumberGrid].Value = EmailsForReport;
            dataGridViewTasks[NameColumns.EmailsContact, rounumberGrid].Value = MSproject.ActiveSelection.Tasks[rownumber + 1].Contact;
            resourcesString = ""; //обнуляем для следующей задачи строку ресурсов
            workString = "";      //обнуляем для следующей задачи строку трудоёмкости ресурсов
            BaseworkString = "";  //обнуляем для следующей задачи строку базовой трудоёмкости ресурсов
            CurrentFactWorkString = "";//обнуляем для следующей задачи строку трудозатрат, списываемых в отчётном периоде
            ActualWorkString = "";//обнуляем для следующей задачи строку фактических трудозатрат
            CalculatedRemainingWorkString = "";//обнуляем для следующей задачи строку рассчитанных оставшихся трудозатрат
            RemainingWorkString = "";//обнуляем для следующей задачи строку текущих оставшихся трудозатрат
            ApprovedRemainingWorkString = "";//обнуляем для следующей задачи строку утв. оставшихся трудозатрат
            EmailsForReport = "";   //обнуляем для следующей задачи строку адресов для рассылки отчётов
        }

        int CountTasks = 1;

        //===========Обработчик нажатия кнопки "Загрузить данные по выделенным задачам"===========
        private void buttonLoadDataInTable_Click(object sender, EventArgs e)
        {
            int i = 0;
            int nocodeizm = 0;
            toolStripProgressBar1.Value = 0;
            //HeaderTableVisible(dataGridViewTasks);
            TableColunmsVisible(dataGridViewTasks);
        
            if (comboBoxBasePlan.SelectedIndex == -1)
            {
                MessageBox.Show("Выберите утверждёный базовый план для загрузки сроков!", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                return;
            }

            //считывание массива значений кодов изменений ArraycodeIzm
            if (checkBoxCode1.Checked) ArraycodeIzm[0] = "1"; else ArraycodeIzm[0] = "";
            if (checkBoxCode2.Checked) ArraycodeIzm[1] = "2"; else ArraycodeIzm[1] = "";
            if (checkBoxCode3.Checked) ArraycodeIzm[2] = "3"; else ArraycodeIzm[2] = "";
            if (checkBoxCode4.Checked) ArraycodeIzm[3] = "4"; else ArraycodeIzm[3] = "";
            if (checkBoxCode5.Checked) ArraycodeIzm[4] = "5"; else ArraycodeIzm[4] = "";
            if (checkBoxCode6.Checked) ArraycodeIzm[5] = "6"; else ArraycodeIzm[5] = "";
            if (checkBoxCode3a.Checked) ArraycodeIzm[6] = "3а"; else ArraycodeIzm[6] = "";

            for (i = 0; i <= 6; i++)
            {
                if (ArraycodeIzm[i] != "")
                {
                    StrCodeIzm = StrCodeIzm + ArraycodeIzm[i] + ", ";
                }
                else
                {
                    nocodeizm++;
                }
            }

            if (nocodeizm == 7)
            {
                nocodeizm = 0;
                MessageBox.Show("Выберете код изменения!", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                return;
            }

            //удаление "," в конце строки кодов изменений
            if (StrCodeIzm.IndexOf(",", StrCodeIzm.Length - 2, 1) == StrCodeIzm.Length - 2)
            {
                StrCodeIzm = StrCodeIzm.Remove(StrCodeIzm.Length - 2, 2);
            }
            MSProject.Application msProjApp = Globals.ThisAddIn.Application;

            //Проверка флажка "Добавить к загруженным задачам"
            if (checkBoxAddForLoad.Checked)
            { //Дописываем в конец таблицы новые строки
                int rownumber = 0;
                int rounumberGrid;
                CountTasks = dataGridViewTasks.RowCount; //количество задач = количеству строк в таблице
                //Изменяем количество строк в таблице
                dataGridViewTasks.RowCount = CountTasks + msProjApp.ActiveSelection.Tasks.Count;
                foreach (var A in msProjApp.ActiveSelection.Tasks)
                {
                    //Читаем значения из полей проджекта и заполняем строки таблицы
                    rounumberGrid = CountTasks + rownumber;
                    ReadDataMSProject(msProjApp, comboBoxBasePlan, dataGridViewTasks, rownumber, rounumberGrid);
                    rownumber++;
                }
                CountTasks = CountTasks + msProjApp.ActiveSelection.Tasks.Count;
            }
            else
            {
                //Заполняем таблицу сначала
                int rownumber = 0;
                int rounumberGrid;

                dataGridViewTasks.RowCount = msProjApp.ActiveSelection.Tasks.Count; //устанавливаем количество строк равным количеству задач

                foreach (var A in msProjApp.ActiveSelection.Tasks)
                {
                    //Читаем значения из полей проджекта и заполняем строки таблицы
                    rounumberGrid = rownumber;
                    ReadDataMSProject(msProjApp, comboBoxBasePlan, dataGridViewTasks, rownumber, rounumberGrid);
                    rownumber++;
                }
                CountTasks = msProjApp.ActiveSelection.Tasks.Count;

            }

            StrCodeIzm = ""; //обнуляем строку кодов изменений

            dataGridViewTasks.AutoResizeRows(); //подгоняем высоту строк под содержимое

            //Обновляем строку статуса
            toolStripStatusLabel1.Text = "Количество загруженных строк: " + CountTasks.ToString();
        }

        //===========Функция заполнения строк таблицы при чтении данных файла (СДР задачи и код изм.) и "подгрузки" всего остального из проекта MS Project===========
        protected static void ReadTaskMSProject(MSProject.Project ActiveMSproject, ComboBox comboBoxBasePlan, DataGridView dataGridViewTasks, int numberTask, int rounumberGrid, string codeIzm)
        {
            TaskStart = ActiveMSproject.Tasks[numberTask].Start;
            TaskFinish = ActiveMSproject.Tasks[numberTask].Finish;
            TaskBaseFinish = SubDataString(ActiveMSproject.Tasks[numberTask].BaselineFinish.ToString());

            //====== добавить обработчик исключения если базовый план не утверждён и пустой
            switch (comboBoxBasePlan.SelectedIndex)
            {
                case 0:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].BaselineStart.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].BaselineFinish.ToString());
                    break;
                case 1:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline1Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline1Finish.ToString());
                    break;
                case 2:

                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline2Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline2Finish.ToString());
                    break;
                case 3:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline3Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline3Finish.ToString());
                    break;
                case 4:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline4Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline4Finish.ToString());
                    break;
                case 5:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline5Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline5Finish.ToString());
                    break;
                case 6:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline6Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline6Finish.ToString());
                    break;
                case 7:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline7Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline7Finish.ToString());
                    break;
                case 8:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline8Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline8Finish.ToString());
                    break;
                case 9:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline9Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline9Finish.ToString());
                    break;
                case 10:
                    TaskBaseStartNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline10Start.ToString());
                    TaskBaseFinishNow = SubDataString(ActiveMSproject.Tasks[numberTask].Baseline10Finish.ToString());
                    break;
                default:
                    MessageBox.Show("Выберите утверждёный базовый план для загрузки сроков!", "Ошибка!", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
            }
            int j = 0;
            double WorkForString = 0; //считываемое значение трудозатрат для каждого ресурса в задаче
            double BaseWorkForString = 0; //считываемое значение базовых трудозатрат для каждого ресурса в задаче
            double CurrentFactWorkForString = 0;//считываемое значение трудозатрат в отчётном периоде для каждого ресурса в задаче
            double ActualWorkForString = 0; //считываемое значение фактических трудозатрат для каждого ресурса в задаче
            double CalculatedRemainingWorkForString; //считываемое значение текущих оставшихся трудозатрат для каждого ресурса в задаче минус трудозатраты в отчётном периоде
            double RemainingWorkForString; //считываемое значение текущих оставшихся трудозатрат для каждого ресурса в задаче
            double ApprovedRemainingWorkForString;  //считываемое значение выбранных базовых трудозатрат для каждого ресурса в задаче минус фактические трудозатраты
            foreach (var B in ActiveMSproject.Tasks[numberTask].Assignments)
            {
                j++;
                resourcesString = resourcesString + ActiveMSproject.Tasks[numberTask].Assignments[j].ResourceName + "\n";
                switch (comboBoxBasePlan.SelectedIndex)
                {
                    case 0:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].BaselineWork / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 1:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline1Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 2:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline2Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 3:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline3Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 4:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline4Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 5:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline5Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 6:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline6Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 7:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline7Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 8:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline8Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 9:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline9Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    case 10:
                        BaseWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Baseline10Work / 60, 0, MidpointRounding.ToEven);
                        break;
                    default: return;
                }
                BaseworkString = BaseworkString + BaseWorkForString.ToString() + "\n";
                //Округляем значение, т.к. делим на 60 (в MS Project работа хранится в минутах)
                WorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].Work / 60, 0, MidpointRounding.ToEven);
                CurrentFactWorkForString = ActiveMSproject.Tasks[numberTask].Assignments[j].Number1;    //не округляем, т.к. работу в поле "Number1" пишем в часах
                ActualWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].ActualWork / 60, 0, MidpointRounding.ToEven);
                CalculatedRemainingWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].RemainingWork / 60,0,MidpointRounding.ToEven) - ActiveMSproject.Tasks[numberTask].Assignments[j].Number1;
                RemainingWorkForString = Math.Round(ActiveMSproject.Tasks[numberTask].Assignments[j].RemainingWork / 60, 0, MidpointRounding.ToEven);
                ApprovedRemainingWorkForString = BaseWorkForString - ActualWorkForString;
                workString = workString + WorkForString.ToString() + "\n";
                CurrentFactWorkString = CurrentFactWorkString + CurrentFactWorkForString.ToString() + "\n";
                ActualWorkString = ActualWorkString + ActualWorkForString.ToString() + "\n";
                CalculatedRemainingWorkString = CalculatedRemainingWorkString + CalculatedRemainingWorkForString.ToString() + "\n";
                RemainingWorkString = RemainingWorkString + RemainingWorkForString.ToString() + "\n";
                ApprovedRemainingWorkString = ApprovedRemainingWorkString + ApprovedRemainingWorkForString.ToString() + "\n";
                EmailsForReport = EmailsForReport + ActiveMSproject.Resources[ActiveMSproject.Tasks[numberTask].Assignments[j].ResourceName].Text1 + ";"; 
            }

            //Отсекаем лишний перевод строки в конце
            resourcesString = resourcesString.TrimEnd('\n');
            workString = workString.TrimEnd('\n', '\r');
            BaseworkString = BaseworkString.TrimEnd('\n', '\r');
            CurrentFactWorkString = CurrentFactWorkString.TrimEnd('\n', '\r');
            ActualWorkString = ActualWorkString.TrimEnd('\n', '\r');
            CalculatedRemainingWorkString = CalculatedRemainingWorkString.TrimEnd('\n', '\r');
            RemainingWorkString = RemainingWorkString.TrimEnd('\n', '\r');
            ApprovedRemainingWorkString = ApprovedRemainingWorkString.TrimEnd('\n', '\r');
            EmailsForReport = string.Join(";\n", EmailsForReport.Split(';').Distinct().ToArray()); //Удаляем повторяющиеся адреса для рассылки отчёта для задач
            EmailsForReport = EmailsForReport.TrimEnd('\n', '\r');
            //Заполняем строки
            dataGridViewTasks[NameColumns.WBS, rounumberGrid].Value = ActiveMSproject.Tasks[numberTask].WBS;
            dataGridViewTasks[NameColumns.TaskName, rounumberGrid].Value = ActiveMSproject.Tasks[numberTask].Name;
            dataGridViewTasks[NameColumns.CodeIzm, rounumberGrid].Value = codeIzm;
            dataGridViewTasks[NameColumns.Start, rounumberGrid].Value = TaskStart.ToShortDateString();
            dataGridViewTasks[NameColumns.End, rounumberGrid].Value = TaskFinish.ToShortDateString();
            dataGridViewTasks[NameColumns.BaseStart, rounumberGrid].Value = TaskBaseStartNow;
            dataGridViewTasks[NameColumns.BaseEnd, rounumberGrid].Value = TaskBaseFinishNow;
            dataGridViewTasks[NameColumns.EndKHR, rounumberGrid].Value = TaskBaseFinish;
            dataGridViewTasks[NameColumns.Predecessors, rounumberGrid].Value = SubWBSPredSuc(ActiveMSproject.Tasks[numberTask].WBSPredecessors);
            dataGridViewTasks[NameColumns.Successors, rounumberGrid].Value = SubWBSPredSuc(ActiveMSproject.Tasks[numberTask].WBSSuccessors);
            dataGridViewTasks[NameColumns.Resources, rounumberGrid].Value = resourcesString;
            dataGridViewTasks[NameColumns.Work, rounumberGrid].Value = workString;
            dataGridViewTasks[NameColumns.BaseWork, rounumberGrid].Value = BaseworkString;
            dataGridViewTasks[NameColumns.CurrentFactWork, rounumberGrid].Value = CurrentFactWorkString;
            dataGridViewTasks[NameColumns.ActualWork, rounumberGrid].Value = ActualWorkString;
            dataGridViewTasks[NameColumns.CalculatedRemainingWork, rounumberGrid].Value = CalculatedRemainingWorkString;
            dataGridViewTasks[NameColumns.RemainingWork, rounumberGrid].Value = RemainingWorkString;
            dataGridViewTasks[NameColumns.ApprovedRemainingWork, rounumberGrid].Value = ApprovedRemainingWorkString;
            dataGridViewTasks[NameColumns.EmailsForReport, rounumberGrid].Value = EmailsForReport;
            dataGridViewTasks[NameColumns.EmailsContact, rounumberGrid].Value = ActiveMSproject.Tasks[numberTask].Contact;
            resourcesString = ""; //обнуляем для следующей задачи строку ресурсов
            workString = "";      //обнуляем для следующей задачи строку трудоёмкости ресурсов
            BaseworkString = "";  //обнуляем для следующей задачи строку базовой трудоёмкости ресурсов
            CurrentFactWorkString = ""; //обнуляем для следующей задачи строку трудозатрат, списываемых в отчётном периоде
            ActualWorkString = "";  //обнуляем для следующей задачи строку фактических трудозатрат
            CalculatedRemainingWorkString = "";   //обнуляем для следующей задачи строку рассчитанных оставшихся трудозатрат
            RemainingWorkString = "";   //обнуляем для следующей задачи строку текущих оставшихся трудозатрат
            ApprovedRemainingWorkString = "";   //обнуляем для следующей задачи строку утв. оставшихся трудозатрат
            EmailsForReport = "";   //обнуляем для следующей задачи строку адресов для рассылки отчётов
        }

    }

    // Класс для индексов колонок в Form6 (FormCreateOutlookTask)
    public static class NameColumnsTask
    {
        public const int EmailsContact = 0;    //"Ответственные исполнители"=0
        public const int WBS = 2;   //"СДР"=2
        public const int TaskName = 3;  //"Название работы"=3
        public const int CodeIzm = 4;   //"Код изм."=4
        public const int BaseStart = 6; //"Утв. начало"=6
        public const int BaseEnd = 7;   //"Утв. окончание"=7
        public const int Resources = 8;    //"Ресурсы"=8
        public const int ApprovedRemainingWork = 9;    //"Утв. оставшиеся трудозатраты"=9
    }

}
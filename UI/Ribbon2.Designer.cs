
namespace ProjectAddIn_Vega_v._1
{
    partial class Ribbon2 : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Обязательная переменная конструктора.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public Ribbon2()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        /// <summary> 
        /// Освободить все используемые ресурсы.
        /// </summary>
        /// <param name="disposing">истинно, если управляемый ресурс должен быть удален; иначе ложно.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Код, автоматически созданный конструктором компонентов

        /// <summary>
        /// Требуемый метод для поддержки конструктора — не изменяйте 
        /// содержимое этого метода с помощью редактора кода.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Ribbon2));
            this.vega_tab1 = this.Factory.CreateRibbonTab();
            this.Vega_group1 = this.Factory.CreateRibbonGroup();
            this.buttonText1 = this.Factory.CreateRibbonButton();
            this.buttonSumWorkTask = this.Factory.CreateRibbonButton();
            this.group1 = this.Factory.CreateRibbonGroup();
            this.ButtonLoadData = this.Factory.CreateRibbonButton();
            this.buttonApprovalReport = this.Factory.CreateRibbonButton();
            this.buttonHistoryChanges = this.Factory.CreateRibbonButton();
            this.buttonСurrentTasks = this.Factory.CreateRibbonButton();
            this.group2 = this.Factory.CreateRibbonGroup();
            this.ButtonAddResource = this.Factory.CreateRibbonButton();
            this.ButtonInsertName = this.Factory.CreateRibbonButton();
            this.ButtonInsertEmail = this.Factory.CreateRibbonButton();
            this.vega_tab1.SuspendLayout();
            this.Vega_group1.SuspendLayout();
            this.group1.SuspendLayout();
            this.group2.SuspendLayout();
            this.SuspendLayout();
            // 
            // vega_tab1
            // 
            this.vega_tab1.ControlId.ControlIdType = Microsoft.Office.Tools.Ribbon.RibbonControlIdType.Office;
            this.vega_tab1.Groups.Add(this.Vega_group1);
            this.vega_tab1.Groups.Add(this.group1);
            this.vega_tab1.Groups.Add(this.group2);
            this.vega_tab1.Label = "Вега";
            this.vega_tab1.Name = "vega_tab1";
            // 
            // Vega_group1
            // 
            this.Vega_group1.Items.Add(this.buttonText1);
            this.Vega_group1.Items.Add(this.buttonSumWorkTask);
            this.Vega_group1.Label = "Функции";
            this.Vega_group1.Name = "Vega_group1";
            // 
            // buttonText1
            // 
            this.buttonText1.Label = "Вывести строку ресурсов для КХР (Текст1)";
            this.buttonText1.Name = "buttonText1";
            this.buttonText1.OfficeImageId = "FileServerMenu";
            this.buttonText1.ScreenTip = "Заполнение поля Текст1";
            this.buttonText1.ShowImage = true;
            this.buttonText1.SuperTip = "Вывод строки ресурсов для КХР (поле Текст1) для представления \"Сетевой график\"";
            this.buttonText1.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.button1_Click);
            // 
            // buttonSumWorkTask
            // 
            this.buttonSumWorkTask.Label = "Посчитать трудозатраты для задач (Число1)";
            this.buttonSumWorkTask.Name = "buttonSumWorkTask";
            this.buttonSumWorkTask.OfficeImageId = "OutlineShowDetail";
            this.buttonSumWorkTask.ScreenTip = "Заполнение поля Число1";
            this.buttonSumWorkTask.ShowImage = true;
            this.buttonSumWorkTask.SuperTip = resources.GetString("buttonSumWorkTask.SuperTip");
            this.buttonSumWorkTask.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.buttonSumWorkTask_Click);
            // 
            // group1
            // 
            this.group1.Items.Add(this.ButtonLoadData);
            this.group1.Items.Add(this.buttonApprovalReport);
            this.group1.Items.Add(this.buttonHistoryChanges);
            this.group1.Items.Add(this.buttonСurrentTasks);
            this.group1.Label = "Управление изменениями проекта";
            this.group1.Name = "group1";
            // 
            // ButtonLoadData
            // 
            this.ButtonLoadData.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.ButtonLoadData.Description = "Формирование Предложений о внесении изменений в КХР (ССГ)";
            this.ButtonLoadData.Image = global::ProjectAddIn_Vega_v._1.Properties.Resources.Icon_createReport;
            this.ButtonLoadData.Label = "Формирование предложений";
            this.ButtonLoadData.Name = "ButtonLoadData";
            this.ButtonLoadData.OfficeImageId = "ReviewNewComment";
            this.ButtonLoadData.ScreenTip = "Формирование предложений";
            this.ButtonLoadData.ShowImage = true;
            this.ButtonLoadData.SuperTip = "Формирование Предложений о внесении изменений в КХР (ССГ) по форме предприятия";
            this.ButtonLoadData.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ButtonLoadData_Click);
            // 
            // buttonApprovalReport
            // 
            this.buttonApprovalReport.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.buttonApprovalReport.Description = "Утверждение изменений";
            this.buttonApprovalReport.Image = global::ProjectAddIn_Vega_v._1.Properties.Resources.Icon_approvalReport;
            this.buttonApprovalReport.Label = "Утверждение изменений";
            this.buttonApprovalReport.Name = "buttonApprovalReport";
            this.buttonApprovalReport.ScreenTip = "Утверждение изменений";
            this.buttonApprovalReport.ShowImage = true;
            this.buttonApprovalReport.SuperTip = "Утверждение изменений в проекте - обновление базового плана, обновление заметок д" +
    "ля задач";
            this.buttonApprovalReport.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.buttonApprovalReport_Click);
            // 
            // buttonHistoryChanges
            // 
            this.buttonHistoryChanges.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.buttonHistoryChanges.Description = "История изменений";
            this.buttonHistoryChanges.Image = global::ProjectAddIn_Vega_v._1.Properties.Resources.Icon_historyChanges;
            this.buttonHistoryChanges.Label = "История изменений";
            this.buttonHistoryChanges.Name = "buttonHistoryChanges";
            this.buttonHistoryChanges.ScreenTip = "История изменений";
            this.buttonHistoryChanges.ShowImage = true;
            this.buttonHistoryChanges.SuperTip = "История изменений задач со ссылками на утверждённые отсканированные отчёты";
            this.buttonHistoryChanges.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.buttonHistoryChanges_Click);
            // 
            // buttonСurrentTasks
            // 
            this.buttonСurrentTasks.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.buttonСurrentTasks.Description = "Текущие задачи";
            this.buttonСurrentTasks.Image = global::ProjectAddIn_Vega_v._1.Properties.Resources.Icon_currentTasks;
            this.buttonСurrentTasks.Label = "Текущие задачи";
            this.buttonСurrentTasks.Name = "buttonСurrentTasks";
            this.buttonСurrentTasks.ScreenTip = "Текущие задачи";
            this.buttonСurrentTasks.ShowImage = true;
            this.buttonСurrentTasks.SuperTip = "Формирование списка текущих задач за выбранный период для печати";
            this.buttonСurrentTasks.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.buttonСurrentTasks_Click);
            // 
            // group2
            // 
            this.group2.Items.Add(this.ButtonAddResource);
            this.group2.Items.Add(this.ButtonInsertName);
            this.group2.Items.Add(this.ButtonInsertEmail);
            this.group2.Label = "Адресная книга Outlook";
            this.group2.Name = "group2";
            // 
            // ButtonAddResource
            // 
            this.ButtonAddResource.Label = "Вставить ресурс";
            this.ButtonAddResource.Name = "ButtonAddResource";
            this.ButtonAddResource.OfficeImageId = "DistributionListAddNewMember";
            this.ButtonAddResource.ScreenTip = "Вставка ресурса на лист ресурсов";
            this.ButtonAddResource.ShowImage = true;
            this.ButtonAddResource.SuperTip = "Вставка ресурса из адрессной книги Outlook в представлении \"Лист ресурсов\"";
            this.ButtonAddResource.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ButtonAddResource_Click);
            // 
            // ButtonInsertName
            // 
            this.ButtonInsertName.Label = "Вставить ФИО";
            this.ButtonInsertName.Name = "ButtonInsertName";
            this.ButtonInsertName.OfficeImageId = "MailSelectNames";
            this.ButtonInsertName.ScreenTip = "Вставка ФИО из адрессной книги Outlook";
            this.ButtonInsertName.ShowImage = true;
            this.ButtonInsertName.SuperTip = "Вставка ФИО из адресной книги Outlook в ячейку (если ячейка может принять текст)";
            this.ButtonInsertName.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ButtonInsertName_Click);
            // 
            // ButtonInsertEmail
            // 
            this.ButtonInsertEmail.Label = "Вставить E-MAIL";
            this.ButtonInsertEmail.Name = "ButtonInsertEmail";
            this.ButtonInsertEmail.OfficeImageId = "AddressBook";
            this.ButtonInsertEmail.ShowImage = true;
            this.ButtonInsertEmail.SuperTip = "Вставка E-MAIL из адресной книги Outlook в ячейку (если ячейка может принять текс" +
    "т)";
            this.ButtonInsertEmail.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.ButtonInsertEmail_Click);
            // 
            // Ribbon2
            // 
            this.Name = "Ribbon2";
            this.RibbonType = "Microsoft.Project.Project";
            this.Tabs.Add(this.vega_tab1);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon2_Load);
            this.vega_tab1.ResumeLayout(false);
            this.vega_tab1.PerformLayout();
            this.Vega_group1.ResumeLayout(false);
            this.Vega_group1.PerformLayout();
            this.group1.ResumeLayout(false);
            this.group1.PerformLayout();
            this.group2.ResumeLayout(false);
            this.group2.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab vega_tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup Vega_group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonText1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton ButtonLoadData;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonApprovalReport;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonHistoryChanges;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonСurrentTasks;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttonSumWorkTask;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group2;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton ButtonInsertName;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton ButtonInsertEmail;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton ButtonAddResource;
    }

    partial class ThisRibbonCollection
    {
        internal Ribbon2 Ribbon2
        {
            get { return this.GetRibbon<Ribbon2>(); }
        }
    }
}

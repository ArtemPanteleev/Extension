using Microsoft.Office.Tools.Ribbon;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using MSProject = Microsoft.Office.Interop.MSProject;
using System.Diagnostics;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace ProjectAddIn_Vega_v._1
{
    public partial class Ribbon2
    {// public event Action button1_Clicked;
        
        private void Ribbon2_Load(object sender, RibbonUIEventArgs e)
        {

        }

        //===========Функция поиска дискриптора (Handle) окна MS Project по имени активного проекта===========
        public static IntPtr WinGetHandle(string wName)
        {
            foreach (Process pList in Process.GetProcesses())
                if (pList.MainWindowTitle.Contains(wName))
                    return pList.MainWindowHandle;
            return IntPtr.Zero;
        }

        //===========Обработчик нажатия кнопки "Вывести строку ресурсов для КХР (Текст1)"===========
        public void button1_Click(object sender, RibbonControlEventArgs e)
        {
            int countTasks;
            double ResWork = 0;
            int j = 0;
            string StrCalcRes = "";

            //Приложение MS Project - объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;

            countTasks = ActiveMSproject.Tasks.Count;

            for (int i = 1; i <= countTasks; i++)
            {
                foreach (var A in ActiveMSproject.Tasks[i].Assignments)
                {
                    j++;
                      ResWork = ActiveMSproject.Tasks[i].Assignments[j].Work / 60;
                      StrCalcRes += ActiveMSproject.Tasks[i].Assignments[j].ResourceName + " - " + ResWork.ToString() + " ч; ";
                }
                StrCalcRes = StrCalcRes.TrimEnd(';',' ');
                ActiveMSproject.Tasks[i].Text1 = StrCalcRes;
                j = 0;
                ResWork = 0;
                StrCalcRes = "";

            }
                  
        }

        //===========Обработчик нажатия кнопки для вызова формы "Формирование предложений"===========
        FormLoadReport FormDataLoad;
        private void ButtonLoadData_Click(object sender, RibbonControlEventArgs e)
        {
            //Приложение MS Project - объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;
            //Приводим тип дискриптора IntPtr к IWin32Window (определили окно-родитель)
            IWin32Window w = Control.FromHandle(WinGetHandle(MSProjectApp.ActiveWindow.Caption));

            if (FormDataLoad == null)
            {
                FormDataLoad = new FormLoadReport();
                FormDataLoad.Show(w);
                


            }
            else
            {
                FormDataLoad.Activate();
                if (FormDataLoad.Visible == false)
                {
                    FormDataLoad.Visible = true;
                }
                if (FormDataLoad.WindowState == FormWindowState.Minimized)
                {
                    FormDataLoad.WindowState = FormWindowState.Normal;
                    FormDataLoad.Visible = true;
                }
            }
        }

        //===========Обработчик нажатия кнопки для вызова формы "Утверждение изменений"===========
        FormApprovalReport FormApprovalChanges;
        private void buttonApprovalReport_Click(object sender, RibbonControlEventArgs e)
        {
            //Приложение MS Project - объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;
            //Приводим тип дискриптора IntPtr к IWin32Window (определили окно-родитель)
            IWin32Window w = Control.FromHandle(WinGetHandle(MSProjectApp.ActiveWindow.Caption));

            if (FormApprovalChanges == null)
            {
                FormApprovalChanges = new FormApprovalReport();
                FormApprovalChanges.Show(w);
            }
            else
            {
                FormApprovalChanges.Activate();
                if (FormApprovalChanges.Visible == false)
                {
                    FormApprovalChanges.Visible = true; 
                }
                if (FormApprovalChanges.WindowState == FormWindowState.Minimized)
                {
                    FormApprovalChanges.WindowState = FormWindowState.Normal;
                    FormApprovalChanges.Visible = true;
                }
            }
        }

        //===========Обработчик нажатия кнопки для вызова формы "История изменений"===========
        FormHistoryChanges FormHistoryChangesObj;
        private void buttonHistoryChanges_Click(object sender, RibbonControlEventArgs e)
        {
            //Приложение MS Project - объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;
            //Приводим тип дискриптора IntPtr к IWin32Window (определили окно-родитель)
            IWin32Window w = Control.FromHandle(WinGetHandle(MSProjectApp.ActiveWindow.Caption));

            if (FormHistoryChangesObj == null)
            {
                FormHistoryChangesObj = new FormHistoryChanges();
                FormHistoryChangesObj.Show(w);
            }
            else
            {
                FormHistoryChangesObj.Activate();
                if (FormHistoryChangesObj.Visible == false)
                {
                    FormHistoryChangesObj.Visible = true;
                    

                }
                if (FormHistoryChangesObj.WindowState == FormWindowState.Minimized)
                {
                    FormHistoryChangesObj.WindowState = FormWindowState.Normal;
                    FormHistoryChangesObj.Visible = true;
                    
                }
            }
        }

        //===========Обработчик нажатия кнопки для вызова формы "Текущие задачи"===========
        FormCurrentTasks FormCurrentTasksObj;
        private void buttonСurrentTasks_Click(object sender, RibbonControlEventArgs e)
        {
            //Приложение MS Project - объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;
            //Приводим тип дискриптора IntPtr к IWin32Window (определили окно-родитель)
            IWin32Window w = Control.FromHandle(WinGetHandle(MSProjectApp.ActiveWindow.Caption));

            if (FormCurrentTasksObj == null)
            {
                FormCurrentTasksObj = new FormCurrentTasks();
                FormCurrentTasksObj.Show(w);
            }
            else
            {
                FormCurrentTasksObj.Activate();
                if (FormCurrentTasksObj.Visible == false)
                {
                    FormCurrentTasksObj.Visible = true; ;
                }
                if (FormCurrentTasksObj.WindowState == FormWindowState.Minimized)
                {
                    FormCurrentTasksObj.WindowState = FormWindowState.Normal;
                    FormCurrentTasksObj.Visible = true;

                }
            }

        }

        //===========Обработчик нажатия кнопки "Посчитать трудозатраты для задач (Число 1)"===========
        private void buttonSumWorkTask_Click(object sender, RibbonControlEventArgs e)
        {
            int countTasks;
            double ResWork = 0;
            int j = 0;

            //Приложение MS Project - объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;

            countTasks = ActiveMSproject.Tasks.Count;

            for (int i = 1; i <= countTasks; i++)
            {
                foreach (var A in ActiveMSproject.Tasks[i].Assignments)
                {
                    j++;
                    ResWork = ResWork+ActiveMSproject.Tasks[i].Assignments[j].Number1;
                    //StrCalcRes += ActiveMSproject.Tasks[i].Assignments[j].ResourceName + " - " + ResWork.ToString() + " ч; ";
                }
                //StrCalcRes = StrCalcRes.
                //End(';', ' ');
                ActiveMSproject.Tasks[i].Number1 = ResWork;
                j = 0;
                ResWork = 0;
                
            }
        }

        
        //===========Обработчик нажатия кнопки "Вставить ФИО из MS Outlook"===========
        private void ButtonInsertName_Click(object sender, RibbonControlEventArgs e)
        {
            //Приложение MS Project - объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;
            //Приложение MS Outlook - объявляем и присваиваем значение
            Outlook.Application outlookApp = new Microsoft.Office.Interop.Outlook.Application();

            //Запускаем NamesDialog - для выбора пользователя
            Outlook.SelectNamesDialog NamesDialog = outlookApp.Session.GetSelectNamesDialog();
            NamesDialog.NumberOfRecipientSelectors = Outlook.OlRecipientSelectors.olShowTo;
            NamesDialog.Caption = "Поиск ресурса для вставки ФИО";
            NamesDialog.ToLabel = "Добавить";
            NamesDialog.ForceResolution = true;
            NamesDialog.Display();
            ////Сворачиваем и разворачиваем NamesDialog чтобы он не висел в панели задач
            //outlookApp.ActiveInspector().WindowState = Outlook.OlWindowState.olMinimized;
            //outlookApp.ActiveInspector().WindowState = Outlook.OlWindowState.olMaximized;

            string Names = "";
            foreach (Outlook.Recipient DlgRecipients in NamesDialog.Recipients)
            {
                Names = Names + DlgRecipients.Name + "; ";
            }
            MSProjectApp.SetActiveCell(Names, false);

        }

        //===========Обработчик нажатия кнопки "Вставить E-MAIL из MS Outlook"===========
        private void ButtonInsertEmail_Click(object sender, RibbonControlEventArgs e)
        {
            // Приложение MS Project -объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;
            //Приложение MS Outlook - объявляем и присваиваем значение
            Outlook.Application outlookApp = new Microsoft.Office.Interop.Outlook.Application();


            //Запускаем NamesDialog - для выбора пользователя
            Outlook.SelectNamesDialog NamesDialog = outlookApp.Session.GetSelectNamesDialog();
            NamesDialog.NumberOfRecipientSelectors = Outlook.OlRecipientSelectors.olShowTo;
            NamesDialog.Caption = "Поиск ресурса для вставки E-MAIL";
            NamesDialog.ToLabel = "Добавить";
            NamesDialog.ForceResolution = true;
            NamesDialog.Display();
            ////Сворачиваем и разворачиваем NamesDialog чтобы он не висел в панели задач
            //outlookApp.ActiveInspector().WindowState = Outlook.OlWindowState.olMinimized;
            //outlookApp.ActiveInspector().WindowState = Outlook.OlWindowState.olMaximized;

            string Emails = "";
            foreach (Outlook.Recipient DlgRecipients in NamesDialog.Recipients)
            {
                Emails = Emails + DlgRecipients.AddressEntry.GetExchangeUser().PrimarySmtpAddress + ";";
            }
            Emails = Emails.TrimEnd(';');
            MSProjectApp.SetActiveCell(Emails, false);
             
        }

        //===========Обработчик нажатия кнопки "Вставить ресурс из MS Outlook"===========
        private void ButtonAddResource_Click(object sender, RibbonControlEventArgs e)
        {
            //Приложение MS Project - объявляем и присваиваем значение
            MSProject.Application MSProjectApp = Globals.ThisAddIn.Application;
            //Активный проект MS Project - объявляем и присваиваем значение через Приложение MS Project
            MSProject.Project ActiveMSproject = MSProjectApp.ActiveProject;
            //Запускаем адрессную книгу Outlook для добавления ресурсов
            MSProjectApp.ResourceAddressBook();
        }
    }
}

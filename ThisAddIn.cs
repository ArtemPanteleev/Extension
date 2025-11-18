using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using MyProject = Microsoft.Office.Interop.MSProject;
using Office = Microsoft.Office.Core;

namespace ProjectAddIn_Vega_v._1
{
    public partial class ThisAddIn
    {
        // переопределяем метод CreateRibbonExtensibilityObject и возвращается XML-класс с именем Ribbon2
        /*
        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
          //     var ribbon = new Ribbon2().button1_Click;
            //  ribbon.button1_Clicked += ribbon_button1_Clicked;
            //   return Globals.Factory.GetRibbonFactory().CreateRibbonManager(new Microsoft.Office.Tools.Ribbon.IRibbonExtension[] { ribbon });
             //  return new Ribbon2();
            //   return new Microsoft.Office.Tools.Ribbon.IRibbonExtension[] { new Ribbon2() };
            
         }
        
        private void ribbon_button1_Clicked()
        {
            

          
        }
      */
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            //  new Ribbon2().button1.
          //  Globals.Ribbons.Ribbon2.button1.Click += ribbon_button1_Clicked;

        }
            
               

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        #region Код, автоматически созданный VSTO

        /// <summary>
        /// Требуемый метод для поддержки конструктора — не изменяйте 
        /// содержимое этого метода с помощью редактора кода.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}

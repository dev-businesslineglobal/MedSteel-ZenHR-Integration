using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll
{
   public class ViewJE
    {
        private SAPbouiCOM.Form frmViewJE;
        public System.Data.DataTable dtJE;
        private SAPbouiCOM.DataTable dtViewJE;
        private SAPbouiCOM.Matrix mtViewJE;
        private SAPbouiCOM.Column colActCode, colActDesc,colCostCenter,colProject,colBranch, colDRAmt, colCRAmt;
        private int index;
        public void LoadViewJE()
        {
            try
            {          
                GlobalVariables.oGFun.LoadXML(frmViewJE, GlobalVariables.viewjeID, GlobalVariables.viewjexml);
                frmViewJE = EventHandler.oApplication.Forms.Item(GlobalVariables.viewjeID);
                dtViewJE = frmViewJE.DataSources.DataTables.Item("dtViewJE");
                mtViewJE = frmViewJE.Items.Item("mtViewJE").Specific;
                colActCode = mtViewJE.Columns.Item("colActCode");
                colActDesc = mtViewJE.Columns.Item("colActName");
                colCostCenter = mtViewJE.Columns.Item("colCostCen");
                colProject = mtViewJE.Columns.Item("colProject");
                colBranch = mtViewJE.Columns.Item("colBranch");
                colDRAmt = mtViewJE.Columns.Item("colDRAmt");
                colCRAmt = mtViewJE.Columns.Item("colCRAmt");
                colActCode.DataBind.Bind("dtViewJE", "AcctCode");
                colActDesc.DataBind.Bind("dtViewJE", "AcctName");
                colCostCenter.DataBind.Bind("dtViewJE", "CostCenter");
                colProject.DataBind.Bind("dtViewJE", "Project");
                colBranch.DataBind.Bind("dtViewJE", "Branch");
                colDRAmt.DataBind.Bind("dtViewJE", "DRAmt");
                colCRAmt.DataBind.Bind("dtViewJE", "CRAmt");
                if (this.dtJE != null && this.dtJE.Rows.Count > 0)
                {
                    this.dtViewJE.Rows.Clear();
                    foreach(System.Data.DataRow d in this.dtJE.Rows)
                    {                        
                        this.index = this.dtViewJE.Rows.Count;
                        this.dtViewJE.Rows.Add();
                        this.dtViewJE.SetValue("AcctCode", index, d["AcctCode"]);
                        this.dtViewJE.SetValue("CostCenter", index, d["CostCenter"]);
                        this.dtViewJE.SetValue("DRAmt", index, Convert.ToDouble(d["DRAmt"]));
                        this.dtViewJE.SetValue("CRAmt", index, Convert.ToDouble(d["CRAmt"]));
                    }
                    mtViewJE.LoadFromDataSource();
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Load XML Method in Element Master Data Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }
    }
}

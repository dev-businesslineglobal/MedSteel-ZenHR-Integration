using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll
{
    public class PayrolList
    {
        private SAPbouiCOM.Form frmPayrolList;
        private SAPbouiCOM.DataTable dtList;
        private SAPbouiCOM.Matrix mtList;
        private SAPbouiCOM.Column colDocEntry, colDocNum,colCurrId,colPayrol,colPeriod;
        private SAPbouiCOM.EditText txtSearch;
        private SAPbouiCOM.Item btnSearch;
        private SAPbouiCOM.ComboBox cmbSearch;
        private string strFilter;
        public static string sDocEntry,sDocNum,sCurrId,sPayroll,sPeriod,sPaymentType;
        public void LoadPayrolList()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmPayrolList, GlobalVariables.payrollistID, GlobalVariables.payrollistxml);
                frmPayrolList = EventHandler.oApplication.Forms.Item(GlobalVariables.payrollistID);                
                this.dtList = frmPayrolList.DataSources.DataTables.Item("dtList");
                this.mtList = frmPayrolList.Items.Item("mtList").Specific;
                this.colDocEntry = mtList.Columns.Item("colDEntry");
                this.colDocNum = mtList.Columns.Item("colDocNum");
                this.colCurrId = mtList.Columns.Item("colCurrId");
                this.colPayrol = mtList.Columns.Item("colPayrol");
                this.colPeriod = mtList.Columns.Item("colPeriod");
                this.colDocEntry.DataBind.Bind("dtList", "DocEntry");
                this.colDocNum.DataBind.Bind("dtList", "DocNum");
                this.colCurrId.DataBind.Bind("dtList", "CurrId");
                this.colPayrol.DataBind.Bind("dtList", "Payrol");
                this.colPeriod.DataBind.Bind("dtList", "Period");
                this.txtSearch = frmPayrolList.Items.Item("txtSearch").Specific;
                this.cmbSearch = frmPayrolList.Items.Item("cmbSearch").Specific;
                this.btnSearch = frmPayrolList.Items.Item("btnSearch");
                this.cmbSearch.ValidValues.Add("DocEntry", "DocEntry");
                this.cmbSearch.ValidValues.Add("DocNum", "DocNum");
                this.cmbSearch.ValidValues.Add("U_CurrId", "Curr ID");
                this.cmbSearch.ValidValues.Add("U_PayrolID", "Payrol");
                this.cmbSearch.ValidValues.Add("U_Period", "Period");
                this.cmbSearch.ValidValues.Add("Remarks", "Remarks");
                this.cmbSearch.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                this.cmbSearch.Item.DisplayDesc = true;
                this.cmbSearch.Select(1, SAPbouiCOM.BoSearchKey.psk_Index);
                PopulateMatrix();
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(ex.Message.ToString(), BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }
        private void PopulateMatrix()
        {
            try
            {
                frmPayrolList.Freeze(true);
                SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strQuery = "";
                strFilter = @" WHERE UPPER(TO_VARCHAR(""" + this.cmbSearch.Value + @""")) LIKE '%" + Convert.ToString(this.txtSearch.Value).ToUpper() + "%'";
                if (sPaymentType == "Salary")
                {
                    strQuery = @"SELECT * FROM (SELECT DISTINCT m.""DocEntry"",m.""DocNum"",""Name"" AS ""U_PayrolID"",m.""U_Period"",m.""U_CurrId"",TO_VARCHAR(m.""Remark"") AS ""Remarks"" FROM ""@PPRO"" m
                               INNER JOIN ""@PPRO1"" d ON m.""DocEntry"" = d.""DocEntry""
                               LEFT JOIN ""@PPRM"" p ON m.""U_PayrolID"" = p.""Code""
                               WHERE ""U_JENO"" IS NOT NULL AND m.""Status"" <> 'C') x " + strFilter +
                               @" ORDER BY x.""DocNum""";
                }
                else
                {
                    strQuery = @"SELECT * FROM (SELECT DISTINCT m.""DocEntry"",m.""DocNum"",""Name"" ""U_PayrolID"",'' ""U_Period"",m.""U_CurrId"",TO_VARCHAR(m.""Remark"") AS ""Remarks"" FROM ""@PFSM"" m
                               INNER JOIN ""@PFSM1"" d ON m.""DocEntry"" = d.""DocEntry""
                               LEFT JOIN OHEM o ON d.""U_EmpCode"" = o.""Code""
                               LEFT JOIN ""@PPRM"" p ON o.""U_Payroll"" = p.""Code""
                               WHERE ""U_JENO"" IS NOT NULL AND m.""Status"" <> 'C') " + strFilter +
                               @" ORDER BY ""DocNum""";
                }
                rset.DoQuery(strQuery);
                this.dtList.Rows.Clear();
                if (rset.RecordCount > 0)
                {
                    this.dtList.Rows.Add(rset.RecordCount);
                    for (int i = 0; i < rset.RecordCount; i++)
                    {
                        this.dtList.SetValue("DocEntry", i, Convert.ToString(rset.Fields.Item("DocEntry").Value));
                        this.dtList.SetValue("DocNum", i, Convert.ToString(rset.Fields.Item("DocNum").Value));
                        this.dtList.SetValue("CurrId", i, Convert.ToString(rset.Fields.Item("U_CurrId").Value));
                        this.dtList.SetValue("Payrol", i, Convert.ToString(rset.Fields.Item("U_PayrolID").Value));
                        this.dtList.SetValue("Period", i, Convert.ToString(rset.Fields.Item("U_Period").Value));
                        this.dtList.SetValue("Remarks", i, Convert.ToString(rset.Fields.Item("Remarks").Value));
                        rset.MoveNext();
                    }
                }
                mtList.LoadFromDataSource();
                frmPayrolList.Freeze(false);
            }
            catch(Exception ex)
            {
                frmPayrolList.Freeze(false);
                throw ex;
            }
        }
        public void ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, ref bool BubbleEvent)
        {
            try
            {
                switch (pVal.EventType)
                {

                    case SAPbouiCOM.BoEventTypes.et_DOUBLE_CLICK:
                        {
                            if (pVal.ItemUID == "mtList" && pVal.Row > 0)
                            {
                                sDocEntry = Convert.ToString((mtList.Columns.Item(colDocEntry.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                sDocNum = Convert.ToString((mtList.Columns.Item(colDocNum.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                sCurrId = Convert.ToString((mtList.Columns.Item(colCurrId.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                sPayroll = Convert.ToString((mtList.Columns.Item(colPayrol.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                sPeriod = Convert.ToString((mtList.Columns.Item(colPeriod.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                frmPayrolList.Close();
                            }
                        }
                        break;
                    case SAPbouiCOM.BoEventTypes.et_CLICK:
                        {
                            if (pVal.ItemUID == "btnSearch")
                            {
                                PopulateMatrix();
                            }
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(ex.Message.ToString(), BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }
    }
}

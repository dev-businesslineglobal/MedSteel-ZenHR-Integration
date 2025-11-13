using Payroll.Models;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Data;
using Payroll.Application_Layer.Transactions;



namespace Payroll
{
    public class PayrolProcess
    {
        private SAPbouiCOM.Form frmPayrolProcess;
        private SAPbouiCOM.DBDataSource oDBDSHeader;
        private SAPbouiCOM.DataTable dtNotProc, dtProc;
        private SAPbouiCOM.Matrix mtNotProc, mtProc;
        private SAPbouiCOM.EditText txtCostCenter, txtEmpCode, txtEmpName, txtRemark, txtPDate,txtExchnageRate, txtExchRate;
        private SAPbouiCOM.CheckBox SyncEmployees;
        private SAPbouiCOM.Item btnViewJE, btnMovetoUnPost, btnSearch, btnSelect, btnClear, btnPSelect, btnPClear;
        private SAPbouiCOM.ComboBox cmbPayrollId, cmbDepartment, cmbProject, cmbPostToSBO, cmbCurrId, cmdPosition, cmbYear, cmbMonth;
        private SAPbouiCOM.Folder fldNotProc;
        private System.Data.DataTable dtDistribution, dtDistributionProcess, dtElemetns, dtEmployees, dtELTransaction, dtAdvance, dtLoan, dtWOPLeave, dtNegEmployees, dtDeductionAdjustment,dtJournalEntry, dtBranches;
        private System.Data.DataTable salaryTable;

        private System.Data.DataTable dtVJE, dtPreviousAdjustment, dtProEmp, dtSalaryBR, dtOvertime, dtAttendancePro;
        private SAPbouiCOM.StaticText oStatic;
        private DateTime StartDate, EndDate, JoinDate, PStartDate, PEndDate;
        private string WeekDay, strFilter, EmpCodes, strNextPeriod, strEmpCode, strEmpId, AttendanceActivation, strQuery;
        SAPbobsCOM.Recordset oRecordset;
        private List<Journalentryline> JournalEntryLines;
        string BasicGL = "", ClearingGL = "", TaxAccount = "", CompanySocialAccount = "", EmployeeSocialAccount = "", JobTitle = "", EmpType = "";
        private SAPbouiCOM.ProgressBar oProgress;
        private string _sessionId;
        private static string accessToken,Password;
        string EmployeeCodes, Elements, ProcessedJEQuery = string.Empty;
        private SAPbouiCOM.Column colSRNo, colSelect, colEmpCode, colEmpName, colBSalary, colGSalary, colAdd, colDed, colCont, colOTime, colTax, colNetPay, colBal;
        private SAPbouiCOM.Column colPSRNo, colPSelect, colPEmpCode, colPEmpName, colPBSalary, colPGSalary, colPAdd, colPDed, colPCont, colPOTime, colPTax, colPNetPay, colPJENo, colPDocNum;
        SAPbobsCOM.Recordset rset; 
        private static List<PayrollGroup> aList = null;
        public void LoadPayrolProcess()
        {
            try
            {
                try
                {
                    GlobalVariables.oGFun.LoadXML(frmPayrolProcess, GlobalVariables.payrolprocessID, GlobalVariables.payrolprocessxml);
                    frmPayrolProcess = EventHandler.oApplication.Forms.Item(GlobalVariables.payrolprocessID);
                    oDBDSHeader = frmPayrolProcess.DataSources.DBDataSources.Item(0);
                    this.btnViewJE = frmPayrolProcess.Items.Item("btnViewJE");
                    this.btnMovetoUnPost = frmPayrolProcess.Items.Item("btnMove");
                    this.btnSearch = frmPayrolProcess.Items.Item("btnSearch");
                    this.btnSelect = frmPayrolProcess.Items.Item("btnSelect");
                    this.btnClear = frmPayrolProcess.Items.Item("btnClear");
                    this.btnPSelect = frmPayrolProcess.Items.Item("btnPSelect");
                    this.btnPClear = frmPayrolProcess.Items.Item("btnPClear");
                    txtExchRate = frmPayrolProcess.Items.Item("txtExchRat").Specific;

                    dtNotProc = frmPayrolProcess.DataSources.DataTables.Item("dtNotProc");
                    dtProc = frmPayrolProcess.DataSources.DataTables.Item("dtProc");
                    cmbPayrollId = frmPayrolProcess.Items.Item("cmbPayId").Specific;
                    cmbYear = frmPayrolProcess.Items.Item("cmbYear").Specific;
                    cmbDepartment = frmPayrolProcess.Items.Item("cmbDept").Specific;
                    txtEmpCode = frmPayrolProcess.Items.Item("txtEmpCode").Specific;
                    txtEmpName = frmPayrolProcess.Items.Item("txtEmpName").Specific;
                    cmbMonth = frmPayrolProcess.Items.Item("cmbMonth").Specific;
                    cmbPostToSBO = frmPayrolProcess.Items.Item("cmbPostSbo").Specific;
                    cmbCurrId = frmPayrolProcess.Items.Item("cmbCurrId").Specific;
                    txtRemark = frmPayrolProcess.Items.Item("txtRemark").Specific;
                    txtPDate = frmPayrolProcess.Items.Item("txtPDate").Specific;
                    fldNotProc = frmPayrolProcess.Items.Item("fldNotProc").Specific;
                    mtNotProc = frmPayrolProcess.Items.Item("mtNotProc").Specific;
                    colSRNo = mtNotProc.Columns.Item("colSRNo");
                    colSelect = mtNotProc.Columns.Item("colSelect");
                    colEmpCode = mtNotProc.Columns.Item("colEmpCode");
                    colEmpName = mtNotProc.Columns.Item("colEmpName");
                    colBSalary = mtNotProc.Columns.Item("colBSalary");
                    colGSalary = mtNotProc.Columns.Item("colGSalary");
                    colAdd = mtNotProc.Columns.Item("colAdd");
                    colDed = mtNotProc.Columns.Item("colDed");
                    colCont = mtNotProc.Columns.Item("colCont");
                    colOTime = mtNotProc.Columns.Item("colOTime");
                    colTax = mtNotProc.Columns.Item("colTax");
                    colNetPay = mtNotProc.Columns.Item("colNetPay");
                    colBal = mtNotProc.Columns.Item("colBal");

                    colSRNo.DataBind.Bind("dtNotProc", "SRNo");
                    colSelect.DataBind.Bind("dtNotProc", "CSelect");
                    colEmpCode.DataBind.Bind("dtNotProc", "EmpCode");
                    colEmpName.DataBind.Bind("dtNotProc", "EmpName");
                    colBSalary.DataBind.Bind("dtNotProc", "BSalary");
                    colGSalary.DataBind.Bind("dtNotProc", "GSalary");
                    colAdd.DataBind.Bind("dtNotProc", "Add");
                    colDed.DataBind.Bind("dtNotProc", "Ded");
                    colCont.DataBind.Bind("dtNotProc", "Cont");
                    colOTime.DataBind.Bind("dtNotProc", "OTime");
                    colTax.DataBind.Bind("dtNotProc", "Tax");
                    colNetPay.DataBind.Bind("dtNotProc", "NetPay");
                    colBal.DataBind.Bind("dtNotProc", "Bal");

                    mtProc = frmPayrolProcess.Items.Item("mtProc").Specific;
                    colPSRNo = mtProc.Columns.Item("colSRNo");
                    colPSelect = mtProc.Columns.Item("colSelect");
                    colPEmpCode = mtProc.Columns.Item("colEmpCode");
                    colPEmpName = mtProc.Columns.Item("colEmpName");
                    colPBSalary = mtProc.Columns.Item("colBSalary");
                    colPGSalary = mtProc.Columns.Item("colGSalary");
                    colPAdd = mtProc.Columns.Item("colAdd");
                    colPDed = mtProc.Columns.Item("colDed");
                    colPCont = mtProc.Columns.Item("colCont");
                    colPOTime = mtProc.Columns.Item("colOTime");
                    colPTax = mtProc.Columns.Item("colTax");
                    colPNetPay = mtProc.Columns.Item("colNetPay");
                    colPJENo = mtProc.Columns.Item("colJENo");
                    colPDocNum = mtProc.Columns.Item("colDocNum");
                    colPSRNo.DataBind.Bind("dtProc", "SRNo");
                    colPSelect.DataBind.Bind("dtProc", "CSelect");
                    colPEmpCode.DataBind.Bind("dtProc", "EmpCode");
                    colPEmpName.DataBind.Bind("dtProc", "EmpName");
                    colPBSalary.DataBind.Bind("dtProc", "BSalary");
                    colPGSalary.DataBind.Bind("dtProc", "GSalary");
                    colPAdd.DataBind.Bind("dtProc", "Add");
                    colPDed.DataBind.Bind("dtProc", "Ded");
                    colPCont.DataBind.Bind("dtProc", "Cont");
                    colPOTime.DataBind.Bind("dtProc", "OTime");
                    colPTax.DataBind.Bind("dtProc", "Tax");
                    colPNetPay.DataBind.Bind("dtProc", "NetPay");
                    colPJENo.DataBind.Bind("dtProc", "JENo");
                    colPDocNum.DataBind.Bind("dtProc", "DocNum");
                    colEmpCode.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colBSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colGSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colAdd.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colDed.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colCont.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colOTime.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colTax.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colNetPay.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colBal.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colPBSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colPGSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colPAdd.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colPDed.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colPCont.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colPTax.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colPOTime.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    colPNetPay.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                    rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    this.dtProEmp = new System.Data.DataTable();
                    this.dtProEmp.Columns.Add("EmpCode", typeof(string));

                    this.dtVJE = new System.Data.DataTable();
                    this.dtVJE.Columns.Add("AcctCode", typeof(string));
                    this.dtVJE.Columns.Add("AcctName", typeof(string));
                    this.dtVJE.Columns.Add("CostCenter", typeof(string));
                    this.dtVJE.Columns.Add("Project", typeof(string));
                    this.dtVJE.Columns.Add("Branch", typeof(string));
                    this.dtVJE.Columns.Add("DRAmt", typeof(decimal));
                    this.dtVJE.Columns.Add("CRAmt", typeof(decimal));

                    this.dtJournalEntry = new System.Data.DataTable();
                    this.dtJournalEntry.Columns.Add("BPLId", typeof(string));
                    this.dtJournalEntry.Columns.Add("Remark", typeof(string));
                    this.dtJournalEntry.Columns.Add("AcctCode", typeof(string));
                    this.dtJournalEntry.Columns.Add("AcctDesc", typeof(string));
                    this.dtJournalEntry.Columns.Add("Project", typeof(string));
                    this.dtJournalEntry.Columns.Add("CostCenter", typeof(string));
                    this.dtJournalEntry.Columns.Add("OcrCode2", typeof(string));
                    this.dtJournalEntry.Columns.Add("OcrCode3", typeof(string));
                    this.dtJournalEntry.Columns.Add("OcrCode4", typeof(string));
                    this.dtJournalEntry.Columns.Add("OcrCode5", typeof(string));
                    this.dtJournalEntry.Columns.Add("DRAmount", typeof(decimal));
                    this.dtJournalEntry.Columns.Add("CRAmount", typeof(decimal));

                    this.dtBranches = new System.Data.DataTable();
                    this.dtBranches.Columns.Add("BPLId", typeof(string));

                    this.dtDistributionProcess = new System.Data.DataTable();
                    this.dtDistributionProcess.Columns.Add("DocEntry", typeof(int));
                    this.dtDistributionProcess.Columns.Add("LineId", typeof(int));
                    this.dtDistributionProcess.Columns.Add("BPLID", typeof(string));
                    InitForm();
                }
                catch (Exception ex)
                {
                    EventHandler.oApplication.StatusBar.SetText("Load XML Method in Element Master Data Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Load XML Method in Element Master Data Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }
        public void InitForm()
        {
            try
            {
                frmPayrolProcess.Freeze(true);
                GlobalFunctions oFGN = new GlobalFunctions();
                frmPayrolProcess.PaneLevel = 1;
                this.fldNotProc.Select();
                SAPbobsCOM.Recordset rsetPayMaster = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                SAPbobsCOM.Recordset rsetPostions = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                SAPbobsCOM.Recordset rsetDepartments = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            


                //cmdPosition.ValidValues.Add("","");
                //cmbDepartment.ValidValues.Add("","");
                //string strQuery1 = @"SELECT ""U_dCode"",""U_dName"" FROM ""@OPOS""";
                //rsetPostions.DoQuery(strQuery1);
                //for (int i = 0; i < rsetPostions.RecordCount; i++)
                //{
                //    cmdPosition.ValidValues.Add(Convert.ToString(rsetPostions.Fields.Item("U_dCode").Value), Convert.ToString(rsetPostions.Fields.Item("U_dName").Value));
                //    rsetPostions.MoveNext();
                //}
                //string strQuery2 = @"SELECT DISTINCT ""U_dCode"",""U_dName"" FROM ""@ODEPT"" ";
                //rsetDepartments.DoQuery(strQuery2);
                //for (int i = 0; i < rsetDepartments.RecordCount; i++)
                //{
                //    cmbDepartment.ValidValues.Add(Convert.ToString(rsetDepartments.Fields.Item("U_dCode").Value), Convert.ToString(rsetDepartments.Fields.Item("U_dName").Value));
                //    rsetDepartments.MoveNext();
                //}
                //cmbPayrollId.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                //cmbPayrollId.Item.DisplayDesc = true;

                //this.dtDistribution = new System.Data.DataTable();
                //oFGN.setComboBoxCurrency(cmbCurrId, @"SELECT ""CurrCode"",""CurrName"" from OCRN ");

               
                //strQuery = $@"SELECT T0.""Rate"" FROM ORTT T0 WHERE T0.""Currency"" = 'IQD' AND T0.""RateDate"" ='{DateTime.Now.ToString("yyyyMMdd")}' ";
                //rsetPayMaster.DoQuery(strQuery);
                //if (rsetPayMaster.RecordCount > 0)
                //{
                //    txtExchnageRate.Value =Convert.ToString( rsetPayMaster.Fields.Item(0).Value);
                //}
                GlobalVariables.oGFun.LoadComboBox(cmbPayrollId, @"SELECT ""Code"",""Name"" FROM ""@PPRM"" ORDER BY ""Name""");

                GlobalVariables.oGFun.LoadComboBox(cmbYear, @"SELECT TO_VARCHAR(YEAR(CURRENT_DATE) - n) AS ""Code"", TO_VARCHAR(YEAR(CURRENT_DATE) - n) AS ""Name"" FROM (SELECT 0 AS n FROM DUMMY UNION ALL SELECT 1 FROM DUMMY UNION ALL SELECT 2 FROM DUMMY UNION ALL SELECT 3 FROM DUMMY UNION ALL SELECT 4 FROM DUMMY) AS years ORDER BY ""Name"" DESC");
                GlobalVariables.oGFun.LoadComboBox(cmbMonth, @"SELECT TO_VARCHAR(n) AS ""Code"", TO_VARCHAR(TO_DATE('2024-' || n || '-01'), 'Month') AS ""Name"" FROM (SELECT 1 AS n FROM DUMMY UNION ALL SELECT 2 FROM DUMMY UNION ALL SELECT 3 FROM DUMMY UNION ALL SELECT 4 FROM DUMMY UNION ALL SELECT 5 FROM DUMMY UNION ALL SELECT 6 FROM DUMMY UNION ALL SELECT 7 FROM DUMMY UNION ALL SELECT 8 FROM DUMMY UNION ALL SELECT 9 FROM DUMMY UNION ALL SELECT 10 FROM DUMMY UNION ALL SELECT 11 FROM DUMMY UNION ALL SELECT 12 FROM DUMMY) AS months ORDER BY n");
                GlobalVariables.oGFun.LoadComboBox(cmbCurrId, @"SELECT ""CurrCode"",""CurrName"" from OCRN ");


                cmbPostToSBO.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                cmbPostToSBO.Item.DisplayDesc = true;

                frmPayrolProcess.Freeze(false);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmPayrolProcess.Freeze(false);
            }
        }

        public bool ValidateAll()
        {
            try
            {
                if (string.IsNullOrWhiteSpace(Convert.ToString(this.cmbYear.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Year cannot be blank. Please select a year.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbYear").Click(SAPbouiCOM.BoCellClickType.ct_Regular);

                    return false;
                }

                if (string.IsNullOrWhiteSpace(Convert.ToString(this.cmbMonth.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Month cannot be blank. Please select a month.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbMonth").Click(SAPbouiCOM.BoCellClickType.ct_Regular);

                    return false;
                }

                if (this.mtNotProc.RowCount == 0)
                {
                    EventHandler.oApplication.StatusBar.SetText("There are no details to process.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }

                for (int i = 1; i <= mtNotProc.RowCount; i++)
                {
                    var checkBox = mtNotProc.Columns.Item(colSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox;
                    var netPayText = mtNotProc.Columns.Item(colNetPay.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText;

                    if (checkBox.Checked && Convert.ToDecimal(netPayText.Value) < 0)
                    {
                        EventHandler.oApplication.StatusBar.SetText("Net Pay cannot be less than zero. Please correct the value in the details.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                        return false;
                    }
                }

                bool hasSelection = false;
                for (int i = 1; i <= mtNotProc.RowCount; i++)
                {
                    var checkBox = mtNotProc.Columns.Item(colSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox;
                    if (checkBox.Checked)
                    {
                        hasSelection = true;
                        break;
                    }
                }

                if (!hasSelection)
                {
                    EventHandler.oApplication.StatusBar.SetText("No details are selected for processing. Please select at least one detail.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("An error occurred during validation: " + ex.Message, BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                throw; 
            }
        }
        public bool ValidateSync()
        {
            try
            {
                if (string.IsNullOrWhiteSpace(Convert.ToString(this.cmbYear.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Year cannot be blank. Please select a year.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbYear").Click(SAPbouiCOM.BoCellClickType.ct_Regular);

                    return false;
                }

                if (string.IsNullOrWhiteSpace(Convert.ToString(this.cmbMonth.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Month cannot be blank. Please select a month.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbMonth").Click(SAPbouiCOM.BoCellClickType.ct_Regular);

                    return false;
                }

               return true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("An error occurred during validation: " + ex.Message, BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                throw;
            }
        }

        public bool ValidateSearch()
        {
            try
            {
                if (Convert.ToString(this.cmbPayrollId.Value) == "")
                {
                    EventHandler.oApplication.StatusBar.SetText("PayrollID cannot be blank. Please select a PayrollID.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbPayId").Click(SAPbouiCOM.BoCellClickType.ct_Regular);

                    return false;
                }
                if (Convert.ToString(this.cmbYear.Value) == "")
                {
                    EventHandler.oApplication.StatusBar.SetText("Year cannot be blank. Please select a year.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbYear").Click(SAPbouiCOM.BoCellClickType.ct_Regular);

                    return false;
                }
                if (Convert.ToString(this.cmbMonth.Value) == "")
                {
                    EventHandler.oApplication.StatusBar.SetText("Month cannot be blank. Please select a month.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbMonth").Click(SAPbouiCOM.BoCellClickType.ct_Regular);

                    return false;
                }
                if (Convert.ToString(this.cmbCurrId.Value) == "")
                {
                    EventHandler.oApplication.StatusBar.SetText("Currency cannot be blank. Please select a Currency", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }


                return true;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        public bool ValidateAllProcessed()
        {
            try
            {
                if (string.IsNullOrWhiteSpace(Convert.ToString(this.cmbPayrollId.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("PayrollID cannot be blank. Please select a PayrollID.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbPayId").Click(SAPbouiCOM.BoCellClickType.ct_Regular);
                    return false;
                }
                if (string.IsNullOrWhiteSpace(Convert.ToString(this.cmbYear.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Year cannot be blank. Please select a year.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbYear").Click(SAPbouiCOM.BoCellClickType.ct_Regular); 
                    return false;
                }

                if (string.IsNullOrWhiteSpace(Convert.ToString(this.cmbMonth.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Month cannot be blank. Please select a month.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbMonth").Click(SAPbouiCOM.BoCellClickType.ct_Regular);
                    return false;
                }

               
                if (string.IsNullOrWhiteSpace(Convert.ToString(this.txtPDate.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Post Date cannot be blank. Please enter a post date.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("txtPDate").Click(SAPbouiCOM.BoCellClickType.ct_Regular); 
                    return false;
                }
                //if (string.IsNullOrWhiteSpace(Convert.ToString(this.txtExchnageRate.Value)))
                //{
                //    EventHandler.oApplication.StatusBar.SetText("Exchange Rate is Null....", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                //    frmPayrolProcess.Items.Item("exchange").Click(SAPbouiCOM.BoCellClickType.ct_Regular);
                //    return false;
                //}


                if (this.mtProc.RowCount == 0)
                {
                    EventHandler.oApplication.StatusBar.SetText("There are no details to post. Please add details before proceeding.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                if (this.mtProc.RowCount > 0)
                {
                    for (int i = 1; i <= mtProc.RowCount; i++)
                    {
                        if (Convert.ToBoolean((mtProc.Columns.Item(colPSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox).Checked) == true &&
                            (Convert.ToString((mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == "0" ||
                            Convert.ToString((mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == ""))
                            return true;
                    }
                    EventHandler.oApplication.StatusBar.SetText("There is no detail to post", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        public bool ValidateDataToBeUnpost()
        {
            try
            {
                if (string.IsNullOrWhiteSpace(Convert.ToString(this.cmbYear.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Year cannot be blank. Please select a year.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbYear").Click(SAPbouiCOM.BoCellClickType.ct_Regular); // Focus on the Year field
                    return false;
                }

                
                if (string.IsNullOrWhiteSpace(Convert.ToString(this.cmbMonth.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Month cannot be blank. Please select a month.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("cmbMonth").Click(SAPbouiCOM.BoCellClickType.ct_Regular); // Focus on the Month field
                    return false;
                }

           
                if (string.IsNullOrWhiteSpace(Convert.ToString(this.txtPDate.Value)))
                {
                    EventHandler.oApplication.StatusBar.SetText("Post Date cannot be blank. Please enter a post date.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    frmPayrolProcess.Items.Item("txtPDate").Click(SAPbouiCOM.BoCellClickType.ct_Regular); // Focus on the Post Date field
                    return false;
                }

              
                if (this.mtProc.RowCount == 0)
                {
                    EventHandler.oApplication.StatusBar.SetText("There are no details to post. Please add details before proceeding.", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                if (this.mtProc.RowCount > 0)
                {
                    for (int i = 1; i <= mtProc.RowCount; i++)
                    {
                        if (Convert.ToBoolean((mtProc.Columns.Item(colPSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox).Checked) == true &&
                            (Convert.ToString((mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == "0" ||
                            Convert.ToString((mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == ""))
                            return true;
                    }
                    EventHandler.oApplication.StatusBar.SetText("There is no detail to unpost", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        public void ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, ref bool BubbleEvent)
        {
            try
            {
                switch (pVal.EventType)
                {
                    case SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST:
                        {
                            SAPbouiCOM.IChooseFromListEvent oCFLEvento = null;
                            oCFLEvento = ((SAPbouiCOM.IChooseFromListEvent)(pVal));
                            string sCFL_ID = null;
                            sCFL_ID = oCFLEvento.ChooseFromListUID;
                            if (oCFLEvento.BeforeAction == false)
                            {
                                SAPbouiCOM.DataTable oDataTable = null;
                                oDataTable = oCFLEvento.SelectedObjects;
                                string val = null;
                                if (oDataTable != null)
                                {
                                    val = System.Convert.ToString(oDataTable.GetValue(0, 0));

                                }
                            }
                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED:
                        {
                            frmPayrolProcess.Freeze(true);
                            if (pVal.ItemUID == "mtNotProc" && pVal.Row > 0 && pVal.ColUID == colEmpCode.UniqueID && pVal.BeforeAction == false)
                            {
                                this.strEmpCode = this.dtNotProc.GetValue("EmpCode", pVal.Row - 1);
                                SAPbobsCOM.Recordset rsetEmp = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                string strQuery = @"SELECT ""empID"" FROM OHEM WHERE ""Code"" = '" + strEmpCode + "'";
                                rsetEmp.DoQuery(strQuery);
                                if (rsetEmp.RecordCount > 0)
                                {
                                    this.strEmpId = Convert.ToString(rsetEmp.Fields.Item("empID").Value);
                                    EventHandler.oApplication.OpenForm(SAPbouiCOM.BoFormObjectEnum.fo_Employee, "", strEmpId.ToString());

                                }

                            }

                            else if (pVal.ItemUID == "mtProc" && pVal.Row > 0 && pVal.ColUID == colPEmpCode.UniqueID && pVal.BeforeAction == false)
                            {
                                this.strEmpCode = this.dtProc.GetValue("EmpCode", pVal.Row - 1);
                                SAPbobsCOM.Recordset rsetEmp = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                string strQuery = @"SELECT ""empID"" FROM OHEM WHERE ""Code"" = '" + strEmpCode + "'";
                                rsetEmp.DoQuery(strQuery);
                                if (rsetEmp.RecordCount > 0)
                                {
                                    this.strEmpId = Convert.ToString(rsetEmp.Fields.Item("empID").Value);
                                    EventHandler.oApplication.OpenForm(SAPbouiCOM.BoFormObjectEnum.fo_Employee, "", strEmpId.ToString());
                                }

                            }

                            frmPayrolProcess.Freeze(false);
                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_DOUBLE_CLICK:
                        {
                            SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                            if ((pVal.ItemUID == "mtNotProc" )  && pVal.Row > 0 && pVal.ColUID == colEmpCode.UniqueID)
                            {
                                System.Data.DataRow dr;
                                GlobalVariables.oSalaryBR.sEmpCode = Convert.ToString((mtNotProc.Columns.Item(colEmpCode.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                GlobalVariables.oSalaryBR.sEmpName = Convert.ToString((mtNotProc.Columns.Item(colEmpName.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                GlobalVariables.oSalaryBR.payrolldata = aList.Where(a => a.empCode == GlobalVariables.oSalaryBR.sEmpCode).FirstOrDefault();


                                if (GlobalVariables.oGFun.FormExist(GlobalVariables.salarybrID))
                                {
                                    EventHandler.oApplication.Forms.Item(GlobalVariables.salarybrID).Visible = true;
                                    EventHandler.oApplication.Forms.Item(GlobalVariables.salarybrID).Select();
                                }
                                else
                                {
                                    GlobalVariables.oSalaryBR.LoadSalaryBR();
                                }
                            }
                            if ( pVal.ItemUID == "mtProc" && pVal.Row > 0 && pVal.ColUID == colPEmpCode.UniqueID)
                            {
                                System.Data.DataRow dr;
                                GlobalVariables.oSalaryBR.sEmpCode = Convert.ToString((mtProc.Columns.Item(colPEmpCode.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                GlobalVariables.oSalaryBR.sEmpName = Convert.ToString((mtProc.Columns.Item(colPEmpName.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                GlobalVariables.oSalaryBR.payrolldata = aList.Where(a => a.empCode == GlobalVariables.oSalaryBR.sEmpCode).FirstOrDefault();


                                if (GlobalVariables.oGFun.FormExist(GlobalVariables.salarybrID))
                                {
                                    EventHandler.oApplication.Forms.Item(GlobalVariables.salarybrID).Visible = true;
                                    EventHandler.oApplication.Forms.Item(GlobalVariables.salarybrID).Select();
                                }
                                else
                                {
                                    GlobalVariables.oSalaryBR.LoadSalaryBR();
                                }
                            }

                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_CLICK:
                        {

                            if (pVal.ItemUID == "1")
                            {
                                if (frmPayrolProcess.Mode == BoFormMode.fm_ADD_MODE && pVal.BeforeAction == true)
                                {
                                    if (EventHandler.oApplication.MessageBox("Are you sure you want to add salary data? Continue?\n\n" +"If you have made changes in the portals, you must sync employee data before processing.\n\n",1,"Ok", "Cancel") == 1)
                                    {
                                        if (ValidateAll() == true)
                                        {
                                            try
                                            {
                                                string empName = "";
                                                this.dtProEmp.Rows.Clear();
                                                for (int i = 1; i <= mtNotProc.RowCount; i++)
                                                {
                                                    if ((mtNotProc.Columns.Item(colSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox).Checked && Convert.ToDecimal((mtNotProc.Columns.Item(colNetPay.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) > 0)
                                                                                                 
                                                    {
                                                        System.Data.DataRow dr = this.dtProEmp.NewRow();
                                                        string empcode = Convert.ToString((mtNotProc.Columns.Item(colEmpCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                        empName = Convert.ToString((mtNotProc.Columns.Item(colEmpName.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                        dr["EmpCode"] = empcode;
                                                        this.dtProEmp.Rows.Add(dr);
                                                    }
                                                }

                                                SAPbobsCOM.GeneralService oGeneralService = null;
                                                SAPbobsCOM.GeneralData oGeneralData = null;
                                                SAPbobsCOM.GeneralDataCollection oSons = null;
                                                SAPbobsCOM.GeneralData oSon = null;
                                                SAPbobsCOM.CompanyService sCmp = null;
                                                GlobalVariables.oCompany.StartTransaction();
                                                sCmp = GlobalVariables.oCompany.GetCompanyService();
                                                oGeneralService = sCmp.GetGeneralService("PPRO");
                                                oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                                string a = this.cmbPayrollId.Value;

                                                oGeneralData.SetProperty("U_PayrolID", this.cmbPayrollId.Value);
                                                oGeneralData.SetProperty("U_Year", this.cmbYear.Value);
                                                oGeneralData.SetProperty("U_Month", this.cmbMonth.Value);
                                                //oGeneralData.SetProperty("U_Dept", this.cmbDepartment.Value);
                                                //oGeneralData.SetProperty("U_Curr", this.cmbCurrId.Value);
                                                oGeneralData.SetProperty("Remark", this.txtRemark.Value);
                                                oSons = oGeneralData.Child("PPRO1");
                                                foreach (System.Data.DataRow dro in this.dtProEmp.Rows)
                                                {
                                                    string empcode = Convert.ToString(dro["EmpCode"]);

                                                    var data = aList.Where(p => p.empCode == empcode).ToList();

                                                    oSon = oSons.Add();
                                                    oSon.SetProperty("U_EmpCode", empcode);
                                                    oSon.SetProperty("U_Category", "Salary");
                                                    oSon.SetProperty("U_ElGroup", "S");
                                                    oSon.SetProperty("U_Amount", data.FirstOrDefault().basicSalary);



                                                        if (data != null && data.Count() > 0)
                                                        {
                                                            foreach (var items in data.FirstOrDefault().Details)
                                                            {
                                                                oSon = oSons.Add();
                                                                oSon.SetProperty("U_EmpCode", empcode);
                                                                oSon.SetProperty("U_Category", items.elementCode);

                                                            switch (items.transaction_type)
                                                            {                           

                                                                case "company_contributions":
                                                                    oSon.SetProperty("U_ElGroup", "S");
                                                                    break;
                                                                case "Tax":
                                                                case "deductions":
                                                                    oSon.SetProperty("U_ElGroup", "D");
                                                                    break;
                                                                default:
                                                                    oSon.SetProperty("U_ElGroup", "A");
                                                                    break;

                                                                }


                                                            oSon.SetProperty("U_Amount", items.amount);
                                                            }
                                                    }
                                                }


                                                oGeneralService.Add(oGeneralData);

                                                GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);

                                                System.Media.SystemSounds.Asterisk.Play();
                                                BubbleEvent = false;
                                                frmPayrolProcess.Mode = BoFormMode.fm_ADD_MODE;
                                                GetSalaryDataAsync();
                                            }
                                            catch (Exception ex)
                                            {
                                                GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                                                throw ex;
                                            }
                                            return;
                                        } 
                                        else
                                        {
                                            System.Media.SystemSounds.Asterisk.Play();
                                            BubbleEvent = false;
                                            return;
                                        }
                                    }
                                       
                                }
                            }
                            else if (pVal.ItemUID == "btnPost" && pVal.BeforeAction == true)
                            {
                                if (frmPayrolProcess.Mode == BoFormMode.fm_ADD_MODE)
                                {
                                    if (ValidateAllProcessed() == true)
                                    {
                                        EmpCodes = "";
                                        this.dtDistributionProcess.Rows.Clear();
                                        this.dtBranches.Rows.Clear();
                                        this.dtJournalEntry.Rows.Clear();
                                        //for (int i = 1; i <= this.mtProc.RowCount; i++)
                                        //{
                                        //    if (Convert.ToBoolean((mtProc.Columns.Item(colSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox).Checked) == true &&
                                        //        (Convert.ToString((mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == "0" ||
                                        //        Convert.ToString((mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == ""))
                                        //    {
                                        //        EmpCodes += "'" + Convert.ToString((mtProc.Columns.Item(colEmpCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) + "',";
                                        //    }
                                        //}
                                        for (int i = 0; i < this.dtProc.Rows.Count; i++)
                                        {
                                            if (Convert.ToString(this.dtProc.GetValue("CSelect", i)) == "Y" &&
                                                (Convert.ToString(this.dtProc.GetValue("JENo", i)) == "0" ||
                                                Convert.ToString(this.dtProc.GetValue("JENo", i)) == ""))
                                            {
                                                EmpCodes += "'" + Convert.ToString(this.dtProc.GetValue("EmpCode", i)) + "',";
                                            }
                                        }
                                        EmpCodes += "'0'";
                                        if (EmpCodes.Length > 3)
                                        {
                                            dtBranches.Rows.Clear();
                                            string LocalCurr = "";
                                            DateTime docDate = DateTime.MinValue;
                                            DateTime.TryParseExact(this.txtPDate.Value, "yyyyMMdd", null, System.Globalization.DateTimeStyles.None, out docDate);
                                            SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                            string strQuery = @"SELECT ""MainCurncy"" FROM OADM";
                                            rset.DoQuery(strQuery);
                                            if (rset.RecordCount > 0)
                                            {
                                                LocalCurr = Convert.ToString(rset.Fields.Item("MainCurncy").Value);
                                            }

                                            strQuery = @"SELECT DISTINCT IFNULL(TO_VARCHAR(m.""BPLId""),'') AS BPLId FROM OHEM m 
                                                                WHERE ""Code"" IN(" + EmpCodes + @") ORDER BY BPLId";
                                            rset.DoQuery(strQuery);
                                            if (rset.RecordCount > 0)
                                            {
                                                for (int i = 0; i < rset.RecordCount; i++)
                                                {
                                                    System.Data.DataRow dr = this.dtBranches.NewRow();
                                                    dr["BPLId"] = Convert.ToString(rset.Fields.Item("BPLId").Value);
                                                    this.dtBranches.Rows.Add(dr);
                                                    rset.MoveNext();
                                                }
                                            }

                                            strQuery = @"SELECT x.""DocEntry"",x.ROW_NUM AS ""LineId"",BPLID FROM (
                                                         SELECT m.""DocEntry"",d.""U_EmpCode"",d.""LineId"",IFNULL(TO_VARCHAR(o.""BPLId""),'') BPLID,
                                                         ROW_NUMBER() OVER(PARTITION BY m.""DocEntry"" ORDER BY m.""DocEntry"", ""LineId"") AS ROW_NUM
                                                         FROM ""@PPRO"" m INNER JOIN ""@PPRO1"" d ON m.""DocEntry"" = d.""DocEntry""
                                                         INNER JOIN OHEM o ON o.""Code"" = d.""U_EmpCode""
                                                         WHERE m.""U_PayrolID"" = '" + this.cmbPayrollId.Value + @"' AND m.""U_Year"" = '" + this.cmbYear.Value + @"' and  m.""U_Month"" = '" + this.cmbMonth.Value + @"') x
                                                         WHERE ""U_EmpCode"" IN(" + EmpCodes + @") ORDER BY x.""DocEntry"",x.ROW_NUM";
                                            rset.DoQuery(strQuery);
                                            if (rset.RecordCount > 0)
                                            {
                                                for (int i = 0; i < rset.RecordCount; i++)
                                                {
                                                    System.Data.DataRow dr = this.dtDistributionProcess.NewRow();
                                                    dr["DocEntry"] = Convert.ToString(rset.Fields.Item("DocEntry").Value);
                                                    dr["LineId"] = Convert.ToString(rset.Fields.Item("LineId").Value);
                                                    dr["BPLID"] = Convert.ToString(rset.Fields.Item("BPLID").Value);
                                                    this.dtDistributionProcess.Rows.Add(dr);
                                                    rset.MoveNext();
                                                }
                                            }

                                            strQuery = @"SELECT MAX(y.""Remark"") ""Remark"",ACCTCODE,IFNULL((SELECT yy.""AcctName"" FROM OACT yy WHERE yy.""AcctCode"" = y.ACCTCODE),'') DRDesc,
                                                           ""CostCenter"",""U_Project"",IFNULL(TO_VARCHAR(""BPLId""),'') ""BPLId"",""U_OcrCode2"",""U_OcrCode3"",""U_OcrCode4"",""U_OcrCode5"",SUM(DRAmount) DRAmount,SUM(CRAmount) CRAmount FROM 
                                                           (SELECT ACCTCODE,
                                                           ""CostCenter"",""U_Project"",""BPLId"",""U_OcrCode2"",""U_OcrCode3"",""U_OcrCode4"",""U_OcrCode5"",""Remark"",DRAMT DRAmount,CRAMT CRAmount,CASE WHEN DRAMT > 0 THEN 'Debit' ELSE 'Credit' END  ""EntryType"" 
                                                           FROM (
                                                           SELECT MAX(TO_VARCHAR(mv.""Remark"")) ""Remark"",o.""CostCenter"", o.""U_Project"", o.""BPLId"",IFNULL(o.""U_OcrCode2"",'') ""U_OcrCode2"",IFNULL(o.""U_OcrCode3"",'') ""U_OcrCode3"",
                                                           IFNULL(o.""U_OcrCode4"",'') ""U_OcrCode4"",IFNULL(o.""U_OcrCode5"",'') ""U_OcrCode5"", mv.""U_Category"" AS ""Category"",
                                                           SUM(mv.""U_Amount"") DRAMT, 0 AS CRAMT,
                                                           IFNULL((SELECT v.DRAC FROM VW_PAYROLLGLDET v WHERE v.PMCODE = mv.""U_PayrolID"" AND v.PECODE = mv.""U_Category""), '') AS ACCTCODE 
                                                           FROM VW_PAYROLLPROCESS mv
                                                           INNER JOIN OHEM o ON o.""Code"" = mv.""U_EmpCode"" WHERE mv.""U_PayrolID"" = '" + this.cmbPayrollId.Value + @"' AND mv.""U_Year"" = '" + this.cmbYear.Value + @"' and  mv.""U_Month"" = '" + this.cmbMonth.Value + @"'
                                                           AND ""U_EmpCode"" IN (" + EmpCodes + @") 
                                                           GROUP BY o.""CostCenter"",o.""U_Project"",o.""BPLId"",IFNULL(o.""U_OcrCode2"",''),IFNULL(o.""U_OcrCode3"",''),
                                                           IFNULL(o.""U_OcrCode4"",''),IFNULL(o.""U_OcrCode5"",'')
                                                           ,mv.""U_PayrolID"",""U_Category"",mv.""U_ElGroup""
                                                           UNION ALL
                                                           SELECT MAX(TO_VARCHAR(mv.""Remark"")) ""Remark"",o.""CostCenter"",o.""U_Project"",o.""BPLId"",IFNULL(o.""U_OcrCode2"",'') ""U_OcrCode2"",IFNULL(o.""U_OcrCode3"",'') ""U_OcrCode3"",
                                                           IFNULL(o.""U_OcrCode4"",'') ""U_OcrCode4"",IFNULL(o.""U_OcrCode5"",'') ""U_OcrCode5""
                                                           ,mv.""U_Category"" AS ""Category"", 
                                                           0 DRAMT,SUM(mv.""U_Amount"") AS CRAMT,
                                                           IFNULL((SELECT v.CRAC FROM VW_PAYROLLGLDET v WHERE v.PMCODE = mv.""U_PayrolID"" AND v.PECODE = mv.""U_Category""),'') AS ACCTCODE
                                                           FROM VW_PAYROLLPROCESS mv
                                                           INNER JOIN OHEM o ON o.""Code"" = mv.""U_EmpCode"" WHERE mv.""U_PayrolID"" = '" + this.cmbPayrollId.Value + @"'AND mv.""U_Year"" = '" + this.cmbYear.Value + @"' and  mv.""U_Month"" = '" + this.cmbMonth.Value + @"'
                                                           AND ""U_EmpCode"" IN (" + EmpCodes + @") 
                                                           GROUP BY o.""CostCenter"",o.""U_Project"",o.""BPLId"",IFNULL(o.""U_OcrCode2"",''),IFNULL(o.""U_OcrCode3"",''),
                                                           IFNULL(o.""U_OcrCode4"",''),IFNULL(o.""U_OcrCode5"",''),
                                                            mv.""U_PayrolID"",""U_Category"",mv.""U_ElGroup""
                                                           ) x ) y GROUP BY ACCTCODE,""CostCenter"",""U_Project"",IFNULL(TO_VARCHAR(""BPLId""),''),""U_OcrCode2"",""U_OcrCode3"",""U_OcrCode4"",""U_OcrCode5"",""EntryType"" HAVING SUM(DRAmount) <> 0 OR SUM(CRAmount) <> 0";
                                            rset.DoQuery(strQuery);
                                            for (int i = 0; i < rset.RecordCount; i++)
                                            {
                                                System.Data.DataRow dr = this.dtJournalEntry.NewRow();
                                                dr["BPLId"] = Convert.ToString(rset.Fields.Item("BPLId").Value);
                                                dr["Remark"] = Convert.ToString(rset.Fields.Item("Remark").Value);
                                                dr["ACCTCODE"] = Convert.ToString(rset.Fields.Item("ACCTCODE").Value);
                                                dr["ACCTDESC"] = Convert.ToString(rset.Fields.Item("DRDESC").Value);
                                                dr["CostCenter"] = Convert.ToString(rset.Fields.Item("CostCenter").Value);
                                                dr["Project"] = Convert.ToString(rset.Fields.Item("U_Project").Value);
                                                dr["OcrCode2"] = Convert.ToString(rset.Fields.Item("U_OcrCode2").Value);
                                                dr["OcrCode3"] = Convert.ToString(rset.Fields.Item("U_OcrCode3").Value);
                                                dr["OcrCode4"] = Convert.ToString(rset.Fields.Item("U_OcrCode4").Value);
                                                dr["OcrCode5"] = Convert.ToString(rset.Fields.Item("U_OcrCode5").Value);
                                                dr["DRAmount"] = Convert.ToString(rset.Fields.Item("DRAmount").Value);
                                                dr["CRAmount"] = Convert.ToString(rset.Fields.Item("CRAmount").Value);
                                                this.dtJournalEntry.Rows.Add(dr);
                                                rset.MoveNext();
                                            }

                                            if (dtBranches != null && dtBranches.Rows.Count > 0)
                                            {
                                                try
                                                {
                                                    GlobalVariables.oCompany.StartTransaction();
                                                    foreach (System.Data.DataRow drb in dtBranches.Rows)
                                                    {
                                                        JournalEntries entry = GlobalVariables.oCompany.GetBusinessObject(BoObjectTypes.oJournalEntries);
                                                        entry.DueDate = docDate;
                                                        entry.ReferenceDate = docDate;
                                                        entry.TaxDate = docDate;
                                                        entry.Reference = "Payrol = " + this.cmbPayrollId.Value + " & Year = " + this.cmbYear.Value;
                                                        entry.Memo = "Payrol = " + this.cmbPayrollId.Value + " & Year = " + this.cmbYear.Value;
                                                        System.Data.DataRow[] dra = this.dtJournalEntry.Select("BPLId = '" + drb["BPLId"] + "'");

                                                        foreach (System.Data.DataRow dr in dra)
                                                        {
                                                            if (this.cmbCurrId.Value != LocalCurr)
                                                            {
                                                                entry.Lines.FCCurrency = this.cmbCurrId.Value;
                                                                entry.Lines.FCDebit = Convert.ToDouble(dr["DRAmount"]);
                                                                entry.Lines.FCCredit = Convert.ToDouble(dr["CRAmount"]);
                                                            }
                                                            else
                                                            {
                                                                entry.Lines.Debit = Convert.ToDouble(dr["DRAmount"]);
                                                                entry.Lines.Credit = Convert.ToDouble(dr["CRAmount"]);
                                                            }

                                                            entry.Lines.DueDate = docDate;
                                                            if (!string.IsNullOrEmpty(Convert.ToString(dr["BPLId"])))
                                                                entry.Lines.BPLID = Convert.ToInt32(dr["BPLId"]);
                                                            entry.Lines.ShortName = Convert.ToString(dr["ACCTCODE"]);
                                                            entry.Lines.CostingCode = Convert.ToString(dr["CostCenter"]);
                                                            entry.Lines.CostingCode2 = Convert.ToString(dr["OcrCode2"]);
                                                            entry.Lines.CostingCode3 = Convert.ToString(dr["OcrCode3"]);
                                                            entry.Lines.CostingCode4 = Convert.ToString(dr["OcrCode4"]);
                                                            entry.Lines.CostingCode5 = Convert.ToString(dr["OcrCode5"]);
                                                            entry.Lines.ProjectCode = Convert.ToString(dr["Project"]);
                                                            entry.Lines.UserFields.Fields.Item("U_Branch").Value = Convert.ToString(dr["BPLId"]);
                                                            entry.Memo = Convert.ToString(dr["Remark"]);
                                                            entry.Lines.LineMemo = Convert.ToString(dr["Remark"]);

                                                            entry.Lines.ReferenceDate1 = docDate;
                                                            entry.TaxDate = docDate;
                                                            entry.Lines.Add();
                                                        }
                                                        int ErrorCode = entry.Add();
                                                        if (ErrorCode != 0)
                                                        {
                                                            string Errormsg = GlobalVariables.oCompany.GetLastErrorDescription();
                                                            EventHandler.oApplication.StatusBar.SetText(Errormsg, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                                            if (GlobalVariables.oCompany.InTransaction == true)
                                                            {
                                                                GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                                                            }
                                                            return;
                                                        }
                                                        else
                                                        {
                                                            int lineid = 0;
                                                            string DocEntry = GlobalVariables.oCompany.GetNewObjectKey();
                                                            SAPbobsCOM.GeneralService oGeneralService = null;
                                                            SAPbobsCOM.GeneralData oGeneralData = null;
                                                            SAPbobsCOM.GeneralDataCollection oSons = null;
                                                            SAPbobsCOM.CompanyService sCmp = null;
                                                            SAPbobsCOM.GeneralDataParams oGeneralParams;
                                                            sCmp = GlobalVariables.oCompany.GetCompanyService();
                                                            oGeneralService = sCmp.GetGeneralService("PPRO");
                                                            oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                                            oGeneralParams = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);

                                                            System.Data.DataTable dt = dtDistributionProcess.DefaultView.ToTable(true, "DocEntry");
                                                            foreach (System.Data.DataRow d in dt.Rows)
                                                            {
                                                                System.Data.DataRow[] dr = dtDistributionProcess.Select("DocEntry=" + d["DocEntry"] + "AND BPLID = '" + drb["BPLID"] + "'");
                                                                oGeneralParams.SetProperty("DocEntry", Convert.ToInt32(d["DocEntry"]));
                                                                oGeneralData = oGeneralService.GetByParams(oGeneralParams);
                                                                for (int a = 0; a < dr.Length; a++)
                                                                {
                                                                    lineid = Convert.ToInt16(dr[a]["LineId"]) - 1;
                                                                    oSons = oGeneralData.Child("PPRO1");
                                                                    oSons.Item(lineid).SetProperty("U_JENO", DocEntry);
                                                                    oSons.Item(lineid).SetProperty("U_BPLId", Convert.ToString(drb["BPLID"]));
                                                                }
                                                                oGeneralService.Update(oGeneralData);
                                                            }
                                                        }
                                                    }
                                                    if (GlobalVariables.oCompany.InTransaction == true)
                                                        GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                                                    GetSalaryDataAsync();
                                                }
                                                catch (Exception ex)
                                                {
                                                    if (GlobalVariables.oCompany.InTransaction == true)
                                                    {
                                                        GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                                                    }
                                                    EventHandler.oApplication.StatusBar.SetText(ex.Message.ToString(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                                    throw ex;
                                                }
                                            } // if (dtBranches != null && dtBranches.Rows.Count > 0)
                                        }  // if (EmpCodes.Length > 3)
                                        else
                                        {
                                            EventHandler.oApplication.StatusBar.SetText("No data found to post", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                        }
                                        return;
                                        Environment.Exit(0);
                                    }
                                    else
                                    {
                                        System.Media.SystemSounds.Asterisk.Play();
                                        BubbleEvent = false;
                                        return;
                                        Environment.Exit(0);
                                    }
                                }
                            }

                            else if (pVal.ItemUID == "fldProc" && cmbYear != null && cmbYear.Value != "")
                            {
                                string[] adate = this.cmbYear.Value.Split('-');
                                int lastDayOfMonth = DateTime.DaysInMonth(Convert.ToInt32(adate[1]), Convert.ToInt32(adate[0]));
                                DateTime doceDate = Convert.ToDateTime(Convert.ToInt32(adate[1]) + "-" + Convert.ToInt32(adate[0]) + "-" + lastDayOfMonth);
                                this.txtPDate.Value = doceDate.Year.ToString() + doceDate.Month.ToString().PadLeft(2, '0') + doceDate.Day.ToString().PadLeft(2, '0');
                            }
                            else if (pVal.ItemUID == "btnViewJE")
                            {
                                if (this.btnViewJE != null && this.btnViewJE.Enabled == true)
                                {
                                    EmpCodes = "";
                                    for (int i = 1; i <= this.mtProc.RowCount; i++)
                                    {
                                        if (Convert.ToBoolean((mtProc.Columns.Item(colSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox).Checked) == true &&
                                            (Convert.ToString((mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == "0" ||
                                            Convert.ToString((mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == ""))
                                        {
                                            EmpCodes += "'" + Convert.ToString((mtProc.Columns.Item(colEmpCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) + "',";
                                        }
                                    }
                                    EmpCodes += "'0'";
                                    if (EmpCodes.Length > 3)
                                    {
                                        SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                        /*
                                        string strQuery = @"SELECT ACCTCODE,IFNULL((SELECT y.""AcctName"" FROM OACT y WHERE y.""AcctCode"" = x.ACCTCODE),'') DRDesc,
                                                           ""CostCenter"",""U_Project"",""bankBranch"",DRAMT DRAmount,CRAMT CRAmount FROM(
                                                           SELECT o.""CostCenter"", o.""U_Project"", o.""bankBranch"", d.""U_Category"" AS ""Category"",
                                                           SUM(d.""U_Amount"") DRAMT, 0 AS CRAMT,CASE WHEN d.""U_ElGroup"" IN('S') THEN
                                                           IFNULL((SELECT v.DRAC FROM VW_PAYROLLGLDET v WHERE v.PMCODE = m.""U_PayrolID"" AND v.PECODE = d.""U_Category""), '')
                                                           WHEN d.""U_ElGroup"" IN('D')  THEN
                                                           IFNULL((SELECT v.CRAC FROM VW_PAYROLLGLDET v WHERE v.PMCODE = m.""U_PayrolID"" AND v.PECODE = d.""U_Category""),'')
                                                           ELSE IFNULL((SELECT v.DRAC FROM VW_PAYROLLGLDET v WHERE v.PMCODE = m.""U_PayrolID"" AND v.PECODE = d.""U_Category""),'') END
                                                           AS ACCTCODE FROM ""@PPRO"" m INNER JOIN ""@PPRO1"" d ON m.""DocEntry"" = d.""DocEntry""
                                                           INNER JOIN OHEM o ON o.""empID"" = d.""U_EmpCode"" WHERE m.""U_PayrolID"" = '" + this.cmbPayrollId.Value+@"' AND m.""U_Period"" = '"+this.cmbPeriod.Value+@"'
                                                           AND ""U_EmpCode"" IN ("+EmpCodes+ @") GROUP BY o.""CostCenter"",o.""U_Project"",o.""bankBranch"",m.""U_PayrolID"",""U_Category"",d.""U_ElGroup""
                                                           UNION ALL
                                                           SELECT o.""CostCenter"",o.""U_Project"",o.""bankBranch"",d.""U_Category"" AS ""Category"", 
                                                           0 DRAMT,SUM(d.""U_Amount"") AS CRAMT,
                                                           CASE WHEN d.""U_ElGroup"" IN('S') THEN
                                                           IFNULL((SELECT v.CRAC FROM VW_PAYROLLGLDET v WHERE v.PMCODE = m.""U_PayrolID"" AND v.PECODE = d.""U_Category""),'')
                                                           WHEN d.""U_ElGroup"" IN('D')  THEN
                                                           IFNULL((SELECT v.DRAC FROM VW_PAYROLLGLDET v WHERE v.PMCODE = m.""U_PayrolID"" AND v.PECODE = d.""U_Category""),'')
                                                           ELSE
                                                           IFNULL((SELECT v.CRAC FROM VW_PAYROLLGLDET v WHERE v.PMCODE = m.""U_PayrolID"" AND v.PECODE = d.""U_Category""),'') END
                                                           AS ACCTCODE
                                                           FROM ""@PPRO"" m
                                                           INNER JOIN ""@PPRO1"" d ON m.""DocEntry"" = d.""DocEntry""
                                                           INNER JOIN OHEM o ON o.""empID"" = d.""U_EmpCode"" WHERE m.""U_PayrolID"" = '" + this.cmbPayrollId.Value + @"' AND m.""U_Period"" = '" + this.cmbPeriod.Value + @"'
                                                           AND ""U_EmpCode"" IN (" + EmpCodes + @") GROUP BY o.""CostCenter"",o.""U_Project"",o.""bankBranch"",m.""U_PayrolID"",""U_Category"",d.""U_ElGroup""
                                                           ) x ";
                                                           */
                                        string strQuery = @"SELECT ACCTCODE,IFNULL((SELECT yy.""AcctName"" FROM OACT yy WHERE yy.""AcctCode"" = y.ACCTCODE),'') DRDesc,
                                                           ""CostCenter"",""U_Project"",""BPLId"",SUM(DRAmount) DRAmount,SUM(CRAmount) CRAmount FROM 
                                                           (SELECT ACCTCODE,""CostCenter"",""U_Project"",""BPLId"",DRAMT DRAmount,CRAMT CRAmount,CASE WHEN DRAMT > 0 THEN 'Debit' ELSE 'Credit' END  ""EntryType"" 
                                                           FROM (
                                                           SELECT o.""CostCenter"", o.""U_Project"", o.""BPLId"", mv.""U_Category"" AS ""Category"",
                                                           SUM(mv.""U_Amount"") DRAMT, 0 AS CRAMT,
                                                           IFNULL((SELECT MAX(v.DRAC) FROM VW_PAYROLLGLDET v WHERE v.PMCODE = mv.""U_PayrolID"" AND v.PECODE = mv.""U_Category""), '') AS ACCTCODE 
                                                           FROM VW_PAYROLLPROCESS mv
                                                           INNER JOIN OHEM o ON o.""Code"" = mv.""U_EmpCode"" WHERE mv.""U_PayrolID"" = '" + this.cmbPayrollId.Value + @"' AND mv.""U_Year"" = '" + this.cmbYear.Value + @"'  AND mv.""U_Month"" = '" + this.cmbMonth.Value + @"'
                                                           AND ""U_EmpCode"" IN (" + EmpCodes + @") GROUP BY o.""CostCenter"",o.""U_Project"",o.""BPLId"",mv.""U_PayrolID"",""U_Category"",mv.""U_ElGroup""
                                                           UNION ALL
                                                           SELECT o.""CostCenter"",o.""U_Project"",o.""BPLId"",mv.""U_Category"" AS ""Category"", 
                                                           0 DRAMT,SUM(mv.""U_Amount"") AS CRAMT,
                                                           IFNULL((SELECT MAX(v.CRAC) FROM VW_PAYROLLGLDET v WHERE v.PMCODE = mv.""U_PayrolID"" AND v.PECODE = mv.""U_Category""),'') AS ACCTCODE
                                                           FROM VW_PAYROLLPROCESS mv
                                                           INNER JOIN OHEM o ON o.""Code"" = mv.""U_EmpCode"" WHERE mv.""U_PayrolID"" = '" + this.cmbPayrollId.Value + @"'  AND mv.""U_Year"" = '" + this.cmbYear.Value + @"'  AND mv.""U_Month"" = '" + this.cmbMonth.Value + @"'
                                                           AND ""U_EmpCode"" IN (" + EmpCodes + @") GROUP BY o.""CostCenter"",o.""U_Project"",o.""BPLId"",mv.""U_PayrolID"",""U_Category"",mv.""U_ElGroup""
                                                           ) x ) y GROUP BY ACCTCODE,""CostCenter"",""U_Project"",""BPLId"",""EntryType"" HAVING SUM(DRAmount) <> 0 OR SUM(CRAmount) <> 0";
                                        rset.DoQuery(strQuery);
                                        this.dtVJE.Rows.Clear();
                                        if (rset.RecordCount > 0)
                                        {
                                            System.Data.DataRow dr;
                                            for (int i = 0; i < rset.RecordCount; i++)
                                            {
                                                dr = this.dtVJE.NewRow();
                                                dr["AcctCode"] = Convert.ToString(rset.Fields.Item("ACCTCODE").Value);
                                                dr["AcctName"] = Convert.ToString(rset.Fields.Item("DRDESC").Value);
                                                dr["CostCenter"] = Convert.ToString(rset.Fields.Item("CostCenter").Value);
                                                dr["Project"] = Convert.ToString(rset.Fields.Item("U_Project").Value);
                                                dr["Branch"] = Convert.ToString(rset.Fields.Item("BPLId").Value);
                                                dr["DRAmt"] = Convert.ToString(rset.Fields.Item("DRAMOUNT").Value);
                                                dr["CRAmt"] = Convert.ToString(rset.Fields.Item("CRAMOUNT").Value);
                                                this.dtVJE.Rows.Add(dr);
                                                rset.MoveNext();
                                            }
                                        }
                                    }
                                    if (GlobalVariables.oGFun.FormExist(GlobalVariables.viewjeID))
                                    {
                                        GlobalVariables.oViewJE.dtJE = this.dtVJE;
                                        EventHandler.oApplication.Forms.Item(GlobalVariables.viewjeID).Visible = true;
                                        EventHandler.oApplication.Forms.Item(GlobalVariables.viewjeID).Select();
                                    }
                                    else
                                    {
                                        GlobalVariables.oViewJE.dtJE = this.dtVJE;
                                        GlobalVariables.oViewJE.LoadViewJE();
                                    }
                                }
                            }
                            else if (pVal.ItemUID == "btnMove" && pVal.BeforeAction == true)
                            {
                                if (ValidateDataToBeUnpost() == true)
                                {
                    
                                    int rec = this.mtProc.RowCount;
                                    SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                    for (int i = 1; i <= rec; i++)
                                    {
                                        string d = Convert.ToString((mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                        if (string.IsNullOrEmpty(d) && Convert.ToBoolean((mtProc.Columns.Item(colSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox).Checked) == true)
                                        {
                                            string empc = Convert.ToString((mtProc.Columns.Item(colPEmpCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);

                                            string strQuery = $@"DELETE FROM ""@PPRO1"" WHERE ""U_JENO"" IS NULL AND ""DocEntry"" IN ( SELECT m.""DocEntry"" FROM ""@PPRO"" m
                                                               WHERE m.""U_Year"" = '{this.cmbYear.Value}'  AND m.""U_Month"" = '{this.cmbMonth.Value}') AND ""U_EmpCode"" = '{empc}'";
                                            rset.DoQuery(strQuery);

                                            strQuery = @"DELETE FROM ""@PPRO"" WHERE ""DocEntry"" NOT IN (SELECT d.""DocEntry"" FROM ""@PPRO1"" d)";
                                            rset.DoQuery(strQuery);
                                            EventHandler.oApplication.StatusBar.SetText("Employee No : " + empc + " move to Not Processed Tab.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                                        }
                                        

                                    }
                                    GetProcessedData();
                                    //ProcessEmployeeData(cachedProfessionalData, cachedSalaryData, this.cmbDepartment.Value, this.cmdPosition.Value, this.txtCostCenter.Value, this.cmdYear.Value, this.cmdMonth.Value);

                                }
                            }
                            else if (pVal.ItemUID == "btnSearch" && pVal.BeforeAction == false)
                            {
                                //if (ValidateSearch() == true)
                                //{

                                 
                                    GetSalaryDataAsync();
                                //}
                            }
                         
                          
                            else if (pVal.ItemUID == "btnSelect")
                            {
                                if (this.dtNotProc.Rows.Count > 0)
                                {
                                    frmPayrolProcess.Freeze(true);
                                    for (int index = 0; index < this.dtNotProc.Rows.Count; index++)
                                    {
                                        this.dtNotProc.SetValue("CSelect", index, "Y");
                                    }
                                    this.mtNotProc.LoadFromDataSource();
                                    frmPayrolProcess.Freeze(false);
                                }
                                else
                                    EventHandler.oApplication.StatusBar.SetText("There is no record to Select", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            }
                            else if (pVal.ItemUID == "btnClear")
                            {
                                if (this.dtNotProc.Rows.Count > 0)
                                {
                                    frmPayrolProcess.Freeze(true);
                                    for (int index = 0; index < this.dtNotProc.Rows.Count; index++)
                                    {
                                        this.dtNotProc.SetValue("CSelect", index, "N");
                                    }
                                    this.mtNotProc.LoadFromDataSource();
                                    frmPayrolProcess.Freeze(false);
                                }
                                else
                                    EventHandler.oApplication.StatusBar.SetText("There is no record to Clear", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            }
                            else if (pVal.ItemUID == "btnPSelect")
                            {
                                if (this.dtProc.Rows.Count > 0)
                                {
                                    frmPayrolProcess.Freeze(true);
                                    for (int index = 0; index < this.dtProc.Rows.Count; index++)
                                    {
                                        this.dtProc.SetValue("CSelect", index, "Y");
                                    }
                                    this.mtProc.LoadFromDataSource();
                                    frmPayrolProcess.Freeze(false);
                                }
                                else
                                    EventHandler.oApplication.StatusBar.SetText("There is no record to Select", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            }
                            else if (pVal.ItemUID == "btnPClear")
                            {
                                if (this.dtProc.Rows.Count > 0)
                                {
                                    frmPayrolProcess.Freeze(true);
                                    for (int index = 0; index < this.dtProc.Rows.Count; index++)
                                    {
                                        this.dtProc.SetValue("CSelect", index, "N");
                                    }
                                    this.mtProc.LoadFromDataSource();
                                    frmPayrolProcess.Freeze(false);
                                }
                                else
                                    EventHandler.oApplication.StatusBar.SetText("There is no record to Clear", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            }
                            else if (pVal.ItemUID == "mtNotProc" && pVal.Row > 0 && pVal.ColUID == "colSelect" && pVal.BeforeAction == false)
                            {
                                if (Convert.ToBoolean((mtNotProc.Columns.Item(colSelect.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.CheckBox).Checked) == true)
                                {
                                    this.dtNotProc.SetValue("CSelect", pVal.Row - 1, "Y");
                                }
                                else
                                {
                                    this.dtNotProc.SetValue("CSelect", pVal.Row - 1, "N");
                                }
                            }
                            else if (pVal.ItemUID == "mtProc" && pVal.Row > 0 && pVal.ColUID == colPSelect.UniqueID && pVal.BeforeAction == false)
                            {
                                if (Convert.ToBoolean((mtProc.Columns.Item(colPSelect.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.CheckBox).Checked) == true)
                                {
                                    this.dtProc.SetValue("CSelect", pVal.Row - 1, "Y");
                                }
                                else
                                {
                                    this.dtProc.SetValue("CSelect", pVal.Row - 1, "N");
                                }
                            }
                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_LOST_FOCUS:
                        switch (pVal.ItemUID)
                        {
                            case "txtPDate":
                                {
                                    if (!string.IsNullOrEmpty(this.txtPDate.Value))
                                    {
                                        DateTime paydate = DateTime.MinValue;
                                        DateTime.TryParseExact(this.txtPDate.Value, "yyyyMMdd", null, System.Globalization.DateTimeStyles.None, out paydate);
                                        SetExchangeRate(paydate);
                                    }
                                }
                                break;
                        }
                        break;
                    case SAPbouiCOM.BoEventTypes.et_COMBO_SELECT:
                        {
                            if (this.cmbPayrollId != null && this.cmbYear != null && this.cmbDepartment != null
                                && this.cmbMonth != null && this.cmbProject != null
                                && (pVal.ItemUID == this.cmbPayrollId.Item.UniqueID || pVal.ItemUID == this.cmbYear.Item.UniqueID || pVal.ItemUID == this.cmbCurrId.Item.UniqueID
                                || pVal.ItemUID == this.cmbDepartment.Item.UniqueID || pVal.ItemUID == this.cmbMonth.Item.UniqueID || pVal.ItemUID == this.cmbProject.Item.UniqueID)
                                && pVal.BeforeAction == false)
                            {
                                if (!string.IsNullOrEmpty(Convert.ToString(this.cmbYear.Value)))
                                {
                                    GetProcessedData();
                                    frmPayrolProcess.PaneLevel = 1;
                                    this.fldNotProc.Select();
                                }
                            }
                            else if (this.cmbPostToSBO != null && pVal.ItemUID == this.cmbPostToSBO.Item.UniqueID
                                && pVal.BeforeAction == false)
                            {
                            }
                            break;
                        }
                }
            }
            catch (Exception ex)
            {
                frmPayrolProcess.Freeze(false);
                EventHandler.oApplication.StatusBar.SetText("Item Event Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }



        private void SetExchangeRate(DateTime ProcDate)
        {
            try
            {
                string strQuery = "";
                SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                if (this.cmbCurrId.Value == "IQD")
                {
                    this.txtExchRate.Value = "1";
                }
                else
                {
                    strQuery = @"SELECT IFNULL(m.""U_PProcs"",'N') ""PProcs"",IFNULL(d.""U_Rate"",0) AS ""Rate"" FROM ""@PRTT"" m
                                 INNER JOIN ""@PRTT1"" d ON m.""DocEntry"" = d.""DocEntry""
                                 WHERE d.""U_RateDate"" = '" + ProcDate.ToString("yyyy-MM-dd") + @"' AND ""U_Currency"" = 'IQD'";
                    rset.DoQuery(strQuery);
                    if (rset.RecordCount > 0 && Convert.ToString(rset.Fields.Item("PProcs").Value) == "Y")
                    {
                        this.txtExchRate.Value = Convert.ToString(rset.Fields.Item("Rate").Value);
                    }
                    else
                    {
                        strQuery = @"SELECT ""Rate"" FROM ORTT m
                                 WHERE m.""RateDate"" = '" + ProcDate.ToString("yyyy-MM-dd") + @"' AND m.""Currency"" = 'IQD' ";
                        rset.DoQuery(strQuery);
                        if (rset.RecordCount > 0)
                        {
                            this.txtExchRate.Value = Convert.ToString(rset.Fields.Item("Rate").Value);
                        }
                        else
                        {
                            this.txtExchRate.Value = "0";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }


        public void GetSalaryDataAsync()
        {
            try
            {
                //oStatic.Caption = "Fetching Data";

                ProcessPayrollDataAsync();
            }
            catch (Exception ex)
            {
                ex.StackTrace.ToString();
                EventHandler.oApplication.StatusBar.SetText(ex.Message.ToString(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                //EventHandler.oApplication.StatusBar.SetText("Process completed successfully.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

            }
        }





        private List<ProcessedData> GetProcessedData()
        {
            try
            {
               List< ProcessedData> _processed = new List< ProcessedData>();


                SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strQuery = $@"select a.""DocNum"",a.""DocEntry"",b.""U_EmpCode"",b.""U_JENO"" from ""@PPRO"" a inner join ""@PPRO1"" b on b.""DocEntry""=a.""DocEntry"" where a.""U_Year""='{this.cmbYear.Value}' and a.""U_Month""='{this.cmbMonth.Value}'";

                rset.DoQuery(strQuery);
                if (rset.RecordCount > 0)
                {
                    System.Data.DataRow dr;
                    for (int i = 0; i < rset.RecordCount; i++)
                    {
                        ProcessedData _p = new ProcessedData();

                        _p.empCode = Convert.ToString(rset.Fields.Item("U_EmpCode").Value);
                        _p.DocNum = Convert.ToString(rset.Fields.Item("DocNum").Value);
                        _processed.Add(_p);
                          rset.MoveNext();
                    }
                    return _processed;
                }
                else
                {
                    return null;

                }
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        private void PopulateDataTableSalary(PayrollGroup item, List<ProcessedJEData> processedJEData)
        {
            try
            {
                //if (processedDatatable == null)
                //{
                //    // No processed datatable, so no rows matched
                //    AddToNotProcessed(item);
                //    return;
                //}

                //// Select rows with matching EmpCode
               bool filteredRows = processedJEData.Exists(a=>a.id==item.empCode);

                if (filteredRows == false)
                {
                    AddToNotProcessed(item);
                }
                else
                {
                    AddToProcessed(item, processedJEData);
                }
            }
            catch (Exception ex)
            {
                // Consider logging the error instead of rethrowing or throw new with more context
                throw new Exception("Error in PopulateDataTableSalary: " + ex.Message, ex);
            }
        }

        private void AddToNotProcessed(PayrollGroup item)
        {
            this.dtNotProc.Rows.Add(1);
            int index = this.dtNotProc.Rows.Count - 1;

            this.dtNotProc.SetValue("SRNo", index, index + 1);
            this.dtNotProc.SetValue("EmpCode", index, Convert.ToString(item.empCode));
            this.dtNotProc.SetValue("EmpName", index, Convert.ToString(item.empName));
            this.dtNotProc.SetValue("BSalary", index, Convert.ToString(item.basicSalary));
            this.dtNotProc.SetValue("Add", index, Convert.ToString(item.addition));
            this.dtNotProc.SetValue("Ded", index, Convert.ToString(item.deduction));
            this.dtNotProc.SetValue("Cont", index, Convert.ToString(item.contribution));
            this.dtNotProc.SetValue("NetPay", index, Convert.ToString(item.netSalary));
            this.dtNotProc.SetValue("OTime", index, Convert.ToString(item.overtime));
            this.dtNotProc.SetValue("Tax", index, Convert.ToString(item.tax));
         


          

        }

        private void AddToProcessed(PayrollGroup item, List<ProcessedJEData> processedJEData)
        {
            this.dtProc.Rows.Add(1);
            int index = this.dtProc.Rows.Count - 1;

            var employeeData = GetEmployeeData(processedJEData, item.empCode.ToString());

                this.dtProc.SetValue("DocNum", index, Convert.ToString(employeeData.DocNum));

            if (employeeData.JournalEntryNo != 0)
            {
                this.dtProc.SetValue("JENo", index, employeeData.JournalEntryNo);
                this.dtProc.SetValue("CSelect", index, "Y");
            }

            this.dtProc.SetValue("SRNo", index, index + 1);
            this.dtProc.SetValue("EmpCode", index, Convert.ToString(item.empCode));
            this.dtProc.SetValue("EmpName", index, Convert.ToString(item.empName));
            this.dtProc.SetValue("BSalary", index, Convert.ToString(item.basicSalary));
            this.dtProc.SetValue("Add", index, Convert.ToString(item.addition));
            this.dtProc.SetValue("Ded", index, Convert.ToString(item.deduction));
            this.dtProc.SetValue("Cont", index, Convert.ToString(item.contribution));
            this.dtProc.SetValue("NetPay", index, Convert.ToString(item.netSalary));
            this.dtProc.SetValue("OTime", index, Convert.ToString(item.overtime));
            this.dtProc.SetValue("Tax", index, Convert.ToString(item.tax));
        }

        // Helper method to simplify setting value and updating total
        private void AddAndTotal(string columnName, DataRow item, int rowIndex, ref double total)
        {
            double value = ToDouble(item[columnName]);
            total += value;
        }

        private double ToDouble(object value)
        {
            double.TryParse(Convert.ToString(value), out double result);
            return result;
        }

        public static EmployeeData GetEmployeeData(List<ProcessedJEData> processedData, string emp)
        {
            return processedData
                .Where(d => d.id == emp)
                .Select(d => new EmployeeData
                {
                    DocNum = d.DocNum,
                    JournalEntryNo = d.JournalEntryNo
                })
                .FirstOrDefault();
        }

        public void FormDataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, ref bool BubbleEvent)
        {
            try
            {
                switch (BusinessObjectInfo.EventType)
                {
                    case SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD:
                    case SAPbouiCOM.BoEventTypes.et_FORM_DATA_UPDATE:
                        {
                            try
                            {
                                if (BusinessObjectInfo.BeforeAction == true)
                                {
                                    if (ValidateAll() == false)
                                    {
                                        System.Media.SystemSounds.Asterisk.Play();
                                        BubbleEvent = false;
                                        return;
                                    }
                                }
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Form Data Add ,Update Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                EventHandler.oApplication.MessageBox("Error : " + ex.Message + " : ", 1, "OK", "CANCEL", "UPDATE");
                                BubbleEvent = false;
                            }
                            break;
                        }
                }
            }
            catch (Exception ex)
            {
                GlobalVariables.oApplication.StatusBar.SetText("Form Data Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        public void MenuEvent(ref SAPbouiCOM.MenuEvent pVal, ref bool BubbleEvent)
        {
        }
        public void RightClickEvent(ref SAPbouiCOM.ContextMenuInfo EventInfo, ref bool BubbleEvent)
        {
        }
       

        public async void ProcessPayrollDataAsync()
        {
            try
            {
                int row = 0;
                this.dtNotProc.Rows.Clear();
                this.dtProc.Rows.Clear();

                this.mtNotProc.Clear();
                this.mtProc.Clear();

                List<uploadData> payrollDataList = new List<uploadData>();
                List<ProcessedJEData> ProcessedJEData = new List<ProcessedJEData>();
                SAPbobsCOM.Recordset rsetProcessedQuery = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                List<string> empCodes = new List<string>();

                string year = this.cmbYear.Selected.Value;
                string month = this.cmbMonth.Selected.Value;
                string query = $@"SELECT T0.""U_EmpCode"", e.""firstName"", T0.""U_ElCode"", T0.""U_ElName"", T0.""U_ElGroup"", T0.""U_Amount"", T0.""U_Transaction_Type"", T0.""U_Type"", T0.""U_BAmount"", T0.""U_Add"", T0.""U_Ded"",T0.""U_Overtime"", T0.""U_Net"", T0.""U_Con"", T0.""U_Tax"" 
                                   FROM ""@UPL1"" T0 INNER JOIN ""@OUPL"" T1 ON T1.""DocEntry"" = T0.""DocEntry"" LEFT JOIN OHEM e ON e.""Code"" = T0.""U_EmpCode"" 
                                   WHERE T1.""DocEntry"" = (SELECT MAX(""DocEntry"") FROM ""@OUPL"" WHERE ""U_Year"" = '{year}' AND ""U_Month"" = '{month}') ORDER BY T0.""U_EmpCode"" ASC;";
                                   

                oRecordset = GlobalVariables.oGFun.DoQuery(query);
                while (!oRecordset.EoF)
                {
                    uploadData _payroll = new uploadData();
                    _payroll.empCode = oRecordset.Fields.Item("U_EmpCode").Value.ToString();
                    _payroll.empName = oRecordset.Fields.Item("firstName").Value.ToString();
                    _payroll.elementCode = oRecordset.Fields.Item("U_ElCode").Value.ToString();
                    _payroll.elementName = oRecordset.Fields.Item("U_ElName").Value.ToString();
                    _payroll.amount = Convert.ToDouble(oRecordset.Fields.Item("U_Amount").Value);
                    _payroll.transaction_type = oRecordset.Fields.Item("U_Transaction_Type").Value.ToString();
                    _payroll.type = oRecordset.Fields.Item("U_Type").Value.ToString();
                    _payroll.basicSalary = Convert.ToDouble(oRecordset.Fields.Item("U_BAmount").Value);
                    _payroll.netSalary = Convert.ToDouble(oRecordset.Fields.Item("U_Net").Value);
                    _payroll.addition = Convert.ToDouble(oRecordset.Fields.Item("U_Add").Value);
                    _payroll.deduction = Convert.ToDouble(oRecordset.Fields.Item("U_Ded").Value);
                    _payroll.contribution = Convert.ToDouble(oRecordset.Fields.Item("U_Con").Value);
                    _payroll.overtime = Convert.ToDouble(oRecordset.Fields.Item("U_Overtime").Value);
                    _payroll.tax = Convert.ToDouble(oRecordset.Fields.Item("U_Tax").Value);

                    payrollDataList.Add(_payroll);
                    oRecordset.MoveNext();
                }

                // === Group and Sum by EmpCode and ElementCode ===
                aList = payrollDataList
                    .GroupBy(p => p.empCode)
                    .Select(g => new PayrollGroup
                    {
                        empCode = g.Key,
                        empName = g.First().empName,
                        basicSalary = g.First().basicSalary,
                        netSalary = g.First().netSalary,
                        addition = g.First().addition,
                        deduction = g.First().deduction,
                        contribution = g.First().contribution,
                        overtime = g.First().overtime,
                        tax = g.First().tax,
                        Details = g.GroupBy(x => x.elementCode)
                                   .Select(e => new uploadData
                                   {
                                       empCode = e.First().empCode,
                                       empName = e.First().empName,
                                       elementCode = e.Key,
                                       elementName = e.First().elementName,
                                       amount = e.Sum(x => x.amount), // ✅ sum duplicate elements
                                       transaction_type = e.First().transaction_type,
                                       type = e.First().type
                                   })
                                   .ToList()
                    })
                    .ToList();


                empCodes = aList.Select(a => a.empCode).Distinct().ToList();

                if (empCodes.Count>0)
                {
                    string inClause = string.Join(",", empCodes);

                    ProcessedJEQuery = $@"Select  a.""DocNum"",a.""DocEntry"",b.""U_EmpCode"",b.""U_JENO"" from ""@PPRO"" a inner join ""@PPRO1"" b on b.""DocEntry""=a.""DocEntry"" 
                                   Where b.""U_EmpCode"" IN ({inClause}) and a.""U_Year""='{this.cmbYear.Value}' and a.""U_Month""='{this.cmbMonth.Value}' order by b.""U_EmpCode"" asc ";
                    rsetProcessedQuery.DoQuery(ProcessedJEQuery);
                    if (rsetProcessedQuery.RecordCount > 0)
                    {
                        while (!rsetProcessedQuery.EoF)
                        {
                            var _item = new ProcessedJEData
                            {
                                id = Convert.ToString(rsetProcessedQuery.Fields.Item("U_EmpCode").Value),
                                DocNum = rsetProcessedQuery.Fields.Item("DocNum").Value,
                                JournalEntryNo = rsetProcessedQuery.Fields.Item("U_JENO").Value,
                            };
                            ProcessedJEData.Add(_item);
                            rsetProcessedQuery.MoveNext();
                        }
                    }
                }

            

                    //var ProcessedList = GetProcessedData();
                    row = 1;



                foreach (var item in aList)
                {
                    //oStatic.Caption = $@"Processing {row}  of {salaryTable.Rows.Count}";
                    PopulateDataTableSalary(item, ProcessedJEData);
                    row++;

                }

                //oStatic.Caption = $@"Processing Completed";
                mtNotProc.LoadFromDataSource();
                mtProc.LoadFromDataSource();

                for (int i = 1; i <= mtProc.RowCount; i++)
                {
                    SAPbouiCOM.CheckBox chkBox = mtProc.Columns.Item(colPSelect.UniqueID).Cells.Item(i).Specific;
                     
                    string jeNo = ((EditText)mtProc.Columns.Item(colPJENo.UniqueID).Cells.Item(i).Specific).Value;
                    if (!string.IsNullOrEmpty(jeNo))
                    {
                        chkBox.Checked = true;

                        mtProc.CommonSetting.SetRowEditable(i, false);
                    }
                }

            }
            catch (Exception ex)

            {
                ex.StackTrace.ToString();       
                EventHandler.oApplication.StatusBar.SetText($"Error processing payroll: {ex.Message}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }


  
        void AddJournalEntryLines(double amount, string debitGL, string creditGL, string elementType, string JobTitle, string EmpType,DateTime docDate,string CostingCode, string CostingCode3, ref double totalAddtion, ref double totalDeduction)
        {
            if (amount > 0)
            {
                if (elementType == "Addition")
                {
                    JournalEntryLines.Add(new Journalentryline
                    {
                        AccountCode = debitGL,
                        Debit = Math.Round(Convert.ToDouble(amount)),
                        Credit = 0.0,
                        DueDate = docDate,
                        TaxDate = docDate,
                        CostingCode = CostingCode,
                        CostingCode3 = CostingCode3,
                        U_JobTitle = JobTitle,
                        U_EmpType = EmpType
                    });
                    totalAddtion = totalAddtion + amount;
                }
                    if (elementType == "Deduction")
                    {

                        JournalEntryLines.Add(new Journalentryline
                        {
                            AccountCode = creditGL,
                            Debit = 0.0,
                            Credit = Math.Round(Convert.ToDouble(amount)),
                            DueDate = docDate,
                            TaxDate = docDate,
                            CostingCode = CostingCode,
                            CostingCode3 = CostingCode3,
                            U_JobTitle = JobTitle,
                            U_EmpType = EmpType
                        });
                    totalDeduction= totalDeduction + amount;
                    }
                    }
                         
        }


        //private string GetAccessTokenRefresh(string Url,string clientId,string clientSecret,string refreshToken)
        //{
        //    var token = OAuthHelper.RefreshAccessTokenAsync(Url, clientId, clientSecret, refreshToken).GetAwaiter().GetResult();
        //    if(token.access_token!=null)
        //    {
        //        string query = $@"UPDATE ""@OAUTH"" SET ""U_Access""='{token.access_token}',""U_Refresh""='{token.refresh_token}',""U_Validity""='{DateTime.Now.AddSeconds(token.expires_in)}' WHERE ""Code""='1'";
        //        GlobalVariables.oGFun.DoQuery(query);
        //    }
          

        //    return token.access_token;
        //}

    }

}



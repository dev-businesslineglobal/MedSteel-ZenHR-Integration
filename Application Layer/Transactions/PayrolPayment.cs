using Payroll.Application_Layer.Transactions;
using Payroll.Models;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Drawing.Drawing2D;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace Payroll
{
    public class PayrolPayment
    {
        private SAPbouiCOM.Form frmPayrolPayment;
        SAPbouiCOM.ChooseFromList CFL_ACCT;
        SAPbouiCOM.Conditions AcctConds;
        SAPbouiCOM.Condition AcctCond;
        private SAPbouiCOM.Conditions oConsF = null;
        private SAPbouiCOM.Condition oConF = null;
        private SAPbouiCOM.ChooseFromList oCFL = null;
        private SAPbouiCOM.DBDataSource oDBDSHeader;
        private SAPbouiCOM.DataTable dtNotPost, dtPost,dtDocDet,dtJEDet,dtViewJE;
        private SAPbouiCOM.Matrix mtNotPost, mtPost,mtDocDet,mtJEDet,mtViewJE;
        private SAPbouiCOM.Column colSRNo,colSelect, colEmpCode, colEmpName, colBSalary, colGSalary, colAdd, colDed, colCont, colBalCont, colOTime, colNetPay,colPayment,ColPaid,ColRemaining;
        private SAPbouiCOM.Column colPSRNo, colPEmpCode, colPEmpName, colPBSalary, colPGSalary, colPAdd, colPDed, colPCont, colPBalCont, colPOtime, colPNetPay,colPPaid, colStatus;
        private SAPbouiCOM.Column colDocEntry,colDocNum, colAmount,colActCode, colActDesc,colDRAmt,colCRAmt,colDocRem;
        private SAPbouiCOM.Column colJEActCode, colJEActDesc, colJEDRAmt, colJECRAmt;
        private SAPbouiCOM.Folder fldNotPost, fldPost;
        private SAPbouiCOM.ComboBox cmbDepartment, cmbPayrollId,cmbDocType;
        private SAPbouiCOM.EditText txtDocEntry,txtDocNum, txtPeriod, dtpDate,txtRemark;
        private SAPbouiCOM.Item btnSelect, btnClear;
        private System.Data.DataTable dtDistribution, dtDistributionOTG;
        private string strFilter,EmpCodes, strEmpCode, strEmpId;
        private decimal Amount = 0,TotalDR, TotalCR, BSalary, GSalary, PerDaySalary, PerDayGSalary, Addition, Deduction, PreContribution,Contribution, Overtime;
        private bool InitializeControl = false;
        private int CurrIndex;
        private System.Data.DataTable dtDocEntry;
        private static string Password, accessToken;
        public void LoadPayrolPayment()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmPayrolPayment, GlobalVariables.payrolpaymentID, GlobalVariables.payrolpaymentxml);
                frmPayrolPayment = EventHandler.oApplication.Forms.Item(GlobalVariables.payrolpaymentID);
                oDBDSHeader = frmPayrolPayment.DataSources.DBDataSources.Item(0);
                this.btnSelect = frmPayrolPayment.Items.Item("btnSelect");
                this.btnClear = frmPayrolPayment.Items.Item("btnClear");
                fldNotPost = frmPayrolPayment.Items.Item("fldNotPost").Specific;
                fldPost = frmPayrolPayment.Items.Item("fldPost").Specific;
                dtNotPost = frmPayrolPayment.DataSources.DataTables.Item("dtNotPost");
                dtPost = frmPayrolPayment.DataSources.DataTables.Item("dtPost");
                dtDocDet = frmPayrolPayment.DataSources.DataTables.Item("dtDocDet");
                dtJEDet = frmPayrolPayment.DataSources.DataTables.Item("dtJEDet");
                dtViewJE = frmPayrolPayment.DataSources.DataTables.Item("dtViewJE");
                this.cmbDepartment = frmPayrolPayment.Items.Item("cmbDept").Specific;
                this.txtDocEntry = frmPayrolPayment.Items.Item("txtDocEnt").Specific;
                this.txtDocNum = frmPayrolPayment.Items.Item("txtDocNum").Specific;
                this.cmbPayrollId = this.frmPayrolPayment.Items.Item("cmbPayId").Specific;
                this.cmbDocType = this.frmPayrolPayment.Items.Item("cmbDocType").Specific;
                this.txtRemark = this.frmPayrolPayment.Items.Item("txtRemark").Specific;
                this.dtpDate = this.frmPayrolPayment.Items.Item("dtpDate").Specific;
                this.cmbDocType.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                this.cmbDocType.Item.DisplayDesc = true;
                this.cmbDocType.Select(0, BoSearchKey.psk_Index);
                mtNotPost = frmPayrolPayment.Items.Item("mtNotPost").Specific;
                mtPost = frmPayrolPayment.Items.Item("mtPost").Specific;
                mtDocDet = frmPayrolPayment.Items.Item("mtDocDet").Specific;
                mtJEDet = frmPayrolPayment.Items.Item("mtJEDet").Specific;
                mtViewJE = frmPayrolPayment.Items.Item("mtViewJE").Specific;
                colSRNo = mtNotPost.Columns.Item("colSRNo");
                colSelect = mtNotPost.Columns.Item("colSelect");
                colEmpCode = mtNotPost.Columns.Item("colEmpCode");
                colEmpName = mtNotPost.Columns.Item("colEmpName");
                colBSalary = mtNotPost.Columns.Item("colBSalary");
                colGSalary = mtNotPost.Columns.Item("colGSalary");
                colAdd = mtNotPost.Columns.Item("colAdd");
                colPayment = mtNotPost.Columns.Item("colPay");
                ColPaid = mtNotPost.Columns.Item("colPaid");
                ColRemaining = mtNotPost.Columns.Item("colRem");
                colDed = mtNotPost.Columns.Item("colDed");
                colCont = mtNotPost.Columns.Item("colCont");
                colBalCont = mtNotPost.Columns.Item("colBalCont");
                colOTime = mtNotPost.Columns.Item("colOTime");
                colNetPay = mtNotPost.Columns.Item("colNetPay");
                colSRNo.DataBind.Bind("dtNotPost", "SRNo");
                colSelect.DataBind.Bind("dtNotPost", "CSelect");
                colEmpCode.DataBind.Bind("dtNotPost", "EmpCode");
                colEmpName.DataBind.Bind("dtNotPost", "EmpName");
                colBSalary.DataBind.Bind("dtNotPost", "BSalary");
                colGSalary.DataBind.Bind("dtNotPost", "GSalary");
                colAdd.DataBind.Bind("dtNotPost", "Add");
                colDed.DataBind.Bind("dtNotPost", "Ded");
                colCont.DataBind.Bind("dtNotPost", "Cont");
                colBalCont.DataBind.Bind("dtNotPost", "BalCont");
                colOTime.DataBind.Bind("dtNotPost", "OTime");
                colNetPay.DataBind.Bind("dtNotPost", "NetPay");
                colPayment.DataBind.Bind("dtNotPost", "Pay");
                ColPaid.DataBind.Bind("dtNotPost", "Paid");
                ColRemaining.DataBind.Bind("dtNotPost", "Rem");
                colPSRNo = mtPost.Columns.Item("colSRNo");
                colPEmpCode = mtPost.Columns.Item("colEmpCode");
                colPEmpName = mtPost.Columns.Item("colEmpName");
                colPBSalary = mtPost.Columns.Item("colBSalary");
                colPGSalary = mtPost.Columns.Item("colGSalary");
                colPAdd = mtPost.Columns.Item("colAdd");
                colPPaid = mtPost.Columns.Item("colPaid");
                colPDed = mtPost.Columns.Item("colDed");
                colPCont = mtPost.Columns.Item("colCont");
                colPBalCont = mtPost.Columns.Item("colBalCont");
                colPOtime = mtPost.Columns.Item("colOTime");
                colPNetPay = mtPost.Columns.Item("colNetPay");
                colStatus = mtPost.Columns.Item("colPStatus");
                colPSRNo.DataBind.Bind("dtPost", "SRNo");
                colPEmpCode.DataBind.Bind("dtPost", "EmpCode");
                colPEmpName.DataBind.Bind("dtPost", "EmpName");
                colPBSalary.DataBind.Bind("dtPost", "BSalary");
                colPGSalary.DataBind.Bind("dtPost", "GSalary");
                colPAdd.DataBind.Bind("dtPost", "Add");
                colPDed.DataBind.Bind("dtPost", "Ded");
                colPCont.DataBind.Bind("dtPost", "Cont");
                colPBalCont.DataBind.Bind("dtPost", "BalCont");
                colPOtime.DataBind.Bind("dtPost", "OTime");
                colPNetPay.DataBind.Bind("dtPost", "NetPay");
                colPPaid.DataBind.Bind("dtPost", "Paid");
                colStatus.DataBind.Bind("dtPost", "PStatus");
                colDocEntry = mtDocDet.Columns.Item("colDocEnt");
                colDocNum = mtDocDet.Columns.Item("colDocNum");
                colAmount = mtDocDet.Columns.Item("colAmount");
                colDocEntry.DataBind.Bind("dtDocDet", "DocEnt");
                colDocNum.DataBind.Bind("dtDocDet", "DocNum");
                colAmount.DataBind.Bind("dtDocDet", "Amount");    
                colActCode = mtJEDet.Columns.Item("colActCode");
                colActDesc = mtJEDet.Columns.Item("colActDesc");
                colDRAmt = mtJEDet.Columns.Item("colDRAmt");
                colCRAmt = mtJEDet.Columns.Item("colCRAmt");
                colDocRem = mtJEDet.Columns.Item("colDocRem");
                colActCode.DataBind.Bind("dtJEDet", "ActCode");
                colActDesc.DataBind.Bind("dtJEDet", "ActDesc");
                colDRAmt.DataBind.Bind("dtJEDet", "DRAmt");
                colCRAmt.DataBind.Bind("dtJEDet", "CRAmt");
                colDocRem.DataBind.Bind("dtJEDet", "DocRem");
                colJEActCode = mtViewJE.Columns.Item("colActCode");
                colJEActDesc = mtViewJE.Columns.Item("colActDesc");
                colJEDRAmt = mtViewJE.Columns.Item("colDRAmt");
                colJECRAmt = mtViewJE.Columns.Item("colCRAmt");
                colJEActCode.DataBind.Bind("dtViewJE", "ActCode");
                colJEActDesc.DataBind.Bind("dtViewJE", "ActDesc");
                colJEDRAmt.DataBind.Bind("dtViewJE", "DRAmt");
                colJECRAmt.DataBind.Bind("dtViewJE", "CRAmt");
                CFL_ACCT = frmPayrolPayment.ChooseFromLists.Item("CFL_Acct");
                AcctConds = CFL_ACCT.GetConditions();
                AcctCond = AcctConds.Add();
                AcctCond.Alias = "Postable";
                AcctCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                AcctCond.CondVal = "Y";
                CFL_ACCT.SetConditions(AcctConds);
             
                colBSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colGSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colAdd.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colDed.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colCont.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colBalCont.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colOTime.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colNetPay.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPBSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPGSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPAdd.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPDed.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPCont.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPBalCont.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPOtime.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPNetPay.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colAmount.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colDRAmt.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colCRAmt.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colJEDRAmt.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colJECRAmt.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPPaid.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colPayment.ColumnSetting.SumType = BoColumnSumType.bst_Manual;

                InitForm();
                this.dtDocEntry = new System.Data.DataTable();
                this.dtDocEntry.Columns.Add("DocEntry", typeof(int));
                this.dtDocEntry.Columns.Add("DocNum", typeof(int));
                this.dtDocEntry.Columns.Add("PayrolId", typeof(string));
                this.dtDocEntry.Columns.Add("Period", typeof(string));
                this.dtDocEntry.Columns.Add("CurrId", typeof(string));
                SetConditionForDocList();
                this.InitializeControl = true;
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
                frmPayrolPayment.Freeze(true);
                frmPayrolPayment.PaneLevel = 1;
                this.fldNotPost.Select();
                SAPbobsCOM.Recordset rsetPayMaster = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                string strQuery = @"SELECT ""Code"",""Name"" FROM ""@PPRM"" ORDER BY ""Name""";
                rsetPayMaster.DoQuery(strQuery);
                for (int i = 0; i < rsetPayMaster.RecordCount; i++)
                {
                    cmbPayrollId.ValidValues.Add(Convert.ToString(rsetPayMaster.Fields.Item("Code").Value), Convert.ToString(rsetPayMaster.Fields.Item("Name").Value));
                    rsetPayMaster.MoveNext();
                }
                cmbPayrollId.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                cmbPayrollId.Item.DisplayDesc = true;


                this.cmbDepartment.ValidValues.Add("-1", "All");
                strQuery = @"SELECT DISTINCT m.""dept"",d.""Name"" FROM OHEM m INNER JOIN OUDP d
                             ON m.""dept"" = d.""Code"" ORDER BY d.""Name""";
                rsetPayMaster.DoQuery(strQuery);
                for (int i = 0; i < rsetPayMaster.RecordCount; i++)
                {
                    cmbDepartment.ValidValues.Add(Convert.ToString(rsetPayMaster.Fields.Item("dept").Value), Convert.ToString(rsetPayMaster.Fields.Item("Name").Value));
                    rsetPayMaster.MoveNext();
                }
                cmbDepartment.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                cmbDepartment.Item.DisplayDesc = true;
                strQuery = @"SELECT ""U_Token"",""U_Password"" from  ""@OCONF"" WHERE ""Code""='1'";
                rsetPayMaster.DoQuery(strQuery);
                if (rsetPayMaster.RecordCount > 0)
                {
                    accessToken = rsetPayMaster.Fields.Item("U_Token").Value;
                    Password = rsetPayMaster.Fields.Item("U_Password").Value;
                }

                this.dtDistribution = new System.Data.DataTable();
                this.dtDistribution.Columns.Add("DocEntry", typeof(int));
                this.dtDistribution.Columns.Add("LineId", typeof(int));
                this.dtDistribution.Columns.Add("EmpCode", typeof(string));
                this.dtDistribution.Columns.Add("DocNum", typeof(string));
                this.dtDistribution.Columns.Add("Category", typeof(string));
                this.dtDistribution.Columns.Add("ElGroup", typeof(string));
                this.dtDistribution.Columns.Add("Amount", typeof(decimal));
                this.dtDistributionOTG = new System.Data.DataTable();               
                this.dtDistributionOTG.Columns.Add("Category", typeof(string));
                this.dtDistributionOTG.Columns.Add("Acct", typeof(string));
                this.dtDistributionOTG.Columns.Add("Amount", typeof(decimal));

                frmPayrolPayment.Freeze(false);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmPayrolPayment.Freeze(false);
            }
        }

        private void PopulateNotPostedMatrixData()
        {
            try
            {
          
                    frmPayrolPayment.Freeze(true);
                if (!string.IsNullOrEmpty(this.txtDocNum.Value))
                {
                    int index = 0;

                    string strQuery = "";
                    SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    SAPbobsCOM.Recordset rset1 = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    this.dtNotPost.Rows.Clear();
                    this.dtPost.Rows.Clear();
                    this.dtDocDet.Rows.Clear();
                    this.dtViewJE.Rows.Clear();

                        strQuery = @"SELECT d.""U_EmpCode"", d.""U_EmpName"", d.""U_Gsalary"", d.""U_BSalary"",d.""U_Add"",d.""U_Ded"",d.""U_NetPay""
                                    FROM ""@PPRO"" m INNER JOIN  ""@PPRO1"" d ON m.""DocEntry"" = d.""DocEntry"" WHERE m.""DocNum"" = " + this.txtDocNum.Value + @" AND ""U_JENO"" IS NOT NULL and  (""U_PostStatus"" is null or  ""U_PostStatus"" = '')  ORDER BY d.""U_EmpCode"" ";
                    

                    rset.DoQuery(strQuery);
                    if (rset.RecordCount > 0)
                    {
                        for (int i = 0; i < rset.RecordCount; i++)
                        {
                            this.dtNotPost.Rows.Add(1);
                             index = this.dtNotPost.Rows.Count - 1;
                            this.BSalary =(Convert.ToDecimal(rset.Fields.Item("U_BSalary").Value));
                            this.GSalary = (Convert.ToDecimal(rset.Fields.Item("U_Gsalary").Value));
                            this.Addition = (Convert.ToDecimal(rset.Fields.Item("U_Add").Value));
                            this.Deduction = (Convert.ToDecimal(rset.Fields.Item("U_Ded").Value));
                            this.dtNotPost.SetValue("SRNo", index, (index + 1));
                            this.dtNotPost.SetValue("EmpCode", index, Convert.ToString(rset.Fields.Item("U_EmpCode").Value));
                            this.dtNotPost.SetValue("EmpName", index, Convert.ToString(rset.Fields.Item("U_EmpName").Value));
                            this.dtNotPost.SetValue("BSalary", index, Convert.ToString(this.BSalary));
                            this.dtNotPost.SetValue("Gsalary", index, Convert.ToString(this.GSalary));
                            this.dtNotPost.SetValue("Add", index, Convert.ToString(this.Addition));
                            this.dtNotPost.SetValue("Ded", index, Convert.ToString(this.Deduction));
                            this.dtNotPost.SetValue("NetPay", index, Convert.ToString(Math.Round(rset.Fields.Item("U_NetPay").Value)));
                            this.dtNotPost.SetValue("Rem", index, Convert.ToString(Math.Round(rset.Fields.Item("U_NetPay").Value)));
                            this.dtNotPost.SetValue("Pay", index, Convert.ToString(Math.Round(rset.Fields.Item("U_NetPay").Value)));
                            rset.MoveNext();
                        }
                    }
   
                    strQuery = $@"SELECT (IFNULL(X.""U_NetPay""-X.""SumApplied"",0)) AS Amount,*  FROM(SELECT d.""U_EmpCode"",d.""U_EmpName"", d.""U_Gsalary"", d.""U_BSalary"",d.""U_Add"",d.""U_Ded"",d.""U_NetPay"",
                                  (SELECT SUM(T1.""SumApplied"") FROM OVPM T0 INNER JOIN VPM4 T1 ON T0.""DocEntry"" = T1.""DocNum"" WHERE T0.""CounterRef"" = m.""DocNum"" AND T1.""OcrCode"" = d.""U_EmpCode"") AS ""SumApplied""  
                                  FROM ""@PPRO"" m INNER JOIN  ""@PPRO1"" d ON m.""DocEntry"" = d.""DocEntry""   WHERE m.""DocNum"" = '{txtDocNum.Value}' AND ""U_JENO"" IS NOT NULL and ""U_PostStatus""='P' ORDER BY d.""U_EmpCode"")AS X";
                    rset.DoQuery(strQuery);
                    if (rset.RecordCount > 0)
                    {
                        for (int i = 0; i < rset.RecordCount; i++)
                        {
                            if (Convert.ToDouble(rset.Fields.Item("Amount").Value)>0)
                            {
                                this.dtNotPost.Rows.Add(1);
                                index = this.dtNotPost.Rows.Count - 1;

                                this.BSalary = (Convert.ToDecimal(rset.Fields.Item("U_BSalary").Value));
                                this.GSalary = (Convert.ToDecimal(rset.Fields.Item("U_Gsalary").Value));
                                this.Addition = (Convert.ToDecimal(rset.Fields.Item("U_Add").Value));
                                this.Deduction = (Convert.ToDecimal(rset.Fields.Item("U_Ded").Value));
                                this.dtNotPost.SetValue("SRNo", index, (index + 1));
                                this.dtNotPost.SetValue("EmpCode", index, Convert.ToString(rset.Fields.Item("U_EmpCode").Value));
                                this.dtNotPost.SetValue("EmpName", index, Convert.ToString(rset.Fields.Item("U_EmpName").Value));
                                this.dtNotPost.SetValue("BSalary", index, Convert.ToString(this.BSalary));
                                this.dtNotPost.SetValue("Gsalary", index, Convert.ToString(this.GSalary));
                                this.dtNotPost.SetValue("Add", index, Convert.ToString(this.Addition));
                                this.dtNotPost.SetValue("Ded", index, Convert.ToString(this.Deduction));
                                this.dtNotPost.SetValue("NetPay", index, Convert.ToString(Math.Round(rset.Fields.Item("U_NetPay").Value)));
                                this.dtNotPost.SetValue("Paid", index, Convert.ToString(Math.Round(rset.Fields.Item("U_NetPay").Value-rset.Fields.Item("Amount").Value)));
                                this.dtNotPost.SetValue("Rem", index, Convert.ToString(rset.Fields.Item("Amount").Value));
                                this.dtNotPost.SetValue("Pay", index, Convert.ToString(rset.Fields.Item("Amount").Value));
                            }

                            this.dtPost.Rows.Add(1);
                            int index1 = this.dtPost.Rows.Count - 1;
                            this.BSalary = Math.Round(Convert.ToDecimal(rset.Fields.Item("U_BSalary").Value));
                            this.GSalary = Math.Round(Convert.ToDecimal(rset.Fields.Item("U_Gsalary").Value));
                            this.Addition = Math.Round(Convert.ToDecimal(rset.Fields.Item("U_Add").Value));
                            this.Deduction = Math.Round(Convert.ToDecimal(rset.Fields.Item("U_Ded").Value));
                            this.dtPost.SetValue("SRNo", index1, (index1 + 1));
                            this.dtPost.SetValue("EmpCode", index1, Convert.ToString(rset.Fields.Item("U_EmpCode").Value));
                            this.dtPost.SetValue("EmpName", index1, Convert.ToString(rset.Fields.Item("U_EmpName").Value));
                            this.dtPost.SetValue("BSalary", index1, Convert.ToString(this.BSalary));
                            this.dtPost.SetValue("Gsalary", index1, Convert.ToString(this.GSalary));
                            this.dtPost.SetValue("Add", index1, Convert.ToString(this.Addition));
                            this.dtPost.SetValue("Ded", index1, Convert.ToString(this.Deduction));
                            this.dtPost.SetValue("NetPay", index1, Convert.ToString(rset.Fields.Item("U_NetPay").Value));
                            this.dtPost.SetValue("Paid", index1, Convert.ToString(rset.Fields.Item("SumApplied").Value));
                            rset.MoveNext();
                        }
                    }
                   

                    strQuery = @"SELECT Sum(x.""SumApplied"") AS SUMPAID,* FROM(SELECT T0.""DocNum"",IFNULL(T0.""DocEntry"",0) AS OTGDOCENT,d.""U_NetPay"" ,T1.""SumApplied""
                                FROM  ""@PPRO"" m INNER JOIN  ""@PPRO1"" d
                                ON m.""DocEntry"" = d.""DocEntry"" INNER JOIN OVPM T0 ON T0.""CounterRef""=m.""DocNum"" INNER JOIN VPM4 T1 ON T0.""DocEntry"" = T1.""DocNum"" and T1.""OcrCode""=d.""U_EmpCode"" WHERE ""U_OTGNo"" IS NOT NULL AND m.""DocNum"" = " + this.txtDocNum.Value + @" ORDER BY d.""U_EmpCode"") AS X group by X.""DocNum"",X.OTGDOCENT,X.""U_NetPay"" ,X.""SumApplied""";

                    rset.DoQuery(strQuery);
                    if (rset.RecordCount > 0)
                    {
                        for (int i = 0; i < rset.RecordCount; i++)
                    {
                        this.dtDocDet.Rows.Add(1);
                        int index2 = this.dtDocDet.Rows.Count - 1;
                        this.dtDocDet.SetValue("DocEnt", index2, Convert.ToString(rset.Fields.Item("OTGDOCENT").Value));
                        this.dtDocDet.SetValue("DocNum", index2, Convert.ToString(rset.Fields.Item("DocNum").Value));
                        this.dtDocDet.SetValue("Amount", index2, Convert.ToString(rset.Fields.Item("SUMPAID").Value));
                        rset.MoveNext();
                    }

                    
                    }
                }
                mtDocDet.LoadFromDataSource();
                mtPost.LoadFromDataSource();
                this.mtNotPost.LoadFromDataSource();
                frmPayrolPayment.Freeze(false);
            }
            
            catch (Exception ex)
            {
                frmPayrolPayment.Freeze(false);
                throw ex;
            }
        }

        public bool ValidateAll()
        {
            try
            {
                if (Convert.ToString(this.txtDocNum.Value) == "")
                {
                    EventHandler.oApplication.StatusBar.SetText("Doc Num can't be blank", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                if (Convert.ToString(this.dtpDate.Value) == "")
                {
                    EventHandler.oApplication.StatusBar.SetText("Payment Date can't be blank", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }

                if (Convert.ToString(this.frmPayrolPayment.DataSources.UserDataSources.Item("udAcctCode").Value) == "")
                {
                    EventHandler.oApplication.StatusBar.SetText("Acct Code can't be blank", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                if (this.mtNotPost.RowCount == 0)
                {
                    EventHandler.oApplication.StatusBar.SetText("There is no detail to process", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                if (this.mtNotPost.RowCount > 0)
                {
                    for (int i = 1; i <= mtNotPost.RowCount; i++)
                    {
                        var isChecked = (mtNotPost.Columns.Item(colSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox).Checked;
                        double paymentValue = Convert.ToDouble((mtNotPost.Columns.Item(colPayment.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);

                    
                        if (paymentValue == 0 &&  isChecked==true)
                        {
                            EventHandler.oApplication.StatusBar.SetText("Payment value cannot be zero", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            return false;
                        }

                    }
                    return true;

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
                                    if (pVal.ItemUID == "txtDocEnt")
                                    {
                                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocEntry").Value = val;
                                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocNum").Value = Convert.ToString(oDataTable.GetValue("DocNum", 0));
                                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udCurrId").Value = Convert.ToString(oDataTable.GetValue("U_Curr", 0));
                                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udMonth").Value = Convert.ToString(oDataTable.GetValue("U_Month", 0));
                                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udYear").Value = Convert.ToString(oDataTable.GetValue("U_Year", 0));
                                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udDept").Value = Convert.ToString(oDataTable.GetValue("U_Dept", 0));
                                         PopulateNotPostedMatrixData();
                                    }
                                    else if (pVal.ItemUID == "txtActCode")
                                    {
                                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udAcctCode").Value = val;
                                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udAcctName").Value = Convert.ToString(oDataTable.GetValue("AcctName", 0));
                                    }
                                }
                            }
                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_CLICK:
                        {
                            if (pVal.ItemUID == "1")
                            {
                                if ((frmPayrolPayment.Mode == BoFormMode.fm_ADD_MODE || frmPayrolPayment.Mode == BoFormMode.fm_UPDATE_MODE) && pVal.Before_Action==true)
                                {
                                    if (EventHandler.oApplication.MessageBox("Are you sure you want to post Outgoing Payments? If you forgot to add partial payments for any employee, please check it before proceeding. Continue?", 1, "Ok", "Cancel") == 1)
                                    {
                                        if (ValidateAll() == true)
                                    {
                                        try
                                        {
                                            List<PartailPayments> plist = new List<PartailPayments>(); 
                                            EventHandler.oApplication.StatusBar.SetText($@"Payment Process Started", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                                            var log = new SapLogin
                                            {
                                                CompanyDB = GlobalVariables.oCompany.CompanyDB,
                                                UserName = "B1i",
                                                Password = Password
                                            };
                                            List<Paymentaccount> AccountPayments =new List<Paymentaccount>();
                                            string URL = @"https://auk.vdc.services:50000//b1s/v1/Login";
                                            GlobalFunctions oFGN = new GlobalFunctions();

                                            var b1Session = oFGN.PostJsonRequest<B1Session>(URL, log, "POST");

                                            EmpCodes = "";
                                            this.dtDistribution.Rows.Clear();
                                            this.Amount = 0;
                                            double NetAmount = 0;
                                            int lineid = 0;
                                            string actcode = "";
                                            for (int i = 1; i <= this.mtNotPost.RowCount; i++)
                                            {
                                                if (Convert.ToBoolean((mtNotPost.Columns.Item(colSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox).Checked) == true)
                                                {
                                                    EmpCodes += Convert.ToString((mtNotPost.Columns.Item(colEmpCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) + ",";

                                                    var Partail= new PartailPayments { EmpCode = Convert.ToString((mtNotPost.Columns.Item(colEmpCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value), PartailNetPay = Convert.ToDouble((mtNotPost.Columns.Item(colPayment.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) };
                                                    plist.Add(Partail);
                                                }
                                            
                                            }
                                            EmpCodes += "0";
                                            SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                            SAPbobsCOM.Recordset rset1 = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                                            string strQuery = "";
                                            strQuery = @"SELECT  x.""DocEntry"",x.""LineId"",x.""U_EmpCode"",x.""U_NetPay"",x.""U_Dept"" FROM (
                                                         SELECT m.""DocEntry"",d.""LineId"",d.""U_EmpCode"",d.""U_NetPay"",d.""U_Dept""FROM ""@PPRO"" m
                                                         INNER JOIN ""@PPRO1"" d ON m.""DocEntry"" = d.""DocEntry"" WHERE m.""DocNum"" =  '" + this.txtDocNum.Value + @"') x
                                                         WHERE ""U_EmpCode"" IN(" + EmpCodes + @") ORDER BY x.""LineId""";



                                            rset.DoQuery(strQuery);
                                            if (rset.RecordCount > 0)
                                            {
                                                string Deapatment = rset.Fields.Item("U_Dept").Value;
                                                strQuery = $@"SELECT ""U_Credit"" from ""@OGLD"" WHERE ""U_Dept""='{Deapatment}'";
                                                rset1.DoQuery(strQuery);
                                                this.dtViewJE.Rows.Clear();
                                                if (rset1.RecordCount > 0)
                                                {
                                                    actcode = Convert.ToString(rset1.Fields.Item("U_Credit").Value);
                                                }
                                                for (int i = 0; i < rset.RecordCount; i++)
                                                {
                                                    System.Data.DataRow dr = this.dtDistribution.NewRow();
                                                    dr["DocEntry"] = Convert.ToString(rset.Fields.Item("DocEntry").Value);
                                                    dr["LineId"] = Convert.ToString(rset.Fields.Item("LineId").Value);
                                                    dr["EmpCode"] = Convert.ToString(rset.Fields.Item("U_EmpCode").Value);
                                                    dr["Amount"] = Convert.ToString(rset.Fields.Item("U_NetPay").Value);
                                                    this.dtDistribution.Rows.Add(dr);
                                                    Amount = Convert.ToDecimal((rset.Fields.Item("U_NetPay").Value));
                                                    var salary = plist.Where(d => d.EmpCode == Convert.ToString(rset.Fields.Item("U_EmpCode").Value));

                                                    var AcoountPayment = new Paymentaccount
                                                    {
                                                        AccountCode = actcode,
                                                        SumPaid = Convert.ToDouble(salary.FirstOrDefault().PartailNetPay),
                                                        ProfitCenter = Convert.ToString(rset.Fields.Item("U_EmpCode").Value)
                                                    };
                                                    AccountPayments.Add(AcoountPayment);

                                                   NetAmount += (Convert.ToDouble(Math.Round(Convert.ToDecimal(salary.FirstOrDefault().PartailNetPay))));                                             
                                                    rset.MoveNext();
                                                }
                                                DateTime paydate = DateTime.MinValue;
                                                DateTime.TryParseExact(this.dtpDate.Value, "yyyyMMdd", null, System.Globalization.DateTimeStyles.None, out paydate);
                                                 var Payments = new VendorPayments {
                                                    DocObjectCode = "bopot_OutgoingPayments",
                                                    CounterReference = this.txtDocNum.Value,
                                                    JournalRemarks = this.txtRemark.Value,
                                                    DocDate = paydate,
                                                    DocType = "rAccount",
                                                    CashAccount = this.frmPayrolPayment.DataSources.UserDataSources.Item("udAcctCode").Value,
                                                    CashSum = Math.Round(NetAmount),
                                                    PaymentAccounts= AccountPayments.ToArray()

                                                };
                                                string PayrollPayments = @"https://auk.vdc.services:50000//b1s/v1/VendorPayments";
                                                var PaymentsResponse = oFGN.PostJsonEmployeet<VendorPayments>(PayrollPayments, Payments, "POST", b1Session.SessionId);
                                                if (PaymentsResponse.DocNum > 0)
                                                {
                                                    int DocNum =Convert.ToInt32( PaymentsResponse.DocNum);
                                                    EventHandler.oApplication.StatusBar.SetText($@"Payment Posted Succesfully DocNum:{DocNum}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                                                    SAPbobsCOM.GeneralService oGeneralService = null;
                                                    SAPbobsCOM.GeneralData oGeneralData = null;
                                                    SAPbobsCOM.GeneralDataCollection oSons = null;
                                                    SAPbobsCOM.CompanyService sCmp = null;
                                                    SAPbobsCOM.GeneralDataParams oGeneralParams;

                                                    sCmp = GlobalVariables.oCompany.GetCompanyService();
                                                    oGeneralService = sCmp.GetGeneralService("PPRO");
                                                    oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                                    oGeneralParams = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                                                    oGeneralParams.SetProperty("DocEntry", this.txtDocEntry.Value);
                                                    oGeneralData = oGeneralService.GetByParams(oGeneralParams);
                                                    oSons = oGeneralData.Child("PPRO1");
                                                    foreach (System.Data.DataRow d in this.dtDistribution.Rows)
                                                    {
                                                        oSons.Item(Convert.ToInt16(d["LineId"]) - 1).SetProperty("U_DocNum", Convert.ToString(d["DocNum"]));
                                                        oSons.Item(Convert.ToInt16(d["LineId"]) - 1).SetProperty("U_PostStatus", "P");
                                                        oSons.Item(Convert.ToInt16(d["LineId"]) - 1).SetProperty("U_OTGNo", DocNum.ToString());
                                                        oSons.Item(Convert.ToInt16(d["LineId"]) - 1).SetProperty("U_PayDate", paydate.ToString());
                                                    }
                                                    oGeneralService.Update(oGeneralData);
                                                    fldPost.Select();
                                                     PopulateNotPostedMatrixData();

                                                    }
                                                }
                                        }




                                        catch (Exception ex)
                                        {
 
                                            EventHandler.oApplication.StatusBar.SetText("Item Event Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                        }
        }


                                        BubbleEvent = false;
                                        //frmPayrolPayment.Mode = BoFormMode.fm_ADD_MODE;
                                        //  ResetFormValues();
                                        //  frmElementTransactions.ActiveItem = "txtEmpID";
                                        return;
                                        Environment.Exit(0);
                                    }
                                    }
                                    else
                                    {
                                        System.Media.SystemSounds.Asterisk.Play();
                                        BubbleEvent = false;
                                        return;
                                        Environment.Exit(0);
                                    }
                                }
                            
                            else if (pVal.ItemUID == "fldViewJE" && pVal.BeforeAction == false)
                            {
                                EmpCodes = "";
                                Amount = 0;
                                for (int i = 1; i <= this.mtNotPost.RowCount; i++)
                                {
                                    if (Convert.ToBoolean((mtNotPost.Columns.Item(colSelect.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.CheckBox).Checked) == true)
                                    {
                                        Amount += Convert.ToDecimal((mtNotPost.Columns.Item(colNetPay.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                    }
                                }
                            
                                if (this.Amount > 0)
                                {
                                    SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
 
                                    string strQuery = $@"(Select ""U_Debit"",""U_Credit"" from ""@OGLD"" WHERE ""U_Dept""='{this.cmbDepartment.Value}')";
                                    rset.DoQuery(strQuery);
                                    this.dtViewJE.Rows.Clear();
                                    if (rset.RecordCount > 0)
                                    {
                                        this.dtViewJE.Rows.Add(1);
                                        int index = this.dtViewJE.Rows.Count - 1;
                                        this.dtViewJE.SetValue("ActCode", index, Convert.ToString(rset.Fields.Item("U_Credit").Value));
                                        this.dtViewJE.SetValue("DRAmt", index, this.Amount.ToString());
                                        this.dtViewJE.SetValue("CRAmt", index, 0);
                                        this.dtViewJE.Rows.Add(1);
                                        index = this.dtViewJE.Rows.Count - 1;
                                        this.dtViewJE.SetValue("ActCode", index, Convert.ToString(rset.Fields.Item("U_Debit").Value));
                                        this.dtViewJE.SetValue("DRAmt", index, 0);
                                        this.dtViewJE.SetValue("CRAmt", index, this.Amount.ToString());
                              
                                    }
                                    mtViewJE.LoadFromDataSource();
                                }
                            }
                            else if (pVal.ItemUID == "btnSelect")
                            {
                                if (this.dtNotPost.Rows.Count > 0)
                                {
                                    frmPayrolPayment.Freeze(true);
                                    for (int index = 0; index < this.dtNotPost.Rows.Count; index++)
                                    {
                                        this.dtNotPost.SetValue("CSelect", index, "Y");
                                    }
                                    this.mtNotPost.LoadFromDataSource();
                                    frmPayrolPayment.Freeze(false);
                                }
                                else
                                    EventHandler.oApplication.StatusBar.SetText("There is no record to Select", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            }
                            else if (pVal.ItemUID == "btnClear")
                            {
                                if (this.dtNotPost.Rows.Count > 0)
                                {
                                    frmPayrolPayment.Freeze(true);
                                    for (int index = 0; index < this.dtNotPost.Rows.Count; index++)
                                    {
                                        this.dtNotPost.SetValue("CSelect", index, "N");
                                    }
                                    this.mtNotPost.LoadFromDataSource();
                                    frmPayrolPayment.Freeze(false);
                                }
                                else
                                    EventHandler.oApplication.StatusBar.SetText("There is no record to Clear", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            }
                            else if (pVal.ItemUID == "mtNotPost" && pVal.Row > 0 && pVal.ColUID == "colSelect" && pVal.BeforeAction == false)
                            {
                                if (Convert.ToBoolean((mtNotPost.Columns.Item(colSelect.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.CheckBox).Checked) == true)
                                {
                                    this.dtNotPost.SetValue("CSelect", pVal.Row - 1, "Y");
                                }
                                else
                                {
                                    this.dtNotPost.SetValue("CSelect", pVal.Row - 1, "N");
                                }
                            }
                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_DOUBLE_CLICK:
                        {
                            if (pVal.BeforeAction == false)
                            {
                                SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                if (pVal.ItemUID == "mtDocDet" && pVal.ColUID == colDocNum.UniqueID && pVal.Row > 0)
                                {
                                    this.dtJEDet.Rows.Clear();
                                    string d = Convert.ToString((mtDocDet.Columns.Item(colDocNum.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                    if (!string.IsNullOrEmpty(d))
                                    {
                                        string strQuery = @"SELECT d.""Account"", o.""AcctName"", d.""Debit"", d.""Credit"",""LineMemo"" FROM JDT1 d
                                                    INNER JOIN OACT o ON d.""Account"" = o.""AcctCode"" WHERE d.""TransType""  = '46' AND d.""Ref1"" = '" + d + "'";
                                        rset.DoQuery(strQuery);
                                        if (rset.RecordCount > 0)
                                        {
                                            this.TotalDR = 0;
                                            this.TotalCR = 0;
                                            for (int i = 0; i < rset.RecordCount; i++)
                                            {
                                                this.dtJEDet.Rows.Add(1);
                                                int index = this.dtJEDet.Rows.Count - 1;
                                                this.dtJEDet.SetValue("ActCode", index, Convert.ToString(rset.Fields.Item("Account").Value));
                                                this.dtJEDet.SetValue("ActDesc", index, Convert.ToString(rset.Fields.Item("AcctName").Value));
                                                this.dtJEDet.SetValue("DRAmt", index, Convert.ToString(rset.Fields.Item("Debit").Value));
                                                this.dtJEDet.SetValue("CRAmt", index, Convert.ToString(rset.Fields.Item("Credit").Value));
                                                this.dtJEDet.SetValue("DocRem", index, Convert.ToString(rset.Fields.Item("LineMemo").Value));
                                                this.TotalDR += Convert.ToDecimal(rset.Fields.Item("Debit").Value);
                                                this.TotalCR += Convert.ToDecimal(rset.Fields.Item("Credit").Value);
                                                rset.MoveNext();
                                            }
                                            mtJEDet.LoadFromDataSource();
                                        }
                                        else
                                        {
                                            mtJEDet.LoadFromDataSource();
                                        }

                                        this.colDRAmt.ColumnSetting.SumValue = this.TotalDR.ToString();
                                        this.colCRAmt.ColumnSetting.SumValue = this.TotalCR.ToString();
                                    }
                                }
                            }
                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_COMBO_SELECT:
                        {
                            if (this.cmbDepartment != null && pVal.ItemUID == this.cmbDepartment.Item.UniqueID && pVal.BeforeAction == false && this.InitializeControl == true)
                            {
                                PopulateNotPostedMatrixData();
                                frmPayrolPayment.PaneLevel = 1;
                                this.fldNotPost.Select();
                            }
                            else if (this.cmbDocType != null && pVal.ItemUID == this.cmbDocType.Item.UniqueID && this.InitializeControl == true)
                            {
                                this.dtNotPost.Rows.Clear();
                                this.mtNotPost.LoadFromDataSource();
                                this.dtPost.Rows.Clear();
                                this.mtPost.LoadFromDataSource();
                                this.dtDocDet.Rows.Clear();
                                this.mtDocDet.LoadFromDataSource();
                                this.dtJEDet.Rows.Clear();
                                this.mtJEDet.LoadFromDataSource();
                                this.dtViewJE.Rows.Clear();
                                this.mtViewJE.LoadFromDataSource();
                                this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocEntry").Value = "";
                                this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocNum").Value = "";
                                this.frmPayrolPayment.DataSources.UserDataSources.Item("udCurrId").Value = "";
                                this.frmPayrolPayment.DataSources.UserDataSources.Item("udPayId").Value = "";
                                this.frmPayrolPayment.DataSources.UserDataSources.Item("udPeriod").Value = ""; ;
                                SetConditionForDocList();
                            }
                            break;
                        }
                    //case SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED:
                    //    {
                    //        frmPayrolPayment.Freeze(true);


                    //         if (pVal.ItemUID == "mtJEDet" && pVal.Row > 0 && pVal.ColUID == "colActCode" && pVal.BeforeAction == false)
                    //        {
                    //            this.strEmpCode = this.dt.GetValue("EmpCode", pVal.Row - 1);
                    //            SAPbobsCOM.Recordset rsetEmp = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    //            string strQuery = @"SELECT ""empID"" FROM OHEM WHERE ""Code"" = '" + strEmpCode + "'";
                    //            rsetEmp.DoQuery(strQuery);
                    //            if (rsetEmp.RecordCount > 0)
                    //            {
                    //                this.strEmpId = Convert.ToString(rsetEmp.Fields.Item("empID").Value);
                    //                EventHandler.oApplication.OpenForm(SAPbouiCOM.BoFormObjectEnum.fo_Employee, "", strEmpId.ToString());
                    //            }

                    //        }
                    //        //if (pVal.ItemUID == "mtNotPost" && pVal.Row > 0 && pVal.ColUID == colEmpCode.UniqueID && pVal.BeforeAction == true)
                    //        //{
                    //        //    this.strEmpCode = this.dtNotPost.GetValue("EmpCode", pVal.Row - 1);
                    //        //    SAPbobsCOM.Recordset rsetEmp = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    //        //    string strQuery = @"SELECT ""empID"" FROM OHEM WHERE ""Code"" = '" + strEmpCode + "'";
                    //        //    rsetEmp.DoQuery(strQuery);
                    //        //    if (rsetEmp.RecordCount > 0)
                    //        //    {
                    //        //        this.strEmpId = Convert.ToString(rsetEmp.Fields.Item("empID").Value);
                    //        //    }
                    //        //    else
                    //        //        this.strEmpId = "0";
                    //        //    this.dtNotPost.SetValue("EmpCode", pVal.Row - 1, strEmpId);
                    //        //    mtNotPost.LoadFromDataSource();
                    //        //}
                    //        //else if (pVal.ItemUID == "mtNotPost" && pVal.Row > 0 && pVal.ColUID == colEmpCode.UniqueID && pVal.BeforeAction == false)
                    //        //{
                    //        //    this.dtNotPost.SetValue("EmpCode", pVal.Row - 1, strEmpCode);
                    //        //    mtNotPost.LoadFromDataSource();
                    //        //}
                    //        //else if (pVal.ItemUID == "mtProc" && pVal.Row > 0 && pVal.ColUID == colPEmpCode.UniqueID && pVal.BeforeAction == true)
                    //        //{
                    //        //    this.strEmpCode = this.dtPost.GetValue("EmpCode", pVal.Row - 1);
                    //        //    SAPbobsCOM.Recordset rsetEmp = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    //        //    string strQuery = @"SELECT ""empID"" FROM OHEM WHERE ""Code"" = '" + strEmpCode + "'";
                    //        //    rsetEmp.DoQuery(strQuery);
                    //        //    if (rsetEmp.RecordCount > 0)
                    //        //    {
                    //        //        this.strEmpId = Convert.ToString(rsetEmp.Fields.Item("empID").Value);
                    //        //    }
                    //        //    else
                    //        //        this.strEmpId = "0";
                    //        //    this.dtPost.SetValue("EmpCode", pVal.Row - 1, strEmpId);
                    //        //    mtPost.LoadFromDataSource();
                    //        //}
                    //        //else if (pVal.ItemUID == "mtProc" && pVal.Row > 0 && pVal.ColUID == colPEmpCode.UniqueID && pVal.BeforeAction == false)
                    //        //{
                    //        //    this.dtPost.SetValue("EmpCode", pVal.Row - 1, strEmpCode);
                    //        //    mtPost.LoadFromDataSource();
                    //        //}

                    //        frmPayrolPayment.Freeze(false);
                    //        break;
                    // }
                    case SAPbouiCOM.BoEventTypes.et_FORM_ACTIVATE:
                        {
                           // if (pVal.BeforeAction == false)
                            {
                                if (!string.IsNullOrEmpty(PayrolList.sDocEntry))
                                {
                                    
                                    string docentry = PayrolList.sDocEntry;
                                    PayrolList.sDocEntry = "";
                                    this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocEntry").Value = docentry;
                                    this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocNum").Value = PayrolList.sDocNum;
                                    this.txtDocNum.Value = PayrolList.sDocNum;
                                    this.frmPayrolPayment.DataSources.UserDataSources.Item("udCurrId").Value = PayrolList.sCurrId;
                                    this.frmPayrolPayment.DataSources.UserDataSources.Item("udPayId").Value = PayrolList.sPayroll;
                                    this.frmPayrolPayment.DataSources.UserDataSources.Item("udPeriod").Value = PayrolList.sPeriod;
                                    PopulateNotPostedMatrixData();
                                    this.txtDocEntry.Item.Click();
                                    frmPayrolPayment.Mode = BoFormMode.fm_OK_MODE;
                                    GlobalVariables.oForm = frmPayrolPayment;
                                }
                            }
                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_LOST_FOCUS:
                        {
                            if (pVal.BeforeAction == false && pVal.ItemUID=="mtNotPost"&& pVal.ColUID=="colPay")
                            {
                                double Remaining = Convert.ToDouble((mtNotPost.Columns.Item(ColRemaining.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                double Payament = Convert.ToDouble((mtNotPost.Columns.Item(colPayment.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                if(Payament> Remaining)
                                {
                                    (mtNotPost.Columns.Item(colPayment.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value = Remaining.ToString();
                                    EventHandler.oApplication.StatusBar.SetText("Payment Value Exceeds the Remaining Amount" , SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                }

                            }
                            break;
                        }


                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Item Event Click Event Failed1:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        private void SetConditionForDocList()
        {
            try
            {
             
                    this.txtDocEntry.ChooseFromListUID = "CFL_PPRO";
                    this.txtDocEntry.ChooseFromListAlias = "DocEntry";
                    oCFL = frmPayrolPayment.ChooseFromLists.Item("CFL_PPRO");
                    SAPbouiCOM.Conditions oEmptyConds = null;
                    oCFL.SetConditions(oEmptyConds);
                    oConsF = oCFL.GetConditions();

                    if (oConsF.Count == 0)
                { 
               SAPbobsCOM.Recordset rsetEmp = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    string strQuery = @"SELECT DISTINCT m.""DocNum"" FROM ""@PPRO"" m
                                                            INNER JOIN ""@PPRO1"" d ON m.""DocEntry"" = d.""DocEntry"" where d.""U_JENO"" IS NOT NULl ORDER BY m.""DocNum""";
                    rsetEmp.DoQuery(strQuery);
                        int RC = rsetEmp.RecordCount;
                        if (RC > 0)
                        {
                            for (int i = 1; i <= RC; i++)
                            {
                                oConF = oConsF.Add();
                                oConF.Alias = "DocNum";
                                oConF.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                                oConF.CondVal = Convert.ToString(rsetEmp.Fields.Item("DocNum").Value);
                                if (i < RC)
                                    oConF.Relationship = BoConditionRelationship.cr_OR;
                                rsetEmp.MoveNext();
                            }
                            oCFL.SetConditions(oConsF);
                        }
                        else
                        {
                            oConF = oConsF.Add();
                            oConF.Alias = "DocNum";
                            oConF.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                            oConF.CondVal = "0";
                            oCFL.SetConditions(oConsF);
                        }
                    }
                
          
            }
            catch(Exception ex)
            {
                throw ex;
            }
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
                                if (BusinessObjectInfo.BeforeAction)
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
                    case SAPbouiCOM.BoEventTypes.et_FORM_DATA_LOAD:
                        {
                            frmPayrolPayment.Mode = BoFormMode.fm_UPDATE_MODE;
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
            switch (pVal.MenuUID)
            {
                case "1281":
                    {
                         PayrolList.sPaymentType = this.cmbDocType.Value;
                        BubbleEvent = false;
                        if (GlobalVariables.oGFun.FormExist(GlobalVariables.payrollistID))
                        {
                            EventHandler.oApplication.Forms.Item(GlobalVariables.payrollistID).Visible = true;
                            EventHandler.oApplication.Forms.Item(GlobalVariables.payrollistID).Select();
                        }
                        else
                        {
                            GlobalVariables.oPayrolList.LoadPayrolList();
                        }
                        
                        
                        break;
                    }
                case "1282":
                    {
                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocEntry").Value = "";
                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocNum").Value = "";
                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udCurrId").Value = "";
                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udPayId").Value = "";
                        this.frmPayrolPayment.DataSources.UserDataSources.Item("udPeriod").Value = "";
                        //frmPayrolPayment.Mode = BoFormMode.fm_ADD_MODE;
                        BubbleEvent = false;
                        break;
                    }
                case "1288":
                    {
                        BubbleEvent = false;
                        //ResetFormValues();
                        if (this.dtDocEntry != null && this.dtDocEntry.Rows.Count > 0)
                        {
                            if (this.CurrIndex == this.dtDocEntry.Rows.Count - 1)
                                this.CurrIndex = 0;
                            else
                                this.CurrIndex++;
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocEntry").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["DocEntry"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocNum").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["DocNum"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udPayId").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["PayrolId"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udPeriod").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["Period"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udCurrId").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["CurrId"]);
                            PopulateNotPostedMatrixData();
                            //PopulatePayment();
                        }
                        break;
                    }
                case "1289":
                    {
                        BubbleEvent = false;
                        //ResetFormValues();
                        if (this.dtDocEntry != null && this.dtDocEntry.Rows.Count > 0)
                        {
                            if (this.CurrIndex == 0)
                                this.CurrIndex = this.dtDocEntry.Rows.Count - 1;
                            else
                                this.CurrIndex--;
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocEntry").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["DocEntry"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocNum").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["DocNum"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udPayId").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["PayrolId"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udPeriod").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["Period"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udCurrId").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["CurrId"]);
                            PopulateNotPostedMatrixData();
                        }
                        break;
                    }
                case "1290":
                    {
                        BubbleEvent = false;
                        //ResetFormValues();
                        if (this.dtDocEntry != null && this.dtDocEntry.Rows.Count > 0)
                        {
                            CurrIndex = 0;
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocEntry").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["DocEntry"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocNum").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["DocNum"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udPayId").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["PayrolId"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udPeriod").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["Period"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udCurrId").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["CurrId"]);
                            PopulateNotPostedMatrixData();
                        }
                        break;
                    }
                case "1291":
                    {
                        BubbleEvent = true;
                        //ResetFormValues();
                        if (this.dtDocEntry != null && this.dtDocEntry.Rows.Count > 0)
                        {
                            this.CurrIndex = this.dtDocEntry.Rows.Count - 1;
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocEntry").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["DocEntry"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udDocNum").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["DocNum"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udPayId").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["PayrolId"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udPeriod").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["Period"]);
                            this.frmPayrolPayment.DataSources.UserDataSources.Item("udCurrId").Value = Convert.ToString(this.dtDocEntry.Rows[CurrIndex]["CurrId"]);
                            PopulateNotPostedMatrixData();
                        }
                        break;
                    }
            }
        }
        public void RightClickEvent(ref SAPbouiCOM.ContextMenuInfo EventInfo, ref bool BubbleEvent)
        {
        }
    }
}

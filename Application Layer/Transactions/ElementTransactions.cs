using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll
{
   public class ElementTransactions
    {
        SAPbouiCOM.Form frmElementTransactions;
        SAPbouiCOM.EditText txtEmpID,txtEmpName,txtDocEntry,txtDocNum, txtRef;
        SAPbouiCOM.ComboBox txtYear, txtMonth;
        private Column colPayElm, colPayDesc,colElType,colPayVal;
        private Column colDocType, colDocNum, colDocDate, colAmount, colBal,colOTGNo;
        private SAPbouiCOM.Folder fldElement;
        private SAPbouiCOM.Matrix mtElements,mtLoanAdv;
        private SAPbouiCOM.DataTable dtLoanAdv;        
        SAPbouiCOM.DBDataSource oDBDSHeader, oDBDSDetail;
        SAPbobsCOM.GeneralService oGeneralService = null;
        SAPbobsCOM.GeneralData oGeneralData = null;
        SAPbobsCOM.GeneralDataCollection oSons = null;
        SAPbobsCOM.GeneralData oSon = null;
        SAPbobsCOM.CompanyService sCmp = null;
        SAPbobsCOM.GeneralDataParams oGeneralParams;
        int dtSize;
        string strEmpCode,strEmpId;
        private SAPbouiCOM.Conditions oConsF = null;
        private SAPbouiCOM.Condition oConF = null;
        private SAPbouiCOM.ChooseFromList oCFL = null;
        public void LoadElementTransactions()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmElementTransactions, GlobalVariables.elementtransactionID, GlobalVariables.elementtransactionxml);
                frmElementTransactions = EventHandler.oApplication.Forms.Item(GlobalVariables.elementtransactionID);
                int a = frmElementTransactions.DataSources.DBDataSources.Count;
                oDBDSHeader = frmElementTransactions.DataSources.DBDataSources.Item(0);
                oDBDSDetail = frmElementTransactions.DataSources.DBDataSources.Item(1);
                //oMatrix = frmPayMaster.Items.Item("matrix1").Specific;
                //DefineModesForFields();
                //InitForm();
                txtEmpID = frmElementTransactions.Items.Item("txtEmpID").Specific;
                txtEmpName = frmElementTransactions.Items.Item("txtEmpName").Specific;
                txtRef = frmElementTransactions.Items.Item("txtRef").Specific;
                txtDocEntry = frmElementTransactions.Items.Item("txtDocEnt").Specific;
                txtDocNum = frmElementTransactions.Items.Item("txtDocNum").Specific;
                txtYear = frmElementTransactions.Items.Item("Year").Specific;
                txtMonth = frmElementTransactions.Items.Item("Month").Specific;

                //frmElementTransactions.DataSources.UserDataSources.Add("txtEmpID", BoDataType.dt_SHORT_TEXT, 50);
                //txtEmpID.DataBind.SetBound(true, "", "txtEmpID");

                //txtEmpName = frmElementTransactions.Items.Item("txtEmpName").Specific;
                //frmElementTransactions.DataSources.UserDataSources.Add("txtEmpName", BoDataType.dt_SHORT_TEXT, 100);
                //txtEmpName.DataBind.SetBound(true, "", "txtEmpName");

                //txtBSalary = frmElementTransactions.Items.Item("txtBSalary").Specific;
                //frmElementTransactions.DataSources.UserDataSources.Add("txtBSalary", BoDataType.dt_SUM);
                //txtBSalary.DataBind.SetBound(true, "", "txtBSalary");

                //txtGSalary = frmElementTransactions.Items.Item("txtGSalary").Specific;
                //frmElementTransactions.DataSources.UserDataSources.Add("txtGSalary", BoDataType.dt_SUM);
                //txtGSalary.DataBind.SetBound(true, "", "txtGSalary");

                //txtRef = frmElementTransactions.Items.Item("txtRef").Specific;
                //frmElementTransactions.DataSources.UserDataSources.Add("txtRef", BoDataType.dt_SHORT_TEXT, 250);
                //txtRef.DataBind.SetBound(true, "", "txtRef");

                this.fldElement = frmElementTransactions.Items.Item("fldElement").Specific;
                dtLoanAdv = frmElementTransactions.DataSources.DataTables.Item("dtLoanAdv");
                mtElements = frmElementTransactions.Items.Item("mtElements").Specific;
                mtLoanAdv = frmElementTransactions.Items.Item("mtLoanAdv").Specific;

                colPayElm = mtElements.Columns.Item("colPayElm");
                colPayDesc = mtElements.Columns.Item("colPayDesc");
                colElType = mtElements.Columns.Item("colElType");
                //colPeriod = mtElements.Columns.Item("colPeriod");
                colPayVal = mtElements.Columns.Item("colPayVal");
              

                colDocType = mtLoanAdv.Columns.Item("colDocType");
                colDocNum = mtLoanAdv.Columns.Item("colDocNum");
                colDocDate = mtLoanAdv.Columns.Item("colDocDate");
                colAmount = mtLoanAdv.Columns.Item("colAmount");
                colBal = mtLoanAdv.Columns.Item("colBal");
                colOTGNo = mtLoanAdv.Columns.Item("colOTGNo");

                colDocType.DataBind.Bind("dtLoanAdv", "DocType");
                colDocNum.DataBind.Bind("dtLoanAdv", "DocNum");
                colDocDate.DataBind.Bind("dtLoanAdv", "DocDate");
                colAmount.DataBind.Bind("dtLoanAdv", "Amount");
                colBal.DataBind.Bind("dtLoanAdv", "Bal");
                colOTGNo.DataBind.Bind("dtLoanAdv", "OTGNo");

                ////SAPbobsCOM.Recordset rsetPayMaster = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                ////string strQuery = @"SELECT LPAD(MONTH(""F_RefDate""),2,'0') || '-'|| YEAR(""F_RefDate"") AS PERIOD FROM OFPR 
                ////             WHERE ""F_RefDate"" >= ADD_MONTHS(NEXT_DAY(LAST_DAY(CURRENT_DATE)), -6) AND ""F_RefDate"" <= ADD_MONTHS(CURRENT_DATE, 1) ORDER BY PERIOD";
                ////rsetPayMaster.DoQuery(strQuery);
                ////for (int i = 0; i < rsetPayMaster.RecordCount; i++)
                ////{
                ////    colPeriod.ValidValues.Add(Convert.ToString(rsetPayMaster.Fields.Item("PERIOD").Value), Convert.ToString(rsetPayMaster.Fields.Item("PERIOD").Value));
                ////    rsetPayMaster.MoveNext();
                //}
                colElType.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                colElType.DisplayDesc = true;



                SetConditionForEmpCode();

                frmElementTransactions.PaneLevel = 1;
                this.fldElement.Select();
                frmElementTransactions.ActiveItem = "txtEmpID";               
                DefineModesForFields();
                LockField(false);
                InitForm();
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Load XML Method in Element Master Data Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }
        private void SetConditionForEmpCode()
        {
            try
            {

                txtEmpID.ChooseFromListUID = "CFL1";
                txtEmpID.ChooseFromListAlias = "Code";
                oCFL = frmElementTransactions.ChooseFromLists.Item("CFL1");
                SAPbouiCOM.Conditions oEmptyConds = null;
                oCFL.SetConditions(oEmptyConds);
                oConsF = oCFL.GetConditions();

                if (oConsF.Count == 0)
                {
                    SAPbobsCOM.Recordset rsetEmp = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    string strQuery = @"SELECT DISTINCT m.""Code"" FROM ""OHEM"" m
                                                            ORDER BY m.""Code""";
                    rsetEmp.DoQuery(strQuery);
                    int RC = rsetEmp.RecordCount;
                    if (RC > 0)
                    {
                        for (int i = 1; i <= RC; i++)
                        {
                            oConF = oConsF.Add();
                            oConF.Alias = "Code";
                            oConF.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                            oConF.CondVal = Convert.ToString(rsetEmp.Fields.Item("Code").Value);
                            if (i < RC)
                                oConF.Relationship = BoConditionRelationship.cr_OR;
                            rsetEmp.MoveNext();
                        }
                        oCFL.SetConditions(oConsF);
                    }
                    else
                    {
                        oConF = oConsF.Add();
                        oConF.Alias = "Code";
                        oConF.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oConF.CondVal = "0";
                        oCFL.SetConditions(oConsF);
                    }
                }


            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        public void InitForm()
        {
            try
            {
                frmElementTransactions.Freeze(true);
                frmElementTransactions.Freeze(false);
                frmElementTransactions.ActiveItem = "txtEmpID";
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmElementTransactions.Freeze(false);
            }           
        }
        private void LockField(bool flag)
        {
            try
            {
                this.txtDocEntry.Item.Enabled = flag;
                this.txtDocNum.Item.Enabled = flag;
                this.txtEmpName.Item.Enabled = flag;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        public void PopulateLoadAdvanceMatrix()
        {
            try
            {
                this.dtLoanAdv.Rows.Clear();
                SAPbobsCOM.Recordset rsetLoanAdv = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strQuery = @"SELECT 'Advance' AS ""DocType"",""DocNum"",""U_Date"",""U_AppAmt"",""U_BalAmt"",""U_OTGNO"" FROM ""@PADV"" WHERE ""U_EmpCode"" = '"+txtEmpID.Value+ @"' 
                                    UNION ALL
                                    SELECT 'Loan' AS ""DocType"",""DocNum"",""U_DocDate"",""U_AppAmt"",""U_BalAmt"",""U_ODocNum"" FROM ""@PLNR""  WHERE ""U_EmpCode"" = '" + txtEmpID.Value + @"'
                                    ORDER BY ""DocType"",""DocNum""";
                rsetLoanAdv.DoQuery(strQuery);
                if (rsetLoanAdv.RecordCount > 0)
                {
                    for (int i = 0; i < rsetLoanAdv.RecordCount; i++)
                    {
                        this.dtLoanAdv.Rows.Add(1);
                        this.dtLoanAdv.SetValue("DocType", i, Convert.ToString(rsetLoanAdv.Fields.Item("DocType").Value)); 
                        this.dtLoanAdv.SetValue("DocNum", i, Convert.ToString(rsetLoanAdv.Fields.Item("DocNum").Value));
                        this.dtLoanAdv.SetValue("DocDate", i, Convert.ToDateTime(rsetLoanAdv.Fields.Item("U_Date").Value).ToString("dd-MM-yyyy"));
                        this.dtLoanAdv.SetValue("Amount", i, Convert.ToString(rsetLoanAdv.Fields.Item("U_AppAmt").Value));
                        this.dtLoanAdv.SetValue("Bal", i, Convert.ToString(rsetLoanAdv.Fields.Item("U_BalAmt").Value));
                        this.dtLoanAdv.SetValue("OTGNo", i, Convert.ToString(rsetLoanAdv.Fields.Item("U_OTGNO").Value));
                        rsetLoanAdv.MoveNext();
                    }
                }
                mtLoanAdv.LoadFromDataSource();
                //fldElement.Select();
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Loan /Advance Matrix : " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmElementTransactions.Freeze(false);
            }
        }
        public void DefineModesForFields()
        {
            try
            {
                //  frmECatogory.Items.Item("t_code").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 1, SAPbouiCOM.BoModeVisualBehavior.mvb_True);
            }
            // frmPayElement.Items.Item("t_paycode").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)
            // frmPayElement.Items.Item("t_name").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 2, SAPbouiCOM.BoModeVisualBehavior.mvb_True)
            // frmPayElement.Items.Item("t_name").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)

            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("DefineModesForFields Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
            finally
            {
            }
        }
        private void ResetFormValues()
        {
            try
            {
                oDBDSHeader.SetValue("U_EmpCode", oDBDSHeader.Offset, "");
                oDBDSHeader.SetValue("U_EmpName", 0, "");
                oDBDSHeader.SetValue("U_BSalary", 0, "");
                oDBDSHeader.SetValue("U_GSalary", 0, "");
                oDBDSHeader.SetValue("DocEntry", oDBDSHeader.Offset, "");
                oDBDSHeader.SetValue("DocNum", oDBDSHeader.Offset, "");
                oDBDSHeader.SetValue("U_Reference", 0, "");
                this.dtSize = oDBDSDetail.Size;
                for (int a = 0; a < dtSize; a++)
                {
                    oDBDSDetail.RemoveRecord(0);
                }
                mtElements.LoadFromDataSource();
            }
            catch(Exception ex)
            {
                throw ex;
            }
        }
        private void PopulateEmployeeData(string EmpID)
        {
            try
            {
                SAPbobsCOM.Recordset rsetPayElement = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strQuery = @"SELECT ""salary"",""emplCost"" FROM OHEM WHERE ""Code"" = '" + EmpID + "'";
                rsetPayElement.DoQuery(strQuery);
                if (rsetPayElement.RecordCount > 0)
                {
                    oDBDSHeader.SetValue("U_BSalary", oDBDSHeader.Offset, Convert.ToString(rsetPayElement.Fields.Item("salary").Value));
                    oDBDSHeader.SetValue("U_GSalary", oDBDSHeader.Offset, Convert.ToString(rsetPayElement.Fields.Item("emplCost").Value));
                }
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

        public bool ValidateAll()
        {
            try
            {
                if (string.IsNullOrEmpty(this.txtEmpID.Value))
                {
                    EventHandler.oApplication.StatusBar.SetText("Employee Code Should Not be Left Empty", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                if (string.IsNullOrEmpty(this.txtEmpName.Value))
                {
                    EventHandler.oApplication.StatusBar.SetText("Employee Name Should Not be Left Empty", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                if (string.IsNullOrEmpty(this.txtYear.Value))
                {
                    EventHandler.oApplication.StatusBar.SetText("Year Not be Left Empty", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                if (string.IsNullOrEmpty(this.txtMonth.Value))
                {
                    EventHandler.oApplication.StatusBar.SetText("Month Not be Left Empty", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                SAPbobsCOM.Recordset rsetPayElement = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            
                string query = $@"SELECT ""DocNum"" from ""@PETR"" WHERE ""U_EmpCode""='{this.txtEmpID.Value}' and ""U_Year""='{this.txtYear.Value}' and ""U_Month""='{this.txtMonth.Value}'";
                rsetPayElement.DoQuery(query);
                if (rsetPayElement.RecordCount>0 )
                {
                    if (this.txtDocNum.Value!= Convert.ToString(rsetPayElement.Fields.Item(0).Value))
                    {
                        EventHandler.oApplication.StatusBar.SetText(
                        $"Elements have already been defined for Employee Code: {this.txtEmpID.Value} for the Year: {this.txtYear.Value} and Month: {this.txtMonth.Selected.Description} on Document Number: {rsetPayElement.Fields.Item(0).Value}.",
                        BoMessageTime.bmt_Medium,
                        SAPbouiCOM.BoStatusBarMessageType.smt_Error
                    );
                        return false;
                    }
                   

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
                                    val = System.Convert.ToString(oDataTable.GetValue("Code", 0));
                                    if (pVal.ItemUID == "txtEmpID")
                                    {
                                        oDBDSHeader.SetValue("U_EmpCode", oDBDSHeader.Offset, Convert.ToString(oDataTable.GetValue("Code", 0)));
                                        oDBDSHeader.SetValue("U_EmpName", 0, oDataTable.GetValue("firstName", 0) + " " + oDataTable.GetValue("lastName", 0));
                                        oDBDSHeader.SetValue("U_BSalary", 0, Convert.ToString(oDataTable.GetValue("salary", 0)));
                                        oDBDSHeader.SetValue("U_GSalary", 0, Convert.ToString(oDataTable.GetValue("emplCost", 0)));
                                        //oDBDSHeader.SetValue("DocEntry", oDBDSHeader.Offset, "0");
                                        //string BBranch = Convert.ToString(oDataTable.GetValue("U_Payroll", 0));


                                        SAPbobsCOM.Recordset rsetPayElement = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                        /*
                                        string strQuery = @"SELECT ""DocEntry"",""DocNum"",""U_EmpCode"",""U_Reference"" FROM ""@PETR"" WHERE ""U_EmpCode"" = '" + val + "'" ;
                                        rsetPayElement.DoQuery(strQuery);
                                        if(rsetPayElement.RecordCount > 0)
                                        {
                                            string DocEntry = Convert.ToString(rsetPayElement.Fields.Item("DocEntry").Value);
                                            string DocNum = Convert.ToString(rsetPayElement.Fields.Item("DocNum").Value);
                                            string EmpCode = Convert.ToString(rsetPayElement.Fields.Item("U_EmpCode").Value); 
                                            string Ref = Convert.ToString(rsetPayElement.Fields.Item("U_Reference").Value);

                                            oDBDSHeader.SetValue("DocEntry", oDBDSHeader.Offset, DocEntry);
                                            oDBDSHeader.SetValue("DocNum", oDBDSHeader.Offset, DocNum);
                                            oDBDSHeader.SetValue("U_EmpCode", oDBDSHeader.Offset, EmpCode);                                            
                                            oDBDSHeader.SetValue("U_Reference", 0, Ref);

                                            strQuery = @"SELECT ""U_PayElm"",""U_PayDesc"",""U_ElType"",""U_Period"",""U_PayValue"" 
                                                         FROM ""@PETR1"" WHERE ""DocEntry"" = '" + DocEntry + @"'
                                                         UNION ALL 
                                                         SELECT d.""U_Payelm"",d.""U_Desc"",d.""U_ElType"",'',IFNULL(d.""U_PayValue"",0) FROM ""@PPRM"" m INNER JOIN ""@PPRM1"" d
                                                         ON m.""Code"" = d.""Code"" WHERE ""U_Payelm"" IS NOT NULL AND d.""U_ElType"" = 'N' AND m.""Code"" = '" + BBranch + @"'
                                                         AND d.""U_Payelm"" NOT IN (SELECT ""U_PayElm""
                                                         FROM ""@PETR1"" WHERE ""DocEntry"" = '" + DocEntry + @"') ";
                                            rsetPayElement.DoQuery(strQuery);
                                            int aa = oDBDSDetail.Size;
                                            for(int a = 0; a < aa;a++)
                                            {
                                                oDBDSDetail.RemoveRecord(0);
                                            }
                                            for (int i = 0; i < rsetPayElement.RecordCount; i++)
                                            {
                                                oDBDSDetail.InsertRecord(i);
                                                oDBDSDetail.SetValue("U_Payelm", i, rsetPayElement.Fields.Item("U_PayElm").Value);
                                                oDBDSDetail.SetValue("U_PayDesc", i, rsetPayElement.Fields.Item("U_PayDesc").Value);
                                                oDBDSDetail.SetValue("U_ElType", i, rsetPayElement.Fields.Item("U_ElType").Value);
                                                oDBDSDetail.SetValue("U_Period", i, rsetPayElement.Fields.Item("U_Period").Value);
                                                oDBDSDetail.SetValue("U_PayValue", i, rsetPayElement.Fields.Item("U_PayValue").Value);
                                                
                                                rsetPayElement.MoveNext();
                                            }
                                            mtElements.LoadFromDataSource();
                                            frmElementTransactions.Mode = BoFormMode.fm_UPDATE_MODE;
                                        }    
                                        */                                    
                                        //else
                                        {
                                            rsetPayElement = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                            string strQuery = @"SELECT m.""Code"",d.""U_Payelm"",d.""U_Desc"",d.""U_ElType"",d.""U_PayValue"" FROM ""@PPRM"" m INNER JOIN ""@PPRM1"" d
                                                         ON m.""Code"" = d.""Code"" WHERE ""U_Payelm"" IS NOT NULL ";
                                            rsetPayElement.DoQuery(strQuery);
                                            int aa = oDBDSDetail.Size;
                                            for (int a = 0; a < aa; a++)
                                            {
                                                oDBDSDetail.RemoveRecord(0);
                                            }
                                            for (int i = 0; i < rsetPayElement.RecordCount; i++)
                                            {
                                                oDBDSDetail.InsertRecord(i);
                                                oDBDSDetail.SetValue("U_PayElm", i, rsetPayElement.Fields.Item("U_Payelm").Value);
                                                oDBDSDetail.SetValue("U_PayDesc", i, rsetPayElement.Fields.Item("U_Desc").Value);
                                                oDBDSDetail.SetValue("U_ElType", i, rsetPayElement.Fields.Item("U_ElType").Value);
                                                oDBDSDetail.SetValue("U_PayValue", i, rsetPayElement.Fields.Item("U_PayValue").Value);
                                                rsetPayElement.MoveNext();
                                            }
                                            mtElements.LoadFromDataSource();                                            
                                        }
                                        //PopulateLoadAdvanceMatrix();                                     
                                    }
                                }
                            }
                            break;
                        }
                    case SAPbouiCOM.BoEventTypes.et_CLICK:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "1":
                                        {
                                            if (frmElementTransactions.Mode == BoFormMode.fm_ADD_MODE || frmElementTransactions.Mode == BoFormMode.fm_UPDATE_MODE)
                                            {
                                                /*
                                                SAPbobsCOM.GeneralService oGeneralService = null;
                                                SAPbobsCOM.GeneralData oGeneralData = null;
                                                SAPbobsCOM.GeneralDataCollection oSons = null;
                                                SAPbobsCOM.GeneralData oSon = null;
                                                SAPbobsCOM.CompanyService sCmp = null;
                                                sCmp = GlobalVariables.oCompany.GetCompanyService();
                                                oGeneralService = sCmp.GetGeneralService("PETR");
                                                oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                                                if (Convert.ToString(oDBDSHeader.GetValue("DocEntry", 0)) != "0")
                                                {
                                                    oGeneralParams = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                                                    oGeneralParams.SetProperty("DocEntry", Convert.ToString(oDBDSHeader.GetValue("DocEntry", 0)));
                                                    oGeneralData = oGeneralService.GetByParams(oGeneralParams);
                                                    oGeneralService.Delete(oGeneralParams);
                                                }
                                                sCmp = GlobalVariables.oCompany.GetCompanyService();
                                                oGeneralService = sCmp.GetGeneralService("PETR");
                                                oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);

                                                string RefNo = txtRef.Value;
                                                string BSalary = oDBDSHeader.GetValue("U_BSalary", 0);
                                                string GSalary = oDBDSHeader.GetValue("U_GSalary", 0);
                                                oGeneralData.SetProperty("U_EmpCode", oDBDSHeader.GetValue("U_EmpCode", 0));
                                                oGeneralData.SetProperty("U_EmpName", oDBDSHeader.GetValue("U_EmpName", 0));
                                                oGeneralData.SetProperty("U_Reference", RefNo);
                                                oGeneralData.SetProperty("U_BSalary", BSalary);
                                                oGeneralData.SetProperty("U_GSalary", GSalary);
                                                oSons = oGeneralData.Child("PETR1");
                                                for (int i = 1; i <= mtElements.RowCount; i++)
                                                {
                                                    if (!string.IsNullOrEmpty(Convert.ToString((mtElements.Columns.Item(colPayElm.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value)))
                                                    {
                                                        oSon = oSons.Add();
                                                        string PayElm = Convert.ToString((mtElements.Columns.Item(colPayElm.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                        string PayDesc = Convert.ToString((mtElements.Columns.Item(colPayDesc.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                        string ElType = (mtElements.Columns.Item(colElType.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.ComboBox).Value;
                                                        string Period = (mtElements.Columns.Item(colPeriod.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.ComboBox).Value;
                                                        string PayValue = Convert.ToString((mtElements.Columns.Item(colPayVal.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value);
                                                        oSon.SetProperty("U_PayElm", PayElm);
                                                        oSon.SetProperty("U_PayDesc", PayDesc);
                                                        oSon.SetProperty("U_ElType", ElType);
                                                        oSon.SetProperty("U_Period", Period);
                                                        oSon.SetProperty("U_PayValue", PayValue);
                                                    }
                                                }
                                                oGeneralService.Add(oGeneralData);
                                                System.Media.SystemSounds.Asterisk.Play();
                                                BubbleEvent = false;
                                                ResetFormValues();
                                                */
                                                if (ValidateAll() == false)
                                                {
                                                    System.Media.SystemSounds.Asterisk.Play();
                                                    BubbleEvent = false;
                                                    return;
                                                    Environment.Exit(0);
                                                }
                                                else
                                                {

                                                }
                                            }
                                            //else if (frmElementTransactions.Mode == BoFormMode.fm_FIND_MODE)
                                            //{

                                            //}
                                            break;
                                        }
                                    //case "2":
                                    //    {
                                    //        ResetFormValues();                                            
                                    //        System.Media.SystemSounds.Asterisk.Play();
                                    //        BubbleEvent = false;
                                    //        frmElementTransactions.ActiveItem = "txtEmpID";
                                    //        return;
                                    //        Environment.Exit(0);
                                    //        break;
                                    //    }
                                }
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                            

                            break;
                        }   //case SAPbouiCOM.BoEventTypes.et_CLICK:
                    case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                        {
                            if (pVal.ItemUID == "lkEmpCode" && pVal.BeforeAction == true)
                            {
                                frmElementTransactions.Freeze(true);
                                SAPbobsCOM.Recordset rsetEmp = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                string strQuery = @"SELECT ""empID"" FROM OHEM WHERE ""Code"" = '" + oDBDSHeader.GetValue("U_EmpCode", 0) + "'";
                                rsetEmp.DoQuery(strQuery);
                             
                                if (rsetEmp.RecordCount > 0)
                                {
                                    this.strEmpId = Convert.ToString(rsetEmp.Fields.Item("empID").Value);
                                    EventHandler.oApplication.OpenForm(SAPbouiCOM.BoFormObjectEnum.fo_Employee, "", strEmpId.ToString());
                                }
                                frmElementTransactions.Freeze(false);

                            }

                            break;
                        } 

                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Item Event Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                                frmElementTransactions.Freeze(false);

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
                                    /*
                                    if (ValidateAll() == false)
                                    {
                                        System.Media.SystemSounds.Asterisk.Play();
                                        BubbleEvent = false;
                                        return;
                                    }
                                    */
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
                            try
                            {
                                if (BusinessObjectInfo.BeforeAction == false & BusinessObjectInfo.ActionSuccess == true)
                                {
                                    LockField(false);
                                    PopulateLoadAdvanceMatrix();
                                    // RemoveMenuDisable()

                                    // SAPbouiCOM.ComboBox oCmbSerial = frmPayMaster.Items.Item("c_type").Specific;
                                    // SAPbouiCOM.ComboBox c_paidcat = frmPayMaster.Items.Item("c_paidcat").Specific;

                                    // oGFun.SetComboBoxValueRefresh(frmPayElement.Items.Item("c_payeleme").Specific, "EXEC [@INDSPL_PAYELEMENT_AdditionDedution] '" & oCmbSerial.Selected.Value & "','" & c_paidcat.Selected.Value & "'")

                                }
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Form Data Load Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                            break;
                        }
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Form Data Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }

        }
        public void MenuEvent(ref SAPbouiCOM.MenuEvent pVal, ref bool BubbleEvent)
        {
            try
            {
                switch (pVal.MenuUID)
                {
                    case "1281":
                        {
                            //BubbleEvent = false;
                            LockField(true);
                            this.txtDocEntry.Active = true;
                            break;
                        }

                    //case "1281":
                    //{
                    //        oDBDSHeader.SetValue("c_paidcat", 0, "");
                    //        oDBDSHeader.SetValue("c_type", 0, "");
                    //        break;
                    //    }

                    case "1282":
                        {
                            //BubbleEvent = false;
                            LockField(false);
                            break;
                        }
                    case "1288":
                        {
                            //BubbleEvent = false;
                            //PopulateEmployeeData(this.txtEmpID.Value);
                            //PopulateLoadAdvanceMatrix();
                            break;
                        }
                    case "1289":
                        {
                            //BubbleEvent = false;
                            //PopulateEmployeeData(this.txtEmpID.Value);
                            //PopulateLoadAdvanceMatrix();
                            break;
                        }
                    case "1290":
                        {
                            //BubbleEvent = false;
                            //PopulateEmployeeData(this.txtEmpID.Value);
                            //PopulateLoadAdvanceMatrix();
                            break;
                        }
                    case "1291":
                        {
                            //BubbleEvent = false;
                            //PopulateEmployeeData(this.txtEmpID.Value);
                            //PopulateLoadAdvanceMatrix();
                            break;
                        }
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Menu Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        public void RightClickEvent(ref SAPbouiCOM.ContextMenuInfo EventInfo, ref bool BubbleEvent)
        {
            try
            {
                switch (EventInfo.EventType)
                {
                    case SAPbouiCOM.BoEventTypes.et_RIGHT_CLICK:
                        {
                            if (frmElementTransactions.Mode != SAPbouiCOM.BoFormMode.fm_FIND_MODE & EventInfo.BeforeAction == true)
                            {
                            }

                            break;
                        }
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Right Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }
    }
}

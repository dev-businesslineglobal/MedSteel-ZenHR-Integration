using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Net.Mail;
using System.Windows.Forms;
using System.IO;
using Payroll.Application_Layer.Masters;
using Payroll.Models;
using SAPbouiCOM;
using System.Drawing;
using System.Reflection;
using Payroll.Application_Layer.Transactions;
using System.CodeDom;
using Microsoft.Office.Interop.Excel;


namespace Payroll
{

   public class UploadData
    {
        SAPbouiCOM.Form frmUpload;        
        SAPbouiCOM.DBDataSource oDBDSHeader, oDBDSDetail;
        private System.Data.DataTable sdtOffDays, dtDistribution, dtDistributionProcess, dtElemetns, dtElementsDefination, dtEmployees, dtELTransaction, dtAdvance, dtLoan, dtWOPLeave, dtLeaveEncash, dtNegEmployees, dtDeductionAdjustment;
        private SAPbouiCOM.DataTable dtNotProc, dtProc;

        SAPbouiCOM.ComboBox cmbYear, cmbMonth;
        private SAPbouiCOM.Column colSRNo, colSelect, colEmpCode, colEmpName, colBSalary, colGSalary, colAdd, colDed, colCont, colOTime, colTax, colNetPay, colBal;

        SAPbouiCOM.Matrix mtNotProc;
        SAPbouiCOM.StaticText oStatic;
        DateTime validity;
        string query="", accessToken="";
        SAPbobsCOM.Recordset oRecordSet;
       static List<SalaryEmployeeData> employeeSalaries;

        int row = 0;

        static string branch = string.Empty;
        static string userName = string.Empty;
        static string password = string.Empty;
        static string serviceLayerUrl = string.Empty;
        static string zenHrUrl = string.Empty;
        
        public void LoadUploadData()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmUpload, GlobalVariables.uploaddataID, GlobalVariables.uploaddataXML);
                frmUpload = EventHandler.oApplication.Forms.Item(GlobalVariables.uploaddataID);
                //oDBDSHeader = frmUpload.DataSources.DBDataSources.Item("@OUPL");
                //oDBDSDetail = frmUpload.DataSources.DBDataSources.Item("@UPL1");
                mtNotProc = frmUpload.Items.Item("mtNotProc").Specific;
                cmbYear = frmUpload.Items.Item("cmbYear").Specific;
                cmbMonth = frmUpload.Items.Item("cmbMonth").Specific;
                oStatic = frmUpload.Items.Item("static").Specific;
                dtNotProc = frmUpload.DataSources.DataTables.Item("dtNotProc");
                colSRNo = mtNotProc.Columns.Item("colSRNo");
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
                colSRNo.DataBind.Bind("dtNotProc", "SRNo");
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
                colEmpCode.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colBSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colGSalary.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colAdd.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colDed.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colCont.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colOTime.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colTax.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                colNetPay.ColumnSetting.SumType = BoColumnSumType.bst_Manual;
                GlobalVariables.oGFun.LoadComboBox(cmbYear, @"SELECT TO_VARCHAR(YEAR(CURRENT_DATE) - n) AS ""Code"", TO_VARCHAR(YEAR(CURRENT_DATE) - n) AS ""Name"" FROM (SELECT 0 AS n FROM DUMMY UNION ALL SELECT 1 FROM DUMMY UNION ALL SELECT 2 FROM DUMMY UNION ALL SELECT 3 FROM DUMMY UNION ALL SELECT 4 FROM DUMMY) AS years ORDER BY ""Name"" DESC");
                GlobalVariables.oGFun.LoadComboBox(cmbMonth, @"SELECT TO_VARCHAR(n) AS ""Code"", TO_VARCHAR(TO_DATE('2024-' || n || '-01'), 'Month') AS ""Name"" FROM (SELECT 1 AS n FROM DUMMY UNION ALL SELECT 2 FROM DUMMY UNION ALL SELECT 3 FROM DUMMY UNION ALL SELECT 4 FROM DUMMY UNION ALL SELECT 5 FROM DUMMY UNION ALL SELECT 6 FROM DUMMY UNION ALL SELECT 7 FROM DUMMY UNION ALL SELECT 8 FROM DUMMY UNION ALL SELECT 9 FROM DUMMY UNION ALL SELECT 10 FROM DUMMY UNION ALL SELECT 11 FROM DUMMY UNION ALL SELECT 12 FROM DUMMY) AS months ORDER BY n");

                DefineModesForFields();
                InitForm();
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
                frmUpload.Freeze(true);
                query = @"Select ""U_SURL"",""U_Username"", ""U_Password"", ""U_Branch"" from ""@BLC_OCONF"" WHERE ""Code""='ZH'";
                oRecordSet = GlobalVariables.oGFun.DoQuery(query);
                if(oRecordSet.RecordCount>0)
                {
                    serviceLayerUrl = oRecordSet.Fields.Item("U_SURL").Value;
                    branch = oRecordSet.Fields.Item("U_Branch").Value;
                    userName = oRecordSet.Fields.Item("U_Username").Value;
                    password = oRecordSet.Fields.Item("U_Password").Value;
                }
              



                frmUpload.Freeze(false);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmUpload.Freeze(false);
            }
            finally
            {
            }
        }

        public void DefineModesForFields()
        {
            try
            {
                frmUpload.Items.Item("cmbYear").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 1, SAPbouiCOM.BoModeVisualBehavior.mvb_False);
                frmUpload.Items.Item("cmbMonth").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 1, SAPbouiCOM.BoModeVisualBehavior.mvb_False);
            

            }
          

            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("DefineModesForFields Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        public bool ValidateAll()
        {
            bool ValidateAllRet = false;
            try
            {
                if (frmUpload.Items.Item("cmbYear").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Please Select Year....", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    cmbYear.Item.Click();
                    return ValidateAllRet;
                }
                if (frmUpload.Items.Item("cmbMonth").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Please Select Month....", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    cmbMonth.Item.Click();
                    return ValidateAllRet;
                }
                if(frmUpload.Mode==BoFormMode.fm_ADD_MODE)
                {
                    query = $@"SELECT ""DocEntry"" from ""@OUPL"" WHERE ""U_Year""='{this.cmbYear.Selected.Value}' and ""U_Month""='{this.cmbMonth.Selected.Value}'";
                    oRecordSet = GlobalVariables.oGFun.DoQuery(query);
                    if(oRecordSet.RecordCount>0)
                    {
                        EventHandler.oApplication.StatusBar.SetText($@"Data Already Exist on DocEntry:{oRecordSet.Fields.Item(0).Value} ", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                        return ValidateAllRet;

                    }

                }

                ValidateAllRet = true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Validate Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                ValidateAllRet = false;
            }
            return ValidateAllRet;
        }
        public bool ValidateSearch()
        {
            bool ValidateAllRet = false;
            try
            {
                if (frmUpload.Items.Item("cmbYear").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Please Select Year....", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    cmbYear.Item.Click();
                    return ValidateAllRet;
                }
                if (frmUpload.Items.Item("cmbMonth").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Please Select Month....", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    cmbMonth.Item.Click();
                    return ValidateAllRet;
                }
              

                ValidateAllRet = true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Validate Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                ValidateAllRet = false;
            }
            return ValidateAllRet;
        }
        public void ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, ref bool BubbleEvent)
        {
            try
            {
                switch (pVal.EventType)
                {
                    case SAPbouiCOM.BoEventTypes.et_DOUBLE_CLICK:
                        {
                            SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                            if (pVal.ItemUID == "mtNotProc" && pVal.Row > 0 && pVal.ColUID == colEmpCode.UniqueID)
                            {
                                System.Data.DataRow dr;
                                GlobalVariables.oSalaryBR.sEmpCode = Convert.ToString((mtNotProc.Columns.Item(colEmpCode.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                GlobalVariables.oSalaryBR.sEmpName = Convert.ToString((mtNotProc.Columns.Item(colEmpName.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value);
                                GlobalVariables.oSalaryBR.globaldata = employeeSalaries
                                    .Where(a => a.employeeCode == GlobalVariables.oSalaryBR.sEmpCode)
                                    .FirstOrDefault();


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
                    case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                        try
                        {
                            switch (pVal.ItemUID)
                            {
                                case "btnSearch":
                                    if(pVal.BeforeAction==false)
                                    {
                                        GetRefreshAccessToken(out accessToken);
                                        if(accessToken!=null)
                                        {
                                            GetUploadData();

                                        }
                                    }
                                    break;
                            }
                            }
                        catch (Exception ex)
                        {

                            EventHandler.oApplication.StatusBar.SetText("Item Pressed Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        }
                        break;
                    case SAPbouiCOM.BoEventTypes.et_CLICK:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "1":
                                        if (frmUpload.Mode == BoFormMode.fm_ADD_MODE && pVal.BeforeAction == true)
                                        {
                                            int response = EventHandler.oApplication.MessageBox(
                                                "Are you sure you want to add salary data? Continue?\n\n" +
                                                "If you have made changes in the portals, you must sync employee data before processing.\n\n",
                                                1, "Ok", "Cancel");

                                            if (response == 1)
                                            {
                                                if (ValidateAll())
                                                {
                                                    SAPbobsCOM.GeneralService oGeneralService = null;
                                                    SAPbobsCOM.GeneralData oGeneralData = null;
                                                    SAPbobsCOM.GeneralDataCollection oSons = null;
                                                    SAPbobsCOM.GeneralData oSon = null;
                                                    SAPbobsCOM.CompanyService sCmp = null;

                                                    try
                                                    {
                                                        GlobalVariables.oCompany.StartTransaction();

                                                        sCmp = GlobalVariables.oCompany.GetCompanyService();
                                                        oGeneralService = sCmp.GetGeneralService("UT_OUPL");
                                                        oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(
                                                            SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);

                                                        oGeneralData.SetProperty("U_Year", this.cmbYear.Value);
                                                        oGeneralData.SetProperty("U_Month", this.cmbMonth.Value);

                                                        oSons = oGeneralData.Child("UPL1");

                                                        if (employeeSalaries != null && employeeSalaries.Count > 0)
                                                        {
                                                            int totalCount = employeeSalaries.Count;
                                                            int current = 0;

                                                            oStatic.Caption = $"Initializing upload for {totalCount} employees...";
                                                            EventHandler.oApplication.StatusBar.SetText("Starting salary data upload...",
                                                                SAPbouiCOM.BoMessageTime.bmt_Short,
                                                                SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                                            EventHandler.oApplication.Forms.ActiveForm.Freeze(true);

                                                            foreach (var emp in employeeSalaries)
                                                            {
                                                                current++;
                                                                oStatic.Caption = $"Processing employee {current} of {totalCount}: {emp.employeeName}";

                                                                EventHandler.oApplication.Forms.ActiveForm.Update();

                                                                foreach (var item in emp.breakDownList)
                                                                {
                                                                    if(item.amount>0)
                                                                    {
                                                                        oSon = oSons.Add();
                                                                        oSon.SetProperty("U_EmpCode", emp.employeeCode);
                                                                        oSon.SetProperty("U_BAmount", emp.basicSalary);
                                                                        oSon.SetProperty("U_Add", emp.totalAddition);
                                                                        oSon.SetProperty("U_Ded", emp.totalDeduction);
                                                                        oSon.SetProperty("U_Con", emp.totalContributions);
                                                                        oSon.SetProperty("U_Tax", emp.totalTax);
                                                                        oSon.SetProperty("U_Net", emp.netSalary);
                                                                        oSon.SetProperty("U_Overtime", emp.totalOvertime);

                                                                        switch (item.transaction_type)
                                                                        {
                                                                            case "incomes":
                                                                                oSon.SetProperty("U_ElCode", item.elementCode.ToString());
                                                                                oSon.SetProperty("U_ElName", item.elementName.ToString());
                                                                                oSon.SetProperty("U_Transaction_Type", item.transaction_type.ToString());
                                                                                oSon.SetProperty("U_Type", item.type.ToString());
                                                                                oSon.SetProperty("U_ElGroup", "A");
                                                                                oSon.SetProperty("U_Amount", item.amount);
                                                                                break;

                                                                            case "deductions":
                                                                                oSon.SetProperty("U_ElCode", item.elementCode.ToString());
                                                                                oSon.SetProperty("U_ElName", item.elementName.ToString());
                                                                                oSon.SetProperty("U_Transaction_Type", item.transaction_type.ToString());
                                                                                oSon.SetProperty("U_Type", item.type.ToString());
                                                                                oSon.SetProperty("U_ElGroup", "D");
                                                                                oSon.SetProperty("U_Amount", item.amount);
                                                                                break;

                                                                            case "company_contributions":
                                                                                oSon.SetProperty("U_ElCode", item.elementCode.ToString());
                                                                                oSon.SetProperty("U_ElName", item.elementName.ToString());
                                                                                oSon.SetProperty("U_Transaction_Type", item.transaction_type.ToString());
                                                                                oSon.SetProperty("U_Type", item.type.ToString());
                                                                                oSon.SetProperty("U_ElGroup", "S");
                                                                                oSon.SetProperty("U_Amount", item.amount);
                                                                                break;
                                                                            case "Tax":
                                                                                oSon.SetProperty("U_ElCode", item.elementCode.ToString());
                                                                                oSon.SetProperty("U_ElName", item.elementName.ToString());
                                                                                oSon.SetProperty("U_Transaction_Type", item.transaction_type.ToString());
                                                                                oSon.SetProperty("U_Type", item.type.ToString());
                                                                                oSon.SetProperty("U_ElGroup", "T");
                                                                                oSon.SetProperty("U_Amount", item.amount);
                                                                                break;
                                                                            case "Overtime":
                                                                                oSon.SetProperty("U_ElCode", item.elementCode.ToString());
                                                                                oSon.SetProperty("U_ElName", item.elementName.ToString());
                                                                                oSon.SetProperty("U_Transaction_Type", item.transaction_type.ToString());
                                                                                oSon.SetProperty("U_Type", item.type.ToString());
                                                                                oSon.SetProperty("U_ElGroup", "O");
                                                                                oSon.SetProperty("U_Amount", item.amount);
                                                                                break;

                                                                            default:
                                                                                // Unknown transaction type
                                                                                break;
                                                                        }
                                                                    }
                                                              
                                                                }

                                                                foreach (var item in emp.absenceDetails)
                                                                {
                                                                    oSon = oSons.Add();
                                                                    oSon.SetProperty("U_EmpCode", emp.employeeCode);
                                                                    oSon.SetProperty("U_BAmount", emp.basicSalary);
                                                                    oSon.SetProperty("U_Add", emp.totalAddition);
                                                                    oSon.SetProperty("U_Ded", emp.totalDeduction);
                                                                    oSon.SetProperty("U_Con", emp.totalContributions);
                                                                    oSon.SetProperty("U_Tax", emp.totalTax);
                                                                    oSon.SetProperty("U_Net", emp.netSalary);
                                                                    oSon.SetProperty("U_ElCode", item.id.ToString());
                                                                    oSon.SetProperty("U_ElName", item.type.ToString());
                                                                    oSon.SetProperty("U_Transaction_Type", "deductions");
                                                                    oSon.SetProperty("U_Type", item.type.ToString());
                                                                    oSon.SetProperty("U_ElGroup", "D");
                                                                    oSon.SetProperty("U_Amount", item.amount);
                                                                }
                                                            }
                                                        }

                                                        oGeneralService.Add(oGeneralData);
                                                        GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);

                                                        System.Media.SystemSounds.Asterisk.Play();
                                                        oStatic.Caption = "Salary data upload completed successfully.";
                                                        EventHandler.oApplication.StatusBar.SetText("Salary data added successfully.",
                                                            SAPbouiCOM.BoMessageTime.bmt_Short,
                                                            SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                                                        frmUpload.Mode = BoFormMode.fm_ADD_MODE;
                                                        BubbleEvent = false;
                                                    }
                                                    catch (Exception ex)
                                                    {
                                                        if (GlobalVariables.oCompany.InTransaction)
                                                            GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);

                                                        oStatic.Caption = "Error occurred while uploading salary data.";
                                                        EventHandler.oApplication.StatusBar.SetText("Error adding salary data: " + ex.Message,
                                                            SAPbouiCOM.BoMessageTime.bmt_Short,
                                                            SAPbouiCOM.BoStatusBarMessageType.smt_Error);

                                                        BubbleEvent = false;
                                                    }
                                                    finally
                                                    {
                                                        try
                                                        {
                                                            EventHandler.oApplication.Forms.ActiveForm.Freeze(false);
                                                        }
                                                        catch { }
                                                    }
                                                }
                                                else
                                                {
                                                    System.Media.SystemSounds.Asterisk.Play();
                                                    oStatic.Caption = "Validation failed. Please check required fields.";
                                                    EventHandler.oApplication.StatusBar.SetText("Validation failed. Please check required fields.",
                                                        SAPbouiCOM.BoMessageTime.bmt_Short,
                                                        SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                                    BubbleEvent = false;
                                                }
                                            }
                                        }
                                        break;

                                }
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                            break;
                        }

                  

              
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Item Event Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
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
                            finally
                            {
                            }

                            break;
                        }

                    case SAPbouiCOM.BoEventTypes.et_FORM_DATA_LOAD:
                        {
                            try
                            {
                                if (BusinessObjectInfo.BeforeAction == false & BusinessObjectInfo.ActionSuccess == true)
                                {
                                    // RemoveMenuDisable()

                                   // SAPbouiCOM.ComboBox oCmbSerial = frmUpload.Items.Item("c_type").Specific;
                                   // SAPbouiCOM.ComboBox c_paidcat = frmUpload.Items.Item("c_paidcat").Specific;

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
                            frmUpload.ActiveItem = "t_code";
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
                            //InitForm();
                            break;
                        }
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Menu Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        private string GetAccessTokenRefresh(string Url, string clientId, string clientSecret, string refreshToken,string Code,string RedirectUrl)
        {
            var token = OAuthHelper.RefreshAccessTokenAsync(Url, clientId, clientSecret, refreshToken, Code, RedirectUrl).GetAwaiter().GetResult();
            if (token.access_token != null)
            {
                string query = $@"UPDATE ""@BLC_OCONF"" SET ""U_Access""='{token.access_token}',""U_Refresh""='{token.refresh_token}',""U_Validity""='{DateTime.Now.AddSeconds(token.expires_in)}' WHERE ""Code""='ZH'";
                GlobalVariables.oGFun.DoQuery(query);
            }


            return token.access_token;
        }

        private void GetRefreshAccessToken(out string refreshToken)
        {
            refreshToken = string.Empty;

            string query = @"SELECT ""U_URL"", ""U_Access"", ""U_Validity"", ""U_Refresh"", ""U_ID"", ""U_Secret"", ""U_Code"", ""U_Redirect"" 
                     FROM ""@BLC_OCONF"" 
                     WHERE ""Code"" = 'ZH'";

            SAPbobsCOM.Recordset oRecordSet = GlobalVariables.oGFun.DoQuery(query);

            if (oRecordSet != null && oRecordSet.RecordCount > 0)
            {
                oRecordSet.MoveFirst();

                DateTime validity = Convert.ToDateTime(oRecordSet.Fields.Item("U_Validity").Value);

                if (validity >= DateTime.Now.AddMinutes(-2))
                {
                    // Token still valid
                    refreshToken = oRecordSet.Fields.Item("U_Access").Value.ToString();
                }
                else
                {
                    // Token expired → refresh it
                    refreshToken = GetAccessTokenRefresh(
                        oRecordSet.Fields.Item("U_URL").Value.ToString(),
                        oRecordSet.Fields.Item("U_ID").Value.ToString(),
                        oRecordSet.Fields.Item("U_Secret").Value.ToString(),
                        oRecordSet.Fields.Item("U_Refresh").Value.ToString(),
                        oRecordSet.Fields.Item("U_Code").Value.ToString(),
                        oRecordSet.Fields.Item("U_Redirect").Value.ToString()
                    );
                }
            }
            else
            {
                throw new Exception("No record found for configuration 'ZH' in @BLC_OCONF table.");
            }
        }


        public void GetUploadData()
        {
            try
            {
                string salariesUrl = $"{URLS.branchUrl}/{branch}/salaries?limit=1000&include[]=salary.employee&include[]=salary.financial_data&include[]=salary.professional_data&filter[year][]={this.cmbYear.Selected.Value}&filter[month][]={this.cmbMonth.Selected.Value}";
    
                GlobalFunctions oFGN = new GlobalFunctions();
                ProcessPayrollData(salariesUrl, oFGN);
                SyncEmplyess();
            }
            catch (Exception ex)
            {
                ex.StackTrace.ToString();
                EventHandler.oApplication.StatusBar.SetText(ex.Message.ToString(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                EventHandler.oApplication.StatusBar.SetText("Process completed successfully.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

            }
        }

        public void ProcessPayrollData(string salariesUrl, GlobalFunctions oFGN)
        {
            try
            {
                oStatic.Caption = "Initializing payroll data...";
                dtNotProc.Rows.Clear();
                mtNotProc.Clear();
                employeeSalaries = new List<SalaryEmployeeData>();
                employeeSalaries.Clear();

                List<PayrollData> payrollDataList = new List<PayrollData>();
                List<ProcessedJEData> ProcessedJEData = new List<ProcessedJEData>();
                SAPbobsCOM.Recordset rsetProcessedQuery = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                oStatic.Caption = "Fetching salary data from API...";
                var Salaries = OAuthHelper.GetData<BranchSalary>(salariesUrl, accessToken);

                if (Salaries != null && Salaries.data != null && Salaries.data.Length > 0)
                {
                    oStatic.Caption = "Filtering valid salary records...";
                    var filteredSalary = Salaries.data
                        .Where(a => a.professional_datum.segment.name == "Included" && a.total_salary.amount > 0)
                        .ToList();

                    int totalRecords = filteredSalary.Count;
                    int row = 1;

                    oStatic.Caption = "Processing salary data for employees...";

                    foreach (var item in filteredSalary)
                    {
                        oStatic.Caption = "Processing employee " + row + " of " + totalRecords + ": " + item.employee.user.short_name.en;

                        List<BreakDown> breakDownList = new List<BreakDown>();
                        List<Absence> absenceList = new List<Absence>();

                        SalaryEmployeeData salaryData = new SalaryEmployeeData();
                        salaryData.employeeCode = item.employee.employment_number;
                        salaryData.employeeName = item.employee.user.short_name.en;
                        salaryData.position = item.professional_datum.position.name;
                        salaryData.department = item.professional_datum.department.name;
                        salaryData.workedDays = item.days_worked;
                        salaryData.absenceDays = item.absence;
                        salaryData.basicSalary = item.basic_salary.amount;
                        salaryData.netSalary = item.total_salary.amount;

                        // === Salary Breakdown ===
                        foreach (var _salary in item.salary_transactions)
                        {
                            string transaction_type = string.Empty;
                            switch (_salary.reference_object.type)
                            {
                                case "SocialSecurity":
                                    transaction_type = "SocialSecurity";
                                    break;
                                case "Tax":
                                    transaction_type = "Tax";
                                    break; 
                                case "OvertimeType":
                                    transaction_type = "Overtime";
                                    break;
                                default:
                                    transaction_type = _salary.transaction_type;
                                    break;
                            }

                            BreakDown breakDown = new BreakDown();
                            breakDown.elementCode = _salary.reference_object.id;
                            breakDown.elementName = _salary.reference_object.name.en;
                            breakDown.type = _salary.reference_object.type;
                            breakDown.transaction_type = transaction_type;
                            breakDown.amount = (float)_salary.amount.fils;
                            breakDown.absence = (float)_salary.absence_amount.fils;

                            breakDownList.Add(breakDown);
                        }

                        // === Absence Details ===
                        foreach (var _absence in item.absence_details)
                        {
                            Absence details = new Absence();
                            details.id = _absence.id;
                            details.type = _absence.absence_type;
                            details.amount = _absence.amount;
                            details.currency = _absence.amount_currency;
                            details.exchange_amount = _absence.exchange_amount;

                            absenceList.Add(details);
                        }

                        salaryData.breakDownList = breakDownList;
                        salaryData.absenceDetails = absenceList;

                        salaryData.totalAddition = breakDownList
                            .Where(x => x.transaction_type.Equals("incomes", StringComparison.OrdinalIgnoreCase))
                            .Sum(x => (float)x.amount);

                        salaryData.totalDeduction = breakDownList
                            .Where(x => x.transaction_type.Equals("deductions", StringComparison.OrdinalIgnoreCase))
                            .Sum(x => (float)x.amount) + absenceList.Sum(a => a.amount);

                        salaryData.totalContributions = breakDownList
                            .Where(x => x.type.Equals("CompanySocialSecurity", StringComparison.OrdinalIgnoreCase))
                            .Sum(x => (float)x.amount);

                        salaryData.totalTax = breakDownList
                            .Where(x => x.transaction_type.Equals("Tax", StringComparison.OrdinalIgnoreCase))
                            .Sum(x => (float)x.amount); 
                        salaryData.totalOvertime = breakDownList
                            .Where(x => x.transaction_type.Equals("Overtime", StringComparison.OrdinalIgnoreCase))
                            .Sum(x => (float)x.amount);

                        salaryData.grossSalary = (int)(salaryData.totalAddition - salaryData.totalDeduction);

                        employeeSalaries.Add(salaryData);
                        row++;
                    }

                    // === Step 3: Load Data into Matrix ===
                    oStatic.Caption = "Loading calculated data into table...";

                    foreach (var item in employeeSalaries)
                    {
                        dtNotProc.Rows.Add(1);
                        int index = dtNotProc.Rows.Count - 1;

                        dtNotProc.SetValue("SRNo", index, (index + 1));
                        dtNotProc.SetValue("EmpCode", index, item.employeeCode.ToString());
                        dtNotProc.SetValue("EmpName", index, item.employeeName.ToString());
                        dtNotProc.SetValue("BSalary", index, item.basicSalary.ToString());
                        dtNotProc.SetValue("Add", index, item.totalAddition.ToString());
                        dtNotProc.SetValue("Ded", index, item.totalDeduction.ToString());
                        dtNotProc.SetValue("Cont", index, item.totalContributions.ToString());
                        dtNotProc.SetValue("NetPay", index, item.netSalary.ToString());
                        dtNotProc.SetValue("Tax", index, item.totalTax.ToString());
                        dtNotProc.SetValue("OTime", index, item.totalOvertime.ToString());
                    }

                    mtNotProc.LoadFromDataSource();

                    oStatic.Caption = "Payroll data processed successfully.";
                    EventHandler.oApplication.StatusBar.SetText(
                        "Payroll processing completed for " + employeeSalaries.Count + " employees.",
                        SAPbouiCOM.BoMessageTime.bmt_Short,
                        SAPbouiCOM.BoStatusBarMessageType.smt_Success
                    );

                    if (frmUpload.Mode == BoFormMode.fm_OK_MODE)
                        frmUpload.Mode = BoFormMode.fm_UPDATE_MODE;
                }
                else
                {
                    oStatic.Caption = "No salary data found for processing.";
                }
            }
            catch (Exception ex)
            {
                oStatic.Caption = "Error occurred during payroll processing.";
                EventHandler.oApplication.StatusBar.SetText(
                    "Error processing payroll: " + ex.Message,
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Error
                );
            }
        }




        private void SyncEmplyess()
        {
            string Login = $@"{serviceLayerUrl}Login";
            try
            {
                int row = 0;
                List<SapLogin> list = new List<SapLogin>();
                string empUrl = $@"https://app.zenhr.com//api/v3/branches/{branch}/employees?limit=2000&include[]=employee.financial_datum&include[]=employee.professional_datum";
                GlobalFunctions oFGN = new GlobalFunctions();
                oStatic.Caption = "Please wait, fetching data from API...";
                var employees =  OAuthHelper.GetData<ZenHREmployee>(empUrl, accessToken);
                var log = new SapLogin
                {
                    CompanyDB = GlobalVariables.oCompany.CompanyDB,
                    UserName = userName,
                    Password = password
                };
                var b1Session = oFGN.PostJsonRequest<B1Session>(Login, log, "POST");
                row = 1;

                var filteredemployees = employees.data
                   .Where(a => (a.professional_datum != null &&a.professional_datum.segment.name == "Included"))
                   .ToList();


                foreach (var item in filteredemployees)
                {
                    oStatic.Caption = $@"Syncing Employees and Cost Centers ({row} of {filteredemployees.Count()})...";
                    postEmployee(item, b1Session.SessionId);
                    row++;

                }
                oStatic.Caption = "Employee and Cost Center Sync Complete.";


            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(ex.Message.ToString(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }


        private void postEmployee(Datum _employee, string sessionId)
        {
            try
            {
                string costCenterUrl = $"{serviceLayerUrl}/ProfitCenters";
                string employeeUrl = $"{serviceLayerUrl}/EmployeesInfo";

                GlobalFunctions oFGN = new GlobalFunctions();

                if (_employee != null)
                {
                    string employmentNumber = string.IsNullOrEmpty(_employee.employment_number) ? "0" : _employee.employment_number;
                    string costCenterQuery = $@"SELECT ""PrcCode"" FROM OPRC WHERE ""PrcCode""='{employmentNumber}'";
                    SAPbobsCOM.Recordset rsetCostCenter = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    rsetCostCenter.DoQuery(costCenterQuery);

                    var profitCenter = new ProfitCenters
                    {
                        CenterCode = _employee.employment_number,
                        CenterName = _employee.user?.short_name?.en?.Substring(0, Math.Min(30, _employee.user?.short_name?.en.Length ?? 0)),
                        InWhichDimension = "1",
                        EffectiveFrom = string.IsNullOrEmpty(_employee.hiring_date)
                                              ? new DateTime(2001, 1, 1) // default
                                              : Convert.ToDateTime(_employee.hiring_date)
                    };

                    if (rsetCostCenter.RecordCount > 0)
                    {
                        string updateCostCenterUrl = $"{costCenterUrl}('{employmentNumber}')";
                        oFGN.PostJsonEmployeet<ProfitCenters>(updateCostCenterUrl, profitCenter, "PATCH", sessionId);

                    }
                    else
                    {
                        oFGN.PostJsonEmployeet<ProfitCenters>(costCenterUrl, profitCenter, "POST", sessionId);

                    }
                    SAPbobsCOM.Recordset rsetEmp = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    string query = $@"SELECT ""empID"" FROM OHEM WHERE ""Code""='{employmentNumber}'";
                    rsetEmp.DoQuery(query);

                    var employees = new EmployeeMaster
                    {
                        EmployeeCode = _employee.employment_number ?? string.Empty,
                        FirstName = _employee.user?.name?.en?.first_name ?? string.Empty,
                        LastName = _employee.user?.name?.en?.last_name ?? string.Empty,
                        eMail = _employee.email ?? string.Empty,
                        MobilePhone = _employee.mobile_number ?? string.Empty,
                        StartDate = string.IsNullOrEmpty(_employee.hiring_date) ? (DateTime?)null : Convert.ToDateTime(_employee.hiring_date),
                        Religion = _employee.religion ?? string.Empty,
                        PassportNumber = _employee.passport_number ?? string.Empty,
                        Salary = _employee.financial_datum?.basic_salary?.amount ?? 0,
                        SalaryCurrency = _employee.financial_datum?.basic_salary?.currency ?? string.Empty,
                        CostCenterCode = _employee.employment_number ?? string.Empty,
                        U_JobTitle = _employee.professional_datum?.position?.name ?? string.Empty,
                        U_Department = _employee.professional_datum?.department?.name ?? string.Empty,
                    };

                    if (rsetEmp.RecordCount > 0)
                    {
                        int empId = rsetEmp.Fields.Item(0).Value;
                        string updateUrl = $"{employeeUrl}({empId})";
                        oFGN.PostJsonEmployeet<EmployeeMaster>(updateUrl, employees, "PATCH", sessionId);

                    }
                    else
                    {
                        oFGN.PostJsonEmployeet<EmployeeMaster>(employeeUrl, employees, "POST", sessionId);
                    }
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText($"PostEmployee Error: {ex.Message}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                throw;
            }
        }
    }





}


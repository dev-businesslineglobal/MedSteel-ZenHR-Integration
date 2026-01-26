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
using Microsoft.VisualBasic.Logging;
using InterBranch.Services;
using B1SLayer;
using System.Text.Json.Serialization;
using System.Text.Json;


namespace Payroll
{

   public class UploadData
    {
        SAPbouiCOM.Form frmUpload;        
        SAPbouiCOM.DBDataSource oDBDSHeader, oDBDSDetail;
        private System.Data.DataTable sdtOffDays, dtDistribution, dtDistributionProcess, dtElemetns, dtElementsDefination, dtEmployees, dtELTransaction, dtAdvance, dtLoan, dtWOPLeave, dtLeaveEncash, dtNegEmployees, dtDeductionAdjustment;
        private SAPbouiCOM.DataTable dtNotProc, dtProc;

        SAPbouiCOM.CheckBox chkSync;
        SAPbouiCOM.ComboBox cmbYear, cmbMonth;
        private SAPbouiCOM.Column colSRNo, colSelect, colEmpCode, colEmpName, colBSalary, colGSalary, colAdd, colDed, colCont, colOTime, colTax, colNetPay, colBal;
        SAPbobsCOM.Recordset rsetCostCenter = null;
        SAPbobsCOM.Recordset rsetNewCost = null;
        SAPbobsCOM.Recordset rsetEmp = null;
        SAPbouiCOM.Matrix mtNotProc;
        SAPbouiCOM.StaticText oStatic;
        DateTime validity;
        string query="", accessToken="";
        SAPbobsCOM.Recordset oRecordSet;
        static List<SalaryEmployeeData> employeeSalaries;
        int row = 0;
        SLConnectionWrapper sl;
        static string branch = string.Empty;
        static string dimCode = string.Empty;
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
                chkSync = frmUpload.Items.Item("btnSync").Specific;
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
                query = @"Select ""U_SURL"",""U_Username"", ""U_Password"", ""U_Branch"",""U_DimCode"" from ""@BLC_OCONF"" WHERE ""Code""='ZH'";
                oRecordSet = GlobalVariables.oGFun.DoQuery(query);
                if(oRecordSet.RecordCount>0)
                {
                    serviceLayerUrl = oRecordSet.Fields.Item("U_SURL").Value;
                    branch = oRecordSet.Fields.Item("U_Branch").Value;
                    dimCode = oRecordSet.Fields.Item("U_DimCode").Value;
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
                                GlobalVariables.oSalaryBR.payrolldata = null;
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
                                                                                oSon.SetProperty("U_ElCode", item.elementName.ToString());
                                                                                oSon.SetProperty("U_ElName", item.elementName.ToString());
                                                                                oSon.SetProperty("U_Transaction_Type", item.transaction_type.ToString());
                                                                                oSon.SetProperty("U_Type", item.type.ToString());
                                                                                oSon.SetProperty("U_ElGroup", "A");
                                                                                oSon.SetProperty("U_Amount", item.amount);
                                                                                break;

                                                                            case "deductions":
                                                                                oSon.SetProperty("U_ElCode", item.elementName.ToString());
                                                                                oSon.SetProperty("U_ElName", item.elementName.ToString());
                                                                                oSon.SetProperty("U_Transaction_Type", item.transaction_type.ToString());
                                                                                oSon.SetProperty("U_Type", item.type.ToString());
                                                                                oSon.SetProperty("U_ElGroup", "D");
                                                                                oSon.SetProperty("U_Amount", item.amount);
                                                                                break;
                                                                            case "SocialSecurity":
                                                                                oSon.SetProperty("U_ElCode", item.elementName.ToString());
                                                                                oSon.SetProperty("U_ElName", item.elementName.ToString());
                                                                                oSon.SetProperty("U_Transaction_Type", item.transaction_type.ToString());
                                                                                oSon.SetProperty("U_Type", item.type.ToString());
                                                                                oSon.SetProperty("U_ElGroup", "D");
                                                                                oSon.SetProperty("U_Amount", item.amount);
                                                                                break;
                                                                            case "Tax":
                                                                                oSon.SetProperty("U_ElCode", item.elementName.ToString());
                                                                                oSon.SetProperty("U_ElName", item.elementName.ToString());
                                                                                oSon.SetProperty("U_Transaction_Type", item.transaction_type.ToString());
                                                                                oSon.SetProperty("U_Type", item.type.ToString());
                                                                                oSon.SetProperty("U_ElGroup", "T");
                                                                                oSon.SetProperty("U_Amount", item.amount);
                                                                                break;
                                                                            case "Overtime":
                                                                                oSon.SetProperty("U_ElCode", item.elementName.ToString());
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

                                                              
                                                            }
                                                            oGeneralService.Add(oGeneralData);



                                                            var distinctElements = employeeSalaries
                                                                .SelectMany(emp => emp.breakDownList)
                                                                .GroupBy(b => new { b.elementName, b.transaction_type })
                                                                .Select(g => new
                                                                {
                                                                    g.Key.elementName,
                                                                    g.Key.transaction_type,
                                                                })
                                                                .ToList();
                                                           
                                                            
                                                            var distinctAbsence = employeeSalaries
                                                                .SelectMany(emp => emp.absenceDetails)
                                                                .GroupBy(b => new { b.name, b.type })
                                                                .Select(g => new
                                                                {
                                                                    g.Key.type,
                                                                })
                                                                .ToList();


                                                            sl = new SLConnectionWrapper(serviceLayerUrl);

                                                            bool loggedIn = sl.LoginAsync(userName, password, GlobalVariables.oCompany.CompanyDB).GetAwaiter().GetResult();

                                                            if (!loggedIn)
                                                            {
                                                                throw new Exception("Service Layer Login failed!");
                                                            }

                                                            foreach (var item in distinctElements)
                                                            {
                                                                PostElements(item.elementName, item.elementName,item.transaction_type);
                                                            }
                                                            //foreach (var item in distinctAbsence)
                                                            //{
                                                            //    PostElements(item.type, item.type, "deductions");
                                                            //}
                                                            GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);



                                                        }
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


        private void PostElements(string Code ,string Name,string Type)
        {
            try
            {if (Code == "LWOP")
                    return;
                string ELGroup = string.Empty;
                switch (Type)
                {
                    case "company_contributions":
                        return;
                    case "SocialSecurity":
                    case "deductions":
                        ELGroup = "D";
                        break;
                    case "incomes":
                        ELGroup = "A";
                        break;
                }

                SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    string query = $@"SELECT ""Code"" FROM ""@OEMD"" WHERE ""Code""='{Code.Trim()}'";
                    rset.DoQuery(query);
                    var incomeData = new
                    {
                        Code = Code.Trim(),
                        Name = Name,
                        U_ElGroup = ELGroup,
                        U_EType = "Recurring",
                        U_ValTyp = "Variable",
                        U_PaidCat = "Salary",
                        U_Active = "Y"
                    };
                    string json = JsonSerializer.Serialize(incomeData, new JsonSerializerOptions
                    {
                        WriteIndented = true,
                        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
                    });

                    if (rset.RecordCount > 0)
                    {

                        sl.Connection.Request($"OEMD('{Code.Trim()}')").WithHeader("Content-Type", "application/json").WithHeader("Connection", "close").PatchStringAsync(json).GetAwaiter().GetResult();


                        EventHandler.oApplication.StatusBar.SetText(
                            $"✅ Updated Financial Type: {Name}",
                            SAPbouiCOM.BoMessageTime.bmt_Short,
                            SAPbouiCOM.BoStatusBarMessageType.smt_Success
                        );
                    }
                    else
                    {
                        sl.Connection.Request($"OEMD").WithHeader("Content-Type", "application/json").WithHeader("Connection", "close").PostStringAsync(json).GetAwaiter().GetResult();

                        EventHandler.oApplication.StatusBar.SetText(
                            $"🆕 Created Financial Type: {Name}",
                            SAPbouiCOM.BoMessageTime.bmt_Short,
                            SAPbouiCOM.BoStatusBarMessageType.smt_Success
                        );
                    }
                
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(
                    $"PostIncome Error: {ex.Message}",
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Error
                );
                throw;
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
    
                ProcessPayrollData();
                if(chkSync.Checked)
                {
                    sl = new SLConnectionWrapper(serviceLayerUrl);

                    bool loggedIn = sl.LoginAsync(userName, password, GlobalVariables.oCompany.CompanyDB).GetAwaiter().GetResult();

                    if (!loggedIn)
                    {
                        throw new Exception("Service Layer Login failed!");
                    }
                    SyncEmployees();
                    sl.LogoutAsync().GetAwaiter().GetResult();
                }

            }
            catch (Exception ex)
            {
                ex.StackTrace.ToString();
                sl.LogoutAsync().GetAwaiter().GetResult();

                EventHandler.oApplication.StatusBar.SetText(ex.Message.ToString(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                EventHandler.oApplication.StatusBar.SetText("Process completed successfully.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

            }
        }

        public void ProcessPayrollData()
        {
            try
            {
                oStatic.Caption = "Initializing payroll data...";
                dtNotProc.Rows.Clear();
                mtNotProc.Clear();
                employeeSalaries = new List<SalaryEmployeeData>();

                int page = 1;
                int perPage = 200;
                List<DatumBR> allSalaryData = new List<DatumBR>();

                // === Fetch paginated salary data dynamically ===
                while (true)
                {
                    oStatic.Caption = $"Fetching salary data from API (Page {page})...";

                    string salariesUrl = string.Format("{0}/{1}/salaries?include[]=salary.salary_transactions&limit={2}&page={3}&include[]=salary.employee&include[]=salary.professional_data&filter[year][]={4}&filter[month][]={5}",
                                                       URLS.branchUrl, branch, perPage, page, cmbYear.Selected.Value, cmbMonth.Selected.Value);

                    BranchSalary salaries = OAuthHelper.GetData<BranchSalary>(salariesUrl, accessToken);

                    if (salaries == null || salaries.data == null || salaries.data.Length == 0)
                        break;

                    allSalaryData.AddRange(salaries.data);

                    if (page >= salaries.pagination.total_pages)
                        break;

                    page++;
                }

                if (allSalaryData.Count == 0)
                {
                    oStatic.Caption = "No salary data found for processing.";
                    return;
                }

                oStatic.Caption = string.Format("Processing {0} salary records...", allSalaryData.Count);

                int row = 1;
                foreach (DatumBR item in allSalaryData)
                {
                    if (item.professional_datum.segment.name != "Included" || item.total_salary.amount <= 0)
                        continue;

                    oStatic.Caption = string.Format("Processing employee {0} of {1}: {2}", row, allSalaryData.Count, item.employee.user.short_name.en);

                    List<BreakDown> breakDownList = new List<BreakDown>();
                    List<Absence> absenceList = new List<Absence>();

                    SalaryEmployeeData salaryData = new SalaryEmployeeData
                    {
                        employeeCode = item.employee.employment_number,
                        employeeName = item.employee.user.short_name.en,
                        position = item.professional_datum.position.name,
                        department = item.professional_datum.department.name,
                        workedDays = item.days_worked,
                        absenceDays = item.absence,
                        basicSalary = item.basic_salary.amount,
                        netSalary = item.total_salary.amount
                    };

                    // === Salary Breakdown ===
                    foreach (var _salary in item.salary_transactions)
                    {
                        string transaction_type = _salary.reference_object.type;
                        if (transaction_type == "SocialSecurity")
                            transaction_type = "SocialSecurity";
                        else if (transaction_type == "Tax")
                            transaction_type = "Tax";
                        else if (transaction_type == "OvertimeType")
                            transaction_type = "Overtime";
                        else
                            transaction_type = _salary.transaction_type;

                        BreakDown breakDown = new BreakDown
                        {
                            elementCode = _salary.reference_object.id,
                            elementName = _salary.reference_object.name.en,
                            type = _salary.reference_object.type,
                            transaction_type = transaction_type,
                            amount = (float)_salary.amount.fils,
                            absence = (float)_salary.absence_amount.fils
                        };
                        breakDownList.Add(breakDown);
                    }


                    if(item.absence_amount.amount>0)
                    {
                        BreakDown breakDown1 = new BreakDown
                        {
                            elementName = "LWOP",
                            type = "D",
                            transaction_type = "deductions",
                            amount = item.absence_amount.amount,
                        };
                        breakDownList.Add(breakDown1);
                    }
                   

                    salaryData.breakDownList = breakDownList;
                    salaryData.absenceDetails = absenceList;

                    salaryData.totalAddition = breakDownList
                        .Where(x => string.Equals(x.transaction_type, "incomes", StringComparison.OrdinalIgnoreCase))
                        .Sum(x => (float)x.amount);

                    salaryData.totalDeduction = breakDownList
                        .Where(x => string.Equals(x.transaction_type, "deductions", StringComparison.OrdinalIgnoreCase))
                        .Sum(x => (float)x.amount) + absenceList.Sum(a => a.amount);

                    salaryData.totalContributions = breakDownList
                        .Where(x => string.Equals(x.type, "CompanySocialSecurity", StringComparison.OrdinalIgnoreCase))
                        .Sum(x => (float)x.amount);

                    salaryData.totalTax = breakDownList
                        .Where(x => string.Equals(x.transaction_type, "Tax", StringComparison.OrdinalIgnoreCase))
                        .Sum(x => (float)x.amount);

                    salaryData.totalOvertime = breakDownList
                        .Where(x => string.Equals(x.transaction_type, "Overtime", StringComparison.OrdinalIgnoreCase))
                        .Sum(x => (float)x.amount);

                    salaryData.grossSalary = (int)(salaryData.totalAddition - salaryData.totalDeduction);

                    employeeSalaries.Add(salaryData);
                    row++;
                }

                // === Load Data into Matrix ===
                oStatic.Caption = "Loading calculated data into table...";
                foreach (SalaryEmployeeData item in employeeSalaries)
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
                    string.Format("Payroll processing completed for {0} employees.", employeeSalaries.Count),
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Success
                );

                if (frmUpload.Mode == BoFormMode.fm_OK_MODE)
                    frmUpload.Mode = BoFormMode.fm_UPDATE_MODE;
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




        private void SyncEmployees()
        {

            try
            {
                int row = 0;
                oStatic.Caption = "Please wait, fetching data from API...";
              
                var employees = OAuthHelper.GetData<ZenHREmployee>($@"https://app.zenhr.com/api/v3/branches/{branch}/employees?limit=2000&include[]=employee.financial_datum&include[]=employee.professional_datum", accessToken);
             

                row = 1;

                var filteredEmployees = employees.data
                    .Where(a => a.professional_datum != null && a.professional_datum.segment.name == "Included")
                    .ToList();

                foreach (var item in filteredEmployees)
                {
                    if (row % 50 == 0 || row == filteredEmployees.Count)
                    {
                        oStatic.Caption = $@"Syncing Employees and Cost Centers ({row} of {filteredEmployees.Count})...";
                    }

                    PostDataSAP(item);
                    row++;
                }

                oStatic.Caption = "Employee and Cost Center Sync Complete.";
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText($"Error: {ex.Message}",
                      SAPbouiCOM.BoMessageTime.bmt_Short,
                     SAPbouiCOM.BoStatusBarMessageType.smt_Error);

            }
        }

        private static readonly JsonSerializerOptions jsonOptions =
    new JsonSerializerOptions
    {
        // Faster & smaller JSON for Service Layer
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

        private void PostDataSAP(Datum employee)
        {
            if (employee == null) return;

            string employmentNumber = string.IsNullOrWhiteSpace(employee.employment_number)
                ? "0"
                : employee.employment_number;

            SAPbobsCOM.Recordset rset = null;
            ProfitCenters profitCenter;
            string existingCode = string.Empty;

            try
            {
                rset = (SAPbobsCOM.Recordset)GlobalVariables.oCompany
                    .GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                /* ================= COST CENTER ================= */

                rset.DoQuery($@"SELECT ""PrcCode"" FROM OPRC WHERE ""U_EmployeeID""='{employmentNumber}'");

                if (!rset.EoF)
                {
                    existingCode = rset.Fields.Item(0).Value.ToString();
                }
                else
                {
                    rset.DoQuery(
                        @"SELECT 'EMP-' || (IFNULL(MAX(TO_INT(SUBSTRING(""PrcCode"",5))),0)+1)
                  FROM OPRC 
                  WHERE ""DimCode""='2' AND ""PrcCode"" LIKE 'EMP-%'");

                    existingCode = rset.Fields.Item(0).Value.ToString();
                }

                profitCenter = new ProfitCenters
                {
                    CenterCode = existingCode,
                    CenterName = employee.user?.short_name?.en?.Length > 30
                        ? employee.user.short_name.en.Substring(0, 30)
                        : employee.user?.short_name?.en ?? string.Empty,
                    InWhichDimension = dimCode,
                    EffectiveFrom = string.IsNullOrEmpty(employee.hiring_date)
                        ? new DateTime(2001, 1, 1)
                        : Convert.ToDateTime(employee.hiring_date),
                    U_EmployeeID = employmentNumber
                };

                string json = JsonSerializer.Serialize(profitCenter, jsonOptions);

                if (rset.RecordCount > 0)
                {
                    sl.Connection.Request($"ProfitCenters('{existingCode}')")
                        .PatchStringAsync(json).GetAwaiter().GetResult();
                }
                else
                {
                    sl.Connection.Request("ProfitCenters")
                        .PostStringAsync(json).GetAwaiter().GetResult();
                }

                /* ================= EMPLOYEE ================= */

                rset.DoQuery($@"SELECT ""empID"" FROM OHEM WHERE ""Code""='{employmentNumber}'");

                var employeeMaster = new EmployeeMaster
                {
                    EmployeeCode = employmentNumber,
                    FirstName = employee.user?.name?.en?.first_name ?? string.Empty,
                    LastName = employee.user?.name?.en?.last_name ?? string.Empty,
                    eMail = employee.email ?? string.Empty,
                    MobilePhone = employee.mobile_number ?? string.Empty,
                    StartDate = string.IsNullOrEmpty(employee.hiring_date)
                        ? (DateTime?)null
                        : Convert.ToDateTime(employee.hiring_date),
                    Religion = employee.religion ?? string.Empty,
                    PassportNumber = employee.passport_number ?? string.Empty,
                    Salary = employee.financial_datum?.basic_salary?.amount ?? 0,
                    SalaryCurrency = employee.financial_datum?.basic_salary?.currency ?? string.Empty,
                    CostCenterCode = existingCode,
                    U_JobTitle = employee.professional_datum?.position?.name ?? string.Empty,
                    U_Department = employee.professional_datum?.department?.name ?? string.Empty
                };

                json = JsonSerializer.Serialize(employeeMaster, jsonOptions);

                if (!rset.EoF)
                {
                    int empId = Convert.ToInt32(rset.Fields.Item(0).Value);
                    sl.Connection.Request($"EmployeesInfo({empId})")
                        .PatchStringAsync(json).GetAwaiter().GetResult();
                }
                else
                {
                    sl.Connection.Request("EmployeesInfo")
                        .PostStringAsync(json).GetAwaiter().GetResult();
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(
                    $"PostEmployee Error: {ex.Message}",
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            finally
            {
                if (rset != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(rset);
                    rset = null;
                }
            }
        }

    }





}


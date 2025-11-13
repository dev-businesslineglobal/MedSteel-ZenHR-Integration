using Microsoft.IdentityModel.Tokens;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Payroll
{
    public class PayrollGL
    {

        private SAPbouiCOM.Form frmPayrollgl;
        private SAPbouiCOM.DBDataSource oDBDSHeader, oDBDSDetail;
        private SAPbouiCOM.Column colDept, colDebit, colCredit, colSrn;
        private SAPbouiCOM.Conditions oConsF = null;
        private SAPbouiCOM.Condition oConF = null;
        private SAPbouiCOM.ChooseFromList oCFL = null;
        private SAPbouiCOM.Matrix oMatrix;

        private SAPbouiCOM.ComboBox  cmbDepartment;
        public void LoadPayrollGL()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmPayrollgl, GlobalVariables.glID, GlobalVariables.glxml);
                frmPayrollgl = EventHandler.oApplication.Forms.Item(GlobalVariables.glID);
                oMatrix = frmPayrollgl.Items.Item("matrix").Specific;


                colDept = oMatrix.Columns.Item("colDept");
                colDebit = oMatrix.Columns.Item("colDebit");
                colCredit = oMatrix.Columns.Item("colCredit");


                colDept.DataBind.Bind("dtGL", "Dept");
                colDebit.DataBind.Bind("dtGL", "Debit");
                colCredit.DataBind.Bind("dtGL", "Credit");

                colDebit.ChooseFromListUID = "CFL_Debit";
                colDebit.ChooseFromListAlias = "AcctCode";

                oCFL = frmPayrollgl.ChooseFromLists.Item("CFL_Debit");
                SAPbouiCOM.Conditions oEmptyConds = null;
                oCFL.SetConditions(oEmptyConds);
                oConsF = oCFL.GetConditions();
                oConF = oConsF.Add();
                oConF.Alias = "Postable";
                oConF.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oConF.CondVal = "Y";
                oCFL.SetConditions(oConsF);

                colCredit.ChooseFromListUID = "CFL_Credit";
                colCredit.ChooseFromListAlias = "AcctCode";

                oCFL = frmPayrollgl.ChooseFromLists.Item("CFL_Credit");
                SAPbouiCOM.Conditions oEmptyConds1 = null;
                oCFL.SetConditions(oEmptyConds1);
                oConsF = oCFL.GetConditions();
                oConF = oConsF.Add();
                oConF.Alias = "Postable";
                oConF.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                oConF.CondVal = "Y";
                oCFL.SetConditions(oConsF);

                InitForm();
                frmPayrollgl.EnableMenu("1292", true);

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
                frmPayrollgl.Freeze(true);
                SAPbobsCOM.Recordset rsetPayElement = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strQuery = @"SELECT ""Code"",""U_Dept"",""U_Credit"", ""U_Debit""  FROM ""@OGLD""";
                rsetPayElement.DoQuery(strQuery);

                for (int i = 0; i < rsetPayElement.RecordCount; i++)
                {
                    oMatrix.AddRow();

                    (oMatrix.Columns.Item(colDept.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.ComboBox).Select(rsetPayElement.Fields.Item("U_Dept").Value, SAPbouiCOM.BoSearchKey.psk_ByValue);
                    (oMatrix.Columns.Item(colDebit.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value = rsetPayElement.Fields.Item("U_Debit").Value;
                    (oMatrix.Columns.Item(colCredit.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value = rsetPayElement.Fields.Item("U_Credit").Value;
                    rsetPayElement.MoveNext();
                }
              
                SAPbobsCOM.Recordset rsetDepartments = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strQuery2 = @"SELECT DISTINCT ""U_dCode"",""U_dName"" FROM ""@ODEPT""";
                rsetDepartments.DoQuery(strQuery2);
                for (int i = 0; i < rsetDepartments.RecordCount; i++)
                {
                    colDept.ValidValues.Add(Convert.ToString(rsetDepartments.Fields.Item("U_dCode").Value), Convert.ToString(rsetDepartments.Fields.Item("U_dName").Value));
                    rsetDepartments.MoveNext();
                }
                frmPayrollgl.Freeze(false);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmPayrollgl.Freeze(false);
            }
        }

    

  

        public bool ValidateAll()
        {
            bool ValidateAllRet = false;
            try
            {


                if (this.oMatrix.RowCount > 0)
                {
                    for (int i = 1; i <= oMatrix.RowCount; i++)
                    {
                        if (((oMatrix.Columns.Item(colDept.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.ComboBox).Value) == "")
                        {
                            EventHandler.oApplication.StatusBar.SetText("Department is missing", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            return false;
                        }
                        if (((oMatrix.Columns.Item(colDebit.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == "")
                        {
                            EventHandler.oApplication.StatusBar.SetText("Debit is missing", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            return false;
                        }
                        if (((oMatrix.Columns.Item(colCredit.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == "")
                        {
                            EventHandler.oApplication.StatusBar.SetText("Credit is missing", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            return false;
                        }
                    }
                }

                ValidateAllRet = true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Validate Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                ValidateAllRet = false;
            }
            finally
            {
            }

            return ValidateAllRet;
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
                                    if (pVal.ColUID == "colDebit" && frmPayrollgl.Mode != SAPbouiCOM.BoFormMode.fm_FIND_MODE)
                                    {
                                        (oMatrix.Columns.Item(colDebit.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value = System.Convert.ToString(oDataTable.GetValue("AcctCode", 0));
                                    }
                                    if (pVal.ColUID == "colCredit" && frmPayrollgl.Mode != SAPbouiCOM.BoFormMode.fm_FIND_MODE)
                                    {
                                        (oMatrix.Columns.Item(colCredit.UniqueID).Cells.Item(pVal.Row).Specific as SAPbouiCOM.EditText).Value = System.Convert.ToString(oDataTable.GetValue("AcctCode", 0));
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
                                            if (pVal.BeforeAction == false & (frmPayrollgl.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE | frmPayrollgl.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE))
                                            {
                                                if (ValidateAll() == false)
                                                {
                                                    System.Media.SystemSounds.Asterisk.Play();
                                                    BubbleEvent = false;
                                                    return;
                                                    Environment.Exit(0);
                                                }
                                                else
                                                {
                                                    var table = GlobalVariables.oCompany.UserTables.Item("OGLD");

                                                for (int i = 0; i < oMatrix.RowCount; i++)
                                                    {
                                                        if (table.GetByKey((i+1).ToString()))
                                                        {
                                                            table.Code = (i + 1).ToString();
                                                        table.Name = (i+1).ToString();
                                                            table.UserFields.Fields.Item("U_Dept").Value = (oMatrix.Columns.Item(colDept.UniqueID).Cells.Item(i+1).Specific as SAPbouiCOM.ComboBox).Value;
                                                            table.UserFields.Fields.Item("U_Debit").Value = (oMatrix.Columns.Item(colDebit.UniqueID).Cells.Item(i+1).Specific as SAPbouiCOM.EditText).Value;
                                                            table.UserFields.Fields.Item("U_Credit").Value = (oMatrix.Columns.Item(colCredit.UniqueID).Cells.Item(i+1).Specific as SAPbouiCOM.EditText).Value; 

                                                            if (table.Update() != 0)
                                                            {
                                                                int code = -1;
                                                                string msg = "";
                                                                GlobalVariables.oCompany.GetLastError(out code, out msg);
                                                            }
                                                        }
                                                        else
                                                        {
                                                        table.Code = (i+1).ToString();
                                                        table.Name = (i+1).ToString();
                                                        table.UserFields.Fields.Item("U_Dept").Value = (oMatrix.Columns.Item(colDept.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.ComboBox).Value;
                                                        table.UserFields.Fields.Item("U_Debit").Value = (oMatrix.Columns.Item(colDebit.UniqueID).Cells.Item(i+1).Specific as SAPbouiCOM.EditText).Value;
                                                            table.UserFields.Fields.Item("U_Credit").Value = (oMatrix.Columns.Item(colCredit.UniqueID).Cells.Item(i+1).Specific as SAPbouiCOM.EditText).Value;

                                                            if (table.Add() != 0)
                                                            {
                                                                int code = -1;
                                                                string msg = "";
                                                                GlobalVariables.oCompany.GetLastError(out code, out msg);
                                                            }

                                                        }
                                                   
                                                    }
                                                    }
                                                 
                                            //    }
                                            //}

                                        }
                                            break;

                                        }
                                }
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                            break;
                        }

                    case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "1":
                                        {
                                            if (pVal.BeforeAction == false & pVal.ActionSuccess & frmPayrollgl.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                                            {
                                                InitForm();
                                            }

                                            break;
                                        }


                                    case "fldgen":
                                        {
                                            if (pVal.BeforeAction == false)
                                            {
                                                frmPayrollgl.PaneLevel = 1;
                                                frmPayrollgl.Items.Item("fldgen").AffectsFormMode = false;
                                                frmPayrollgl.Settings.MatrixUID = "matrix1";
                                            }

                                            break;
                                        }

                                    case "fldrul":
                                        {
                                            if (pVal.BeforeAction == false)
                                            {
                                                frmPayrollgl.PaneLevel = 2;
                                                frmPayrollgl.Items.Item("fldrul").AffectsFormMode = false;

                                            }
                                            break;
                                        }
                                }
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Item Pressed Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                            break;
                        }

                    case SAPbouiCOM.BoEventTypes.et_VALIDATE:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "t_Lctn":

                                        {
                                            if (frmPayrollgl.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
                                            {
                                                // Get the Serial Number Based On Series...
                                                //SAPbouiCOM.ComboBox oCmbSerial = frmECatogory.Items.Item("c_type").Specific;
                                                //SAPbouiCOM.ComboBox c_paidcat = frmECatogory.Items.Item("c_paidcat").Specific;
                                                // oGFun.SetComboBoxValueRefresh(frmPayElement.Items.Item("c_payeleme").Specific, "EXEC [@INDSPL_PAYELEMENT_AdditionDedution] '" & oCmbSerial.Selected.Value & "','" & c_paidcat.Selected.Value & "'")
                                            }

                                            break;
                                        }
                                }
                            }
                            catch (Exception ex)
                            {
                            }

                            break;
                        }

                    case SAPbouiCOM.BoEventTypes.et_COMBO_SELECT:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "t_Lctn":
                                        {
                                            if (frmPayrollgl.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
                                            {
                                                // Get the Serial Number Based On Series...
                                                //SAPbouiCOM.ComboBox oCmbSerial = frmECatogory.Items.Item(pVal.ItemUID).Specific;
                                                //strSerialCode = oCmbSerial.Selected.Value;
                                                //long strDocNum = frmECatogory.BusinessObject.GetNextSerialNumber(strSerialCode, "PROD_COST");
                                                //oDBDSHeader.SetValue("DocNum", 0, strDocNum);
                                                //oDBDSHeader.SetValue("HandWrtten", 0, "Y");
                                            }

                                            break;
                                        }

                                    case "c_type":
                                    case "c_paidcat":
                                    case "t_paycode":
                                    case "t_name":
                                        {
                                            if (pVal.BeforeAction == false)
                                            {
                                                // Get the Serial Number Based On Series...
                                                //SAPbouiCOM.ComboBox oCmbSerial = frmPayMaster.Items.Item("c_type").Specific;
                                                //SAPbouiCOM.ComboBox c_paidcat = frmPayMaster.Items.Item("c_paidcat").Specific;
                                                // oGFun.SetComboBoxValueRefresh(frmECatogory.Items.Item("c_payeleme").Specific, "EXEC [@INDSPL_PAYELEMENT_AdditionDedution] '" + oCmbSerial.Selected.Value + "','" + c_paidcat.Selected.Value + "'");
                                            }

                                            break;
                                        }
                                }
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Combo Select Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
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

                    case "1292":
                        {
                           
                            oMatrix.AddRow();

                            break;
                        }
                    case "1293":
                        {
                            if (pVal.BeforeAction == true)
                            {
                                BubbleEvent = false;
                                if (oMatrix.RowCount == 1)
                                {
                                    EventHandler.oApplication.StatusBar.SetText("Not Allowed to remove last row", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                }
                                else
                                {
                                    for (int a = 1; a <= oMatrix.RowCount; a++)
                                    {
                                        if (oMatrix.IsRowSelected(a) == true)
                                        {
                                            oMatrix.DeleteRow(a);
                                            if (frmPayrollgl.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
                                                frmPayrollgl.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE;
                                            break;
                                        }
                                    }
                                }
                            }
                            //frmPayMaster.ActiveItem = "t_paycode";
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
                            InitForm();
                            break;
                        }
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Menu Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
            finally
            {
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
                            if (frmPayrollgl.Mode != SAPbouiCOM.BoFormMode.fm_FIND_MODE & EventInfo.BeforeAction == true)
                            {
                                string aa = EventInfo.FormUID;
                                string bb = EventInfo.ColUID;
                                string cc = EventInfo.ItemUID;
                                string dd = EventInfo.Row.ToString();
                            }

                            break;
                        }
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Right Click Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
            finally
            {
            }
        }

    }
}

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
    public class Positions
    {

        private SAPbouiCOM.Form frmPostions;
        private SAPbouiCOM.DBDataSource oDBDSHeader, oDBDSDetail;
        private SAPbouiCOM.Column colCode, colName, colCredit, colSrn;
        private SAPbouiCOM.Conditions oConsF = null;
        private SAPbouiCOM.Condition oConF = null;
        private SAPbouiCOM.ChooseFromList oCFL = null;
        private SAPbouiCOM.Matrix oMatrix;
        private SAPbouiCOM.Column colElType;
        public void LoadPositions()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmPostions, GlobalVariables.PostionsID, GlobalVariables.PostionsXML);
                frmPostions = EventHandler.oApplication.Forms.Item(GlobalVariables.PostionsID);
                oMatrix = frmPostions.Items.Item("matrix").Specific;

                colCode = oMatrix.Columns.Item("colCode");
                colName = oMatrix.Columns.Item("colName");
                colSrn= oMatrix.Columns.Item("colSRNo");
                colCode.DataBind.Bind("dtPos", "Code");
                colName.DataBind.Bind("dtPos", "Name");
                         
                InitForm();
                frmPostions.EnableMenu("1292", true);
                frmPostions.EnableMenu("1293", true);

            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Load XML Method in Postions Master Data Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        public void InitForm()
        {
            try
            {
                frmPostions.Freeze(true);
                SAPbobsCOM.Recordset rsetPayElement = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strQuery = @"SELECT ""Code"",""U_dCode"",""U_dName""  FROM ""@OPOS""";
                rsetPayElement.DoQuery(strQuery);

                for (int i = 0; i < rsetPayElement.RecordCount; i++)
                {
                    oMatrix.AddRow();

                    (oMatrix.Columns.Item(colSrn.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value = rsetPayElement.Fields.Item("Code").Value;
                    (oMatrix.Columns.Item(colCode.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value = rsetPayElement.Fields.Item("U_dCode").Value;
                    (oMatrix.Columns.Item(colName.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value = rsetPayElement.Fields.Item("U_dName").Value;
                    rsetPayElement.MoveNext();
                }
                frmPostions.Freeze(false);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmPostions.Freeze(false);
            }
        }





        public bool ValidateAll()
        {
            bool ValidateAllRet = false;
            try
            {


                //if (this.oMatrix.RowCount > 0)
                //{
                //    for (int i = 1; i <= oMatrix.RowCount; i++)
                //    {
                //        if (((oMatrix.Columns.Item(colCode.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.ComboBox).Value) == "")
                //        {
                //            EventHandler.oApplication.StatusBar.SetText("Department is missing", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                //            return false;
                //        }
                //        if (((oMatrix.Columns.Item(colName.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == "")
                //        {
                //            EventHandler.oApplication.StatusBar.SetText("Debit is missing", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                //            return false;
                //        }
                //        if (((oMatrix.Columns.Item(colCredit.UniqueID).Cells.Item(i).Specific as SAPbouiCOM.EditText).Value) == "")
                //        {
                //            EventHandler.oApplication.StatusBar.SetText("Credit is missing", BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                //            return false;
                //        }
                //    }
                //}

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
    


                    case SAPbouiCOM.BoEventTypes.et_CLICK:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "1":
                                        {
                                            if (pVal.BeforeAction == false & (frmPostions.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE | frmPostions.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE))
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
                                                    var table = GlobalVariables.oCompany.UserTables.Item("OPOS");
                                                    string query = $@"DELETE FROM ""@OPOS""";
                                                    SAPbobsCOM.Recordset rset= GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                                    rset.DoQuery(query);
                                                    for (int i = 0; i < oMatrix.RowCount; i++)
                                                    {
                                                        if (table.GetByKey((i + 1).ToString()))
                                                        {
                                                            table.Code = (i + 1).ToString();
                                                            table.Name = (i + 1).ToString();
                                                            table.UserFields.Fields.Item("U_dCode").Value = (oMatrix.Columns.Item(colCode.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value;
                                                            table.UserFields.Fields.Item("U_dName").Value = (oMatrix.Columns.Item(colName.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value;

                                                            if (table.Update() != 0)
                                                            {
                                                                int code = -1;
                                                                string msg = "";
                                                                GlobalVariables.oCompany.GetLastError(out code, out msg);
                                                            }
                                                        }
                                                        else
                                                        {
                                                            if ((oMatrix.Columns.Item(colCode.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value!="")
                                                            {
                                                                table.Code = (i + 1).ToString();
                                                                table.Name = (i + 1).ToString();
                                                                table.UserFields.Fields.Item("U_dCode").Value = (oMatrix.Columns.Item(colCode.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value;
                                                                table.UserFields.Fields.Item("U_dName").Value = (oMatrix.Columns.Item(colName.UniqueID).Cells.Item(i + 1).Specific as SAPbouiCOM.EditText).Value;

                                                                if (table.Add() != 0)
                                                                {
                                                                    int code = -1;
                                                                    string msg = "";
                                                                    GlobalVariables.oCompany.GetLastError(out code, out msg);
                                                                }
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
                                            if (pVal.BeforeAction == false & pVal.ActionSuccess & frmPostions.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                                            {
                                                InitForm();
                                            }

                                            break;
                                        }


                                    case "fldgen":
                                        {
                                            if (pVal.BeforeAction == false)
                                            {
                                                frmPostions.PaneLevel = 1;
                                                frmPostions.Items.Item("fldgen").AffectsFormMode = false;
                                                frmPostions.Settings.MatrixUID = "matrix1";
                                            }

                                            break;
                                        }

                                    case "fldrul":
                                        {
                                            if (pVal.BeforeAction == false)
                                            {
                                                frmPostions.PaneLevel = 2;
                                                frmPostions.Items.Item("fldrul").AffectsFormMode = false;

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
                                            if (frmPostions.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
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
                                            if (frmPostions.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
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
                            (oMatrix.Columns.Item(colSrn.UniqueID).Cells.Item(oMatrix.VisualRowCount).Specific as SAPbouiCOM.EditText).Value = Convert.ToString(oMatrix.VisualRowCount);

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
                                            if (frmPostions.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
                                                frmPostions.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE;
                                            oMatrix.LoadFromDataSource();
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
                            if (frmPostions.Mode != SAPbouiCOM.BoFormMode.fm_FIND_MODE & EventInfo.BeforeAction == true)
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

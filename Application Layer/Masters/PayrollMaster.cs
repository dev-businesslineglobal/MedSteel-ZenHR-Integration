using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll
{
    public class PayrollMaster


    {

        private SAPbouiCOM.Form frmPayMaster;
        private SAPbouiCOM.DBDataSource oDBDSHeader, oDBDSDetail;
        private SAPbouiCOM.Matrix oMatrix;
        private SAPbouiCOM.Column colElType;
        public void LoadPayrollMaster()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmPayMaster, GlobalVariables.payrollmasterID, GlobalVariables.payrollmasterxml);
                frmPayMaster = EventHandler.oApplication.Forms.Item(GlobalVariables.payrollmasterID);
                oDBDSHeader = frmPayMaster.DataSources.DBDataSources.Item(0);
                oDBDSDetail = frmPayMaster.DataSources.DBDataSources.Item(1);
                oMatrix = frmPayMaster.Items.Item("matrix1").Specific;
                colElType = oMatrix.Columns.Item("colElType");
                colElType.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                colElType.DisplayDesc = true;
                DefineModesForFields();
                InitForm();
                frmPayMaster.EnableMenu("1293", true);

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
                frmPayMaster.Freeze(true);
                GlobalFunctions oFGN = new GlobalFunctions();
                frmPayMaster.PaneLevel = 1;
                SAPbobsCOM.Recordset rsetPayElement = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strQuery = @"SELECT ""Code"",""Name"",""U_EType"" FROM ""@OEMD"" WHERE ""U_Active"" = 'Y'";
                rsetPayElement.DoQuery(strQuery);
                for (int i = 0; i < rsetPayElement.RecordCount; i++)
                {
                    oDBDSDetail.SetValue("U_Payelm", i, rsetPayElement.Fields.Item("Code").Value);
                    oDBDSDetail.SetValue("U_Desc", i, rsetPayElement.Fields.Item("Name").Value);
                    oDBDSDetail.SetValue("U_ElType", i, rsetPayElement.Fields.Item("U_EType").Value);
                    oDBDSDetail.InsertRecord(i + 1);
                    rsetPayElement.MoveNext();
                }
                frmPayMaster.Items.Item("fldgen").AffectsFormMode = false;
                frmPayMaster.Settings.MatrixUID = "matrix1";
                oMatrix.LoadFromDataSource();

                frmPayMaster.Freeze(false);
                frmPayMaster.ActiveItem = "t_code";
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmPayMaster.Freeze(false);
            }
        }

        //public void RemoveMenuDisable()
        //{
        //    GlobalVariables.sQuery = "Declare @Palert Varchar(max) EXEC [@IND_Sp_MasterRemove] 'OPYE','" + frm.Items.Item("t_paycode").Specific.value + "' ,@Palert output select @Palert";
        //    SAPbobsCOM.Recordset rsetLve = oGFun.DoQuery(GlobalVariables.sQuery);
        //    if (rsetLve.RecordCount > 0)
        //    {
        //        string strresutl;
        //        strresutl = rsetLve.Fields.Item(0).Value.ToString();
        //        if (strresutl.Trim() != "0")
        //        {
        //            frmPayElement.EnableMenu("1283", false);
        //        }
        //        else
        //        {
        //            frmPayElement.EnableMenu("1283", true);
        //        }
        //    }
        //}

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

        public bool ValidateAll()
        {
            bool ValidateAllRet = false;
            try
            {
                if (frmPayMaster.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                {
                    //if (!GlobalVariables.oGFun.isDuplicate(frmECatogory.Items.Item("t_code").Specific, "@OEMD", "Code", "Element Code"))
                    //    return false;
                }

                //  if (frmPayMaster.Items.Item("t_Lctn").Specific.value.Equals(""))
                //  {
                //    GlobalVariables.oApplication.StatusBar.SetText("Description Should Not be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                //return ValidateAllRet;
                //    return ValidateAllRet;
                // }
                // If frmPayElement.Items.Item("t_glaccnt").Specific.value.Equals("") Then
                // oApplication.StatusBar.SetText("Expenses Account Should Not be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                // Exit Function
                // End If

                // If frmPayElement.Items.Item("t_intacc").Specific.value.Equals("") Then
                // oApplication.StatusBar.SetText("Interium Account Should Not be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                // Exit Function
                // End If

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
                            try
                            {
                                SAPbouiCOM.IChooseFromListEvent oCFLEvento = null;
                                oCFLEvento = ((SAPbouiCOM.IChooseFromListEvent)(pVal));
                                string sCFL_ID = null;
                                sCFL_ID = oCFLEvento.ChooseFromListUID;
                                SAPbouiCOM.Form oForm = null;
                                //oForm = oApplication.Forms.Item(FormUID);
                                //SAPbouiCOM.ChooseFromList oCFL = null;
                                //oCFL = oForm.ChooseFromLists.Item(sCFL_ID);
                                if (oCFLEvento.BeforeAction == false)
                                {
                                    SAPbouiCOM.DataTable oDataTable = null;
                                    oDataTable = oCFLEvento.SelectedObjects;
                                    string val = null;
                                    if (oDataTable != null)
                                    {
                                        val = System.Convert.ToString(oDataTable.GetValue(0, 0));
                                        if (pVal.ColUID == "colPayCode")
                                        {
                                            string aa = oDataTable.GetValue("Code", 0);
                                            for (int i = 0; i < this.oDBDSDetail.Size; i++)
                                            {
                                                if (aa == this.oDBDSDetail.GetValue("U_Payelm", i))
                                                {
                                                    EventHandler.oApplication.StatusBar.SetText("Element already exist.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                                    return;
                                                }
                                            }
                                            oDBDSDetail.SetValue("U_Payelm", pVal.Row - 1, oDataTable.GetValue("Code", 0));
                                            oDBDSDetail.SetValue("U_Desc", pVal.Row - 1, oDataTable.GetValue("Name", 0));
                                            oDBDSDetail.SetValue("U_ElType", pVal.Row - 1, oDataTable.GetValue("U_EType", 0));
                                            oDBDSDetail.InsertRecord(pVal.Row);
                                        }
                                        oMatrix.LoadFromDataSource();
                                    }
                                    if (frmPayMaster.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
                                        frmPayMaster.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE;
                                }
                                break;
                            }
                            catch (Exception ex)
                            {
                                EventHandler.oApplication.StatusBar.SetText("Choose From List Event Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                            finally
                            {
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
                                            if (pVal.BeforeAction == true & (frmPayMaster.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE | frmPayMaster.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE))
                                            {
                                                if (ValidateAll() == false)
                                                {
                                                    System.Media.SystemSounds.Asterisk.Play();
                                                    BubbleEvent = false;
                                                    return;
                                                    Environment.Exit(0);
                                                }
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
                                            if (pVal.BeforeAction == false & pVal.ActionSuccess & frmPayMaster.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                                            {
                                                InitForm();
                                            }

                                            break;
                                        }


                                    case "fldgen":
                                        {
                                            if (pVal.BeforeAction == false)
                                            {
                                                frmPayMaster.PaneLevel = 1;
                                                frmPayMaster.Items.Item("fldgen").AffectsFormMode = false;
                                                frmPayMaster.Settings.MatrixUID = "matrix1";
                                            }

                                            break;
                                        }

                                    case "fldrul":
                                        {
                                            if (pVal.BeforeAction == false)
                                            {
                                                frmPayMaster.PaneLevel = 2;
                                                frmPayMaster.Items.Item("fldrul").AffectsFormMode = false;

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
                                            if (frmPayMaster.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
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
                                            if (frmPayMaster.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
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
                                    bool flag = false;
                                    for (int i = 0; i < this.oDBDSDetail.Size; i++)
                                    {
                                        if (string.IsNullOrEmpty(Convert.ToString(this.oDBDSDetail.GetValue("U_Payelm", i))))
                                        {
                                            flag = true;
                                            break;
                                        }
                                    }
                                    if (flag == false)
                                    {
                                        oDBDSDetail.InsertRecord(this.oDBDSDetail.Size);
                                        oMatrix.LoadFromDataSource();
                                    }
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
                            //frmPayMaster.ActiveItem = "t_paycode";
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
                                            if (frmPayMaster.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
                                                frmPayMaster.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE;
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
                            if (frmPayMaster.Mode != SAPbouiCOM.BoFormMode.fm_FIND_MODE & EventInfo.BeforeAction == true)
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

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Net.Mail;
using System.Windows.Forms;
using System.IO;


namespace Payroll
{

   public class ElementMasterData
    {
        SAPbouiCOM.Form frmElement;        
        SAPbouiCOM.DBDataSource oDBDSHeader;
        public void LoadPayElement()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmElement, GlobalVariables.elementmasterID, GlobalVariables.elementmasterXML);
                frmElement = EventHandler.oApplication.Forms.Item(GlobalVariables.elementmasterID);
                oDBDSHeader = frmElement.DataSources.DBDataSources.Item(0);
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
                frmElement.Freeze(true);
                SAPbouiCOM.ComboBox cmbElementGroup = frmElement.Items.Item("cmbElGroup").Specific;
                cmbElementGroup.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                cmbElementGroup.Item.DisplayDesc = true;

                SAPbouiCOM.ComboBox cmbElementType = frmElement.Items.Item("cmbElType").Specific;
                cmbElementType.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                cmbElementType.Item.DisplayDesc = true;

                SAPbouiCOM.ComboBox cmbValueType = frmElement.Items.Item("cmbVlType").Specific;
                cmbValueType.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                cmbValueType.Item.DisplayDesc = true;

                SAPbouiCOM.ComboBox cmbPaidCategory = frmElement.Items.Item("cmbPCat").Specific;
                cmbPaidCategory.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                cmbPaidCategory.Item.DisplayDesc = true;

                SAPbouiCOM.ComboBox cmbCalcFrom = frmElement.Items.Item("cmbCalcFrm").Specific;
                cmbCalcFrom.ExpandType = SAPbouiCOM.BoExpandType.et_DescriptionOnly;
                cmbCalcFrom.Item.DisplayDesc = true;

                cmbCalcFrom.Select(0, SAPbouiCOM.BoSearchKey.psk_Index);

                frmElement.Freeze(false);
                frmElement.ActiveItem = "t_code";
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmElement.Freeze(false);
            }
            finally
            {
            }
        }

        public void DefineModesForFields()
        {
            try
            {
              //  frmElement.Items.Item("t_code").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 1, SAPbouiCOM.BoModeVisualBehavior.mvb_True);
            }
            // frmPayElement.Items.Item("t_paycode").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)
            // frmPayElement.Items.Item("t_name").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 2, SAPbouiCOM.BoModeVisualBehavior.mvb_True)
            // frmPayElement.Items.Item("t_name").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)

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
                if (frmElement.Items.Item("t_code").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Code Should Not be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return ValidateAllRet;
                }
                if (frmElement.Items.Item("t_name").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Description Should Not be Left Empty", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return ValidateAllRet;
                }
                if (frmElement.Items.Item("cmbElGroup").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Select Element Group", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return ValidateAllRet;
                }
                if (frmElement.Items.Item("cmbElType").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Select Element Type", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return ValidateAllRet;
                }
                if (frmElement.Items.Item("cmbVlType").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Select Value Type", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return ValidateAllRet;
                }
                if (frmElement.Items.Item("cmbPCat").Specific.value.Equals(""))
                {
                    EventHandler.oApplication.StatusBar.SetText("Select Paid Category", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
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
                    case SAPbouiCOM.BoEventTypes.et_CLICK:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "1":
                                        {
                                            if (pVal.BeforeAction == true & (frmElement.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE | frmElement.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE))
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
                                            if (pVal.BeforeAction == false & pVal.ActionSuccess & frmElement.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                                            {
                                               // InitForm();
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
                                    case "t_code":
                                    case "t_name":
                                        {
                                            if (frmElement.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
                                            {
                                                // Get the Serial Number Based On Series...
                                                //SAPbouiCOM.ComboBox oCmbSerial = frmElement.Items.Item("c_type").Specific;
                                                //SAPbouiCOM.ComboBox c_paidcat = frmElement.Items.Item("c_paidcat").Specific;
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
                                    case "c_series":
                                        {
                                            if (frmElement.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
                                            {
                                                // Get the Serial Number Based On Series...
                                                //SAPbouiCOM.ComboBox oCmbSerial = frmElement.Items.Item(pVal.ItemUID).Specific;
                                                //strSerialCode = oCmbSerial.Selected.Value;
                                                //long strDocNum = frmElement.BusinessObject.GetNextSerialNumber(strSerialCode, "PROD_COST");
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
                                                //SAPbouiCOM.ComboBox oCmbSerial = frmElement.Items.Item("c_type").Specific;
                                                //SAPbouiCOM.ComboBox c_paidcat = frmElement.Items.Item("c_paidcat").Specific;
                                                // oGFun.SetComboBoxValueRefresh(frmElement.Items.Item("c_payeleme").Specific, "EXEC [@INDSPL_PAYELEMENT_AdditionDedution] '" + oCmbSerial.Selected.Value + "','" + c_paidcat.Selected.Value + "'");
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

                                   // SAPbouiCOM.ComboBox oCmbSerial = frmElement.Items.Item("c_type").Specific;
                                   // SAPbouiCOM.ComboBox c_paidcat = frmElement.Items.Item("c_paidcat").Specific;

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
                            frmElement.ActiveItem = "t_code";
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

        public void RightClickEvent(ref SAPbouiCOM.ContextMenuInfo EventInfo, ref bool BubbleEvent)
        {
            try
            {
                switch (EventInfo.EventType)
                {
                    case SAPbouiCOM.BoEventTypes.et_RIGHT_CLICK:
                        {
                            if (frmElement.Mode != SAPbouiCOM.BoFormMode.fm_FIND_MODE & EventInfo.BeforeAction == true)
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


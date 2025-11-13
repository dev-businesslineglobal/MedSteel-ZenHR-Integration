using Microsoft.VisualBasic;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Diagnostics;
using System.Windows.Forms;
namespace Payroll
{

    //' <summary>
    //' SAP has set of different events For access the controls.
    //' In this module particularly using to control events.
    //' 1) Menu Event using for while the User choose the menus to select the patricular form 
    //' 2) Item Event using for to pass the event Function while user doing process
    //' 3) Form Data Event Using to Insert,Update,Delete data on Date Base 
    //' 4) Status Bar Event will be call when display message to user, message may be will come 
    //'    Warring or Error
    //' </summary>
    //' <remarks></remarks>

    static class EventHandler
    {

        #region " ... Common Variables For SAP ..."
        private static SAPbouiCOM.Application withEventsField_oApplication;
        public static SAPbouiCOM.Application oApplication
        {

            get { return withEventsField_oApplication; }
            //{ return oApplication; }
            set
            {
                if (withEventsField_oApplication != null)
                {
                    //  withEventsField_oApplication.LayoutKeyEvent -= oApplication_LayoutKeyEvent;
                    withEventsField_oApplication.MenuEvent -= oApplication_MenuEvent;
                    withEventsField_oApplication.AppEvent -= oApplication_AppEvent;
                    withEventsField_oApplication.ItemEvent -= oApplication_ItemEvent;
                    withEventsField_oApplication.FormDataEvent -= oApplication_FormDataEvent;
                    withEventsField_oApplication.StatusBarEvent -= oApplication_StatusBarEvent;
                    withEventsField_oApplication.RightClickEvent -= oApplication_RightClickEvent;
                }
                withEventsField_oApplication = value;
                if (withEventsField_oApplication != null)
                {
                    // withEventsField_oApplication.LayoutKeyEvent += oApplication_LayoutKeyEvent;
                    withEventsField_oApplication.MenuEvent += oApplication_MenuEvent;
                    withEventsField_oApplication.AppEvent += oApplication_AppEvent;
                    withEventsField_oApplication.ItemEvent += oApplication_ItemEvent;
                    withEventsField_oApplication.FormDataEvent += oApplication_FormDataEvent;
                    withEventsField_oApplication.StatusBarEvent += oApplication_StatusBarEvent;
                    withEventsField_oApplication.RightClickEvent += oApplication_RightClickEvent;
                }
            }




        }
        #endregion

        #region " ... 1) Menu Event ..."
        private static void oApplication_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if ((pVal.BeforeAction == true))
                {
                    switch (pVal.MenuUID)
                    {
                        case "1284":


                            break;
                        case "1283":

                            break;
                        case "1293":
                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.payrollmasterID)
                            {
                                GlobalVariables.oPayrollMaster.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }

                            break;
                    }
                }
                if ((pVal.BeforeAction == false))
                {
                    switch (pVal.MenuUID)
                    {

                        case "1282":
                        case "1281":
                        case "1292":
                        case "1293":
                        case "1287":
                        case "519":
                        case "1284":
                        case "1286":
                        case "1288":
                        case "1289":
                        case "1290":
                        case "1291":
                                
                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.payrollmasterID)
                            {
                                GlobalVariables.oPayrollMaster.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }
                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.DepartmentID)
                            {
                                GlobalVariables.oDepartment.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }
                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.PostionsID)
                            {
                                GlobalVariables.oPostions.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }
                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.elementmasterID)
                            {
                                GlobalVariables.oElementMaster.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }

                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.payrolprocessID)
                            {
                                GlobalVariables.oPayrolProcess.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }
                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.payrolpaymentID)
                            {
                                GlobalVariables.oPayrolPayment.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }
                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.gldeterminationID)
                            {
                                GlobalVariables.oGldetermination.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }
                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.glID)
                            {
                                GlobalVariables.oGL.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }
                            if (GlobalVariables.oForm.UniqueID == GlobalVariables.elementtransactionID)
                            {
                                GlobalVariables.oElementTransaction.MenuEvent(ref pVal, ref BubbleEvent);
                                break;
                            }


                            break;

                    }
                }
                if ((pVal.BeforeAction == false))
                {
                  if (pVal.MenuUID == GlobalVariables.elementmasterID)
                    {

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.elementmasterID))
                            {
                                oApplication.Forms.Item(GlobalVariables.elementmasterID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.elementmasterID).Select();
                            }
                            else
                            {
                                GlobalVariables.oElementMaster.LoadPayElement();
                            }
                        }
                    if (pVal.MenuUID == GlobalVariables.DepartmentID)
                    {

                        if (GlobalVariables.oGFun.FormExist(GlobalVariables.DepartmentID))
                        {
                            oApplication.Forms.Item(GlobalVariables.DepartmentID).Visible = true;
                            oApplication.Forms.Item(GlobalVariables.DepartmentID).Select();
                        }
                        else
                        {
                            GlobalVariables.oDepartment.LoadDepartments();
                        }
                    }

                    if (pVal.MenuUID == GlobalVariables.oConfigID)
                    {

                        if (GlobalVariables.oGFun.FormExist(GlobalVariables.oConfigID))
                        {
                            oApplication.Forms.Item(GlobalVariables.oConfigID).Visible = true;
                            oApplication.Forms.Item(GlobalVariables.oConfigID).Select();
                        }
                        else
                        {
                            GlobalVariables.oConfig.LoadConfiguration();
                        }
                    }
                    if (pVal.MenuUID == GlobalVariables.payrollmasterID)
                    {
                        {

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.payrollmasterID))
                            {
                                oApplication.Forms.Item(GlobalVariables.payrollmasterID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.payrollmasterID).Select();
                            }
                            else
                            {
                                GlobalVariables.oPayrollMaster.LoadPayrollMaster();
                            }
                        }
                     
                    }
                    if (pVal.MenuUID == GlobalVariables.PostionsID)
                    {
                        {

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.PostionsID))
                            {
                                oApplication.Forms.Item(GlobalVariables.PostionsID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.PostionsID).Select();
                            }
                            else
                            {
                                GlobalVariables.oPostions.LoadPositions();
                            }
                        }

                    }
                    if (pVal.MenuUID == GlobalVariables.salarybrID)
                    {
                      

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.salarybrID))
                            {
                                oApplication.Forms.Item(GlobalVariables.salarybrID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.salarybrID).Select();
                            }
                            else
                            {
                                GlobalVariables.oSalaryBR.LoadSalaryBR();
                            }
                       
                    }

                    if (pVal.MenuUID == GlobalVariables.payrolprocessID)
                    {
                        {

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.payrolprocessID))
                            {
                                oApplication.Forms.Item(GlobalVariables.payrolprocessID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.payrolprocessID).Select();
                            }
                            else
                            {
                                GlobalVariables.oPayrolProcess.LoadPayrolProcess();
                            }
                        }

                    
                    }
                    if (pVal.MenuUID == GlobalVariables.glID)
                    {
                        {

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.glID))
                            {
                                oApplication.Forms.Item(GlobalVariables.glID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.glID).Select();
                            }
                            else
                            {
                                GlobalVariables.oGL.LoadPayrollGL();
                            }
                        }
                    }

                    if (pVal.MenuUID == GlobalVariables.elementtransactionID)
                    {
                       
                     

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.elementtransactionID))
                            {
                                oApplication.Forms.Item(GlobalVariables.elementtransactionID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.elementtransactionID).Select();
                            }
                            else
                            {
                                GlobalVariables.oElementTransaction.LoadElementTransactions();
                            }
                        
                    
                    }

                    if (pVal.MenuUID == GlobalVariables.payrolpaymentID)
                    {
                        {

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.payrolpaymentID))
                            {
                                oApplication.Forms.Item(GlobalVariables.payrolpaymentID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.payrolpaymentID).Select();
                            }
                            else
                            {
                                GlobalVariables.oPayrolPayment.LoadPayrolPayment();
                            }
                        }
                   
                    }

                    if (pVal.MenuUID == GlobalVariables.uploaddataID)
                    {
                        {

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.uploaddataID))
                            {
                                oApplication.Forms.Item(GlobalVariables.uploaddataID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.uploaddataID).Select();
                            }
                            else
                            {
                                GlobalVariables.oUploadData.LoadUploadData();
                            }
                        }

                    }


                    if (pVal.MenuUID == GlobalVariables.gldeterminationID)
                    {
                        //if (ValidLicensevalues)
                        {

                            if (GlobalVariables.oGFun.FormExist(GlobalVariables.gldeterminationID))
                            {
                                oApplication.Forms.Item(GlobalVariables.gldeterminationID).Visible = true;
                                oApplication.Forms.Item(GlobalVariables.gldeterminationID).Select();
                            }
                            else
                            {
                                GlobalVariables.oGldetermination.LoadGLDeterminationDetail();
                            }
                        }
                      
                    }

                    GlobalVariables.oForm = oApplication.Forms.ActiveForm;
                    if ((pVal.MenuUID == "526"))
                    {
                        GlobalVariables.oCompany.Disconnect();
                        oApplication.StatusBar.SetText((GlobalVariables.addonName + " AddOn is DisConnected . . ."), SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                    }
                }
            }
            catch (Exception ex)
            {
                oApplication.StatusBar.SetText(("EventHandler.cs - Menu Event Failed : " + ex.Message), SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);

            }
        }
        #endregion

        #region Application Events
        private static void oApplication_AppEvent(SAPbouiCOM.BoAppEventTypes EventType)
        {
            try
            {
                switch (EventType)
                {
                    case SAPbouiCOM.BoAppEventTypes.aet_CompanyChanged:
                    case SAPbouiCOM.BoAppEventTypes.aet_LanguageChanged:
                    case SAPbouiCOM.BoAppEventTypes.aet_ServerTerminition:
                    case SAPbouiCOM.BoAppEventTypes.aet_ShutDown:
                        System.Windows.Forms.Application.Exit();
                        break;
                }

            }
            catch (Exception ex)
            {
                oApplication.StatusBar.SetText("Application Event Failed: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }
        #endregion

        #region " ... 2) Item Event ..."
        private static void oApplication_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                if (pVal.FormUID == GlobalVariables.oConfigID)
                {
                    GlobalVariables.oConfig.ItemEvent(GlobalVariables.oConfigID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.elementmasterID)
                {
                    GlobalVariables.oElementMaster.ItemEvent(GlobalVariables.elementmasterID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.DepartmentID)
                {
                    GlobalVariables.oDepartment.ItemEvent(GlobalVariables.DepartmentID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.payrollmasterID)
                {
                   GlobalVariables.oPayrollMaster.ItemEvent(GlobalVariables.payrollmasterID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.elementtransactionID)
                {
                    GlobalVariables.oElementTransaction.ItemEvent(GlobalVariables.elementtransactionID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.payrolprocessID)
                {
                    GlobalVariables.oPayrolProcess.ItemEvent(GlobalVariables.payrolprocessID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.payrolpaymentID)
                {
                    GlobalVariables.oPayrolPayment.ItemEvent(GlobalVariables.payrolpaymentID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.gldeterminationID)
                {
                    GlobalVariables.oGldetermination.ItemEvent(GlobalVariables.gldeterminationID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.glID)
                {
                    GlobalVariables.oGL.ItemEvent(GlobalVariables.glID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.PostionsID)
                {
                    GlobalVariables.oPostions.ItemEvent(GlobalVariables.PostionsID, ref pVal, ref BubbleEvent);
                }
                if (pVal.FormUID == GlobalVariables.uploaddataID)
                {
                    GlobalVariables.oUploadData.ItemEvent(GlobalVariables.uploaddataID, ref pVal, ref BubbleEvent);
                }
            }

            catch (Exception ex)
            {
                oApplication.StatusBar.SetText(("Item Event Failed : " + ex.Message), SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }
        #endregion

        #region " ... 3) FormDataEvent ..."
        private static void oApplication_FormDataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {


                if (BusinessObjectInfo.FormUID == GlobalVariables.payrollmasterID)
                {
                   GlobalVariables.oPayrollMaster.FormDataEvent(ref BusinessObjectInfo, ref BubbleEvent);
                }

                
                
                if (BusinessObjectInfo.FormUID == GlobalVariables.payrolprocessID)
                {
                    GlobalVariables.oPayrolProcess.FormDataEvent(ref BusinessObjectInfo, ref BubbleEvent);
                }
                
                if (BusinessObjectInfo.FormUID == GlobalVariables.payrolpaymentID)
                {
                    GlobalVariables.oPayrolPayment.FormDataEvent(ref BusinessObjectInfo, ref BubbleEvent);
                }
                /*
                if (BusinessObjectInfo.FormUID == GlobalVariables.paymentID)
                {
                    GlobalVariables.oPayments.FormDataEvent(ref BusinessObjectInfo, ref BubbleEvent);
                }
                */
                //if (BusinessObjectInfo.FormUID == GlobalVariables.gldeterminationID)
                //{
                //    GlobalVariables.oGLDetermination.FormDataEvent(ref BusinessObjectInfo, ref BubbleEvent);

         
            }
            catch (Exception ex)
            {
                oApplication.StatusBar.SetText(("Form DataEvent Failed : " + ex.Message), SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
            finally
            {
            }
        }
        #endregion

        #region " ... 4) Status Bar Event ..."
        public static void oApplication_StatusBarEvent(string Text, SAPbouiCOM.BoStatusBarMessageType MessageType)
        {
            try
            {
                if (MessageType == SAPbouiCOM.BoStatusBarMessageType.smt_Warning | MessageType == SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                {
                    System.Media.SystemSounds.Asterisk.Play();
                }
            }
            catch (Exception ex)
            {
                oApplication.StatusBar.SetText(GlobalVariables.addonName + " StatusBarEvent Event Failed : " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
            finally
            {
            }
        }
        #endregion

        #region " ... 5) Set Event Filter ..."
        public static void SetEventFilter()
        {
            try
            {
            }
            catch (Exception ex)
            {
                oApplication.StatusBar.SetText(ex.Message);
            }
            finally
            {
            }
        }
        #endregion

        #region " ... 6) Right Click Event ..."
        private static void oApplication_RightClickEvent(ref SAPbouiCOM.ContextMenuInfo eventInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
              

                if (eventInfo.FormUID == GlobalVariables.payrollmasterID)
                {
                    GlobalVariables.oPayrollMaster.RightClickEvent(ref eventInfo, ref BubbleEvent);
                }
   
                if (eventInfo.FormUID == GlobalVariables.payrolprocessID)
                {
                    GlobalVariables.oPayrolProcess.RightClickEvent(ref eventInfo, ref BubbleEvent);
                }
                if (eventInfo.FormUID == GlobalVariables.payrolpaymentID)
                {
                    GlobalVariables.oPayrolPayment.RightClickEvent(ref eventInfo, ref BubbleEvent);
                }
                if (eventInfo.FormUID == GlobalVariables.glID)
                {
                    GlobalVariables.oGL.RightClickEvent(ref eventInfo, ref BubbleEvent);
                }
            }
            catch (Exception ex)
            {
                oApplication.StatusBar.SetText((GlobalVariables.addonName + (" : Right Click Event Failed : " + ex.Message)), SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
            finally
            {
            }
        }

        #endregion


    }

}

using Microsoft.VisualBasic;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Diagnostics;
using System.Windows.Forms;
using System.Reflection;
using System.IO;
using SAPbouiCOM;
using System.Security.Cryptography;
using System.Text;
using Newtonsoft.Json.Linq;
using Newtonsoft.Json;
using Payroll.Models;
using System.IdentityModel.Tokens.Jwt;
using System.Linq;
using System.Text.RegularExpressions;
using System.Net.Http;
using System.Threading.Tasks;
using System.Net.Http.Headers;
using Payroll.Application_Layer.Transactions;
using System.Net;
using Microsoft.Office.Interop.Excel;
using System.Resources;

namespace Payroll
{
    //Imports System.IO.StreamReade
    /// <summary>
    /// Globally whatever Function and method do you want define here 
    /// We can use any class and module from here  
    /// </summary>
    /// <remarks></remarks>
    
    public class GlobalFunctions
	{
		#region " ...  Common For Company ..."
		public void AddXML(string pathstr)
		{
			try {
				System.Xml.XmlDocument xmldoc = new System.Xml.XmlDocument();
                string[] abc = Assembly.GetExecutingAssembly().GetManifestResourceNames();

                System.IO.Stream stream = System.Reflection.Assembly.GetExecutingAssembly().GetManifestResourceStream("Payroll." + pathstr);
				System.IO.StreamReader streamreader = new System.IO.StreamReader(stream, true);
				xmldoc.LoadXml(streamreader.ReadToEnd());
				streamreader.Close();
				EventHandler.oApplication.LoadBatchActions(xmldoc.InnerXml);
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText("AddXML Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
			} finally {
			}
		}
		public bool FormExist(string FormID)
		{
			bool functionReturnValue = false;
			functionReturnValue = false;
			foreach (SAPbouiCOM.Form uid in EventHandler.oApplication.Forms) {
				if (uid.UniqueID == FormID) {
					functionReturnValue = true;
					return functionReturnValue;
				}
			}
			if (functionReturnValue) {
				EventHandler.oApplication.Forms.Item(FormID).Visible = true;
				EventHandler.oApplication.Forms.Item(FormID).Select();
			}
			return functionReturnValue;
		}
		public int ConnectionContext()
		{
			int functionReturnValue = 0;
			try {
				int strErrorCode ;
				if (GlobalVariables.oCompany.Connected == true)
					GlobalVariables.oCompany.Disconnect();

				EventHandler.oApplication.StatusBar.SetText("Connecting " + GlobalVariables.addonName + " Addon With The Company..........      Please Wait ..........", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
				strErrorCode = GlobalVariables.oCompany.Connect();
				functionReturnValue = strErrorCode;

				dynamic a = GlobalVariables.oCompany.GetLastErrorDescription();
				dynamic b = GlobalVariables.oCompany.GetLastErrorCode();


				if (strErrorCode == 0) {
					EventHandler.oApplication.StatusBar.SetText("ADDON for  " + GlobalVariables.addonName + " Module - Connection Established  !!! ", SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
					System.Media.SystemSounds.Asterisk.Play();
				} else {
					EventHandler.oApplication.StatusBar.SetText("Failed To Connect, Please Check The License Configuration....." + GlobalVariables.oCompany.GetLastErrorDescription(), SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
				}
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText(ex.Message);
			} finally {
			}
			return functionReturnValue;
		}
		public int CookieConnect()
		{
			int functionReturnValue = 0;
			try {
				string strCkie = null;
				string strContext = null;
				GlobalVariables.oCompany = new SAPbobsCOM.Company();
				Debug.Print(GlobalVariables.oCompany.CompanyDB);
				strCkie = GlobalVariables.oCompany.GetContextCookie();
				strContext = EventHandler.oApplication.Company.GetConnectionContext(strCkie);
				functionReturnValue = GlobalVariables.oCompany.SetSboLoginContext(strContext);
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText(ex.Message);
			} finally {
			}
			return functionReturnValue;
		}
		public void SetApplication()
		{
			try {
                SAPbouiCOM.SboGuiApi oGUI = null;
                oGUI= new SAPbouiCOM.SboGuiApi();
				oGUI.AddonIdentifier = "";
                //Connection String Coming from project debug properties
                string ConnectionString = Environment.GetCommandLineArgs().GetValue(1).ToString();
                oGUI.Connect(ConnectionString);
				EventHandler.oApplication = oGUI.GetApplication();
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText(ex.Message);
            } finally {
			}
		}
        #endregion

        #region " ... Menu Creation ..."

        public void LoadXML(SAPbouiCOM.Form Form, string FormId, string FormXML)
        {
            try
            {
                AddXML(FormXML);
                Form = EventHandler.oApplication.Forms.Item(FormId);
                Form.Select();
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("LoadXML Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }

        #endregion

        #region " ... Common For Data Base Creation ...   "
        public bool UDOExists(string code)
        {
            GC.Collect();
            SAPbobsCOM.UserObjectsMD v_UDOMD = null;
            bool v_ReturnCode = false;
            v_UDOMD = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserObjectsMD);
            v_ReturnCode = v_UDOMD.GetByKey(code);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(v_UDOMD);
            v_UDOMD = null;
            return v_ReturnCode;
        }

        public bool CreateTable(string TableName, string TableDesc, SAPbobsCOM.BoUTBTableType TableType)
        {
            bool functionReturnValue = false;
            functionReturnValue = false;
            long v_RetVal = 0;
            int v_ErrCode = 0;
            string v_ErrMsg = "";
            try
            {
                if (!this.TableExists(TableName))
                {
                    SAPbobsCOM.UserTablesMD v_UserTableMD = null;
                    EventHandler.oApplication.StatusBar.SetText("Creating Table " + TableName + " ...................", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                    v_UserTableMD = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables);
                    v_UserTableMD.TableName = TableName;
                    v_UserTableMD.TableDescription = TableDesc;
                    v_UserTableMD.TableType = TableType;
                    v_RetVal = v_UserTableMD.Add();
                    if (v_RetVal != 0)
                    {
                        GlobalVariables.oCompany.GetLastError(out v_ErrCode, out v_ErrMsg);
                        EventHandler.oApplication.StatusBar.SetText("Failed to Create Table " + TableDesc + v_ErrCode + " " + v_ErrMsg, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(v_UserTableMD);
                        v_UserTableMD = null;
                        return false;
                    }
                    else
                    {
                        EventHandler.oApplication.StatusBar.SetText("[" + TableName + "] - " + TableDesc + " Created Successfully!!!", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(v_UserTableMD);
                        v_UserTableMD = null;
                        return true;
                    }
                }
                else
                {
                    GC.Collect();
                    return false;
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(GlobalVariables.addonName + ":> " + ex.Message + " @ " + ex.Source);
            }
            return functionReturnValue;
        }

        

        public bool ColumnExists(string TableName, string FieldID)
        {
            try
            {
                SAPbobsCOM.Recordset rs = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                bool oFlag = true;
                rs.DoQuery("Select 1 from CUFD Where \"TableID\"='" + Strings.Trim(TableName) + "' and \"AliasID\"='" + Strings.Trim(FieldID) + "'");
                if (rs.EoF)
                    oFlag = false;
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                rs = null;
                GC.Collect();
                return oFlag;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(ex.Message);
                return false;
            }
        }

        public bool UDFExists(string TableName, string FieldID)
        {
            try
            {
                SAPbobsCOM.Recordset rs = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                bool oFlag = true;
                rs.DoQuery("Select 1 from CUFD Where \"TableID\"='" + Strings.Trim(TableName) + "' and \"AliasID\"='" + Strings.Trim(FieldID) + "'");
                if (rs.EoF)
                    oFlag = false;
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                rs = null;
                GC.Collect();
                return oFlag;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(ex.Message);
                return false;
            }
        }

        public bool ValueExists(string TableName, string FieldID,string Value)
        {
            try
            {
                SAPbobsCOM.Recordset rs = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                bool oFlag = true;
                rs.DoQuery("Select 1 from \""+TableName+"\" Where \""+FieldID+"\"=" + "'"+Value+"'");
                if (rs.EoF)
                    oFlag = false;
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                rs = null;
                GC.Collect();
                return oFlag;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(ex.Message);
                return false;
            }
        }
        public bool TableExists(string TableName)
        {
            SAPbobsCOM.UserTablesMD oTables = null;
            bool oFlag = false;
            oTables = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables);
            oFlag = oTables.GetByKey(TableName);
            System.Runtime.InteropServices.Marshal.ReleaseComObject(oTables);
            return oFlag;
        }

        public  void CheckAndCreateDefaultUserFieldwithSystemTable(string TableName, string fieldName, string desc, SAPbobsCOM.BoFieldTypes type, SAPbobsCOM.BoFldSubTypes subType, int size, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum LinkedTable)
        {
            int nbres = 0;
            if (!this.ColumnExists(TableName, fieldName))
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                SAPbobsCOM.UserFieldsMD myUserFieldsMD = (SAPbobsCOM.UserFieldsMD)GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields);
                myUserFieldsMD.Name = fieldName;
                myUserFieldsMD.TableName = TableName;
                myUserFieldsMD.Description = desc;
                myUserFieldsMD.Type = type;

                if (type == SAPbobsCOM.BoFieldTypes.db_Alpha || type == SAPbobsCOM.BoFieldTypes.db_Numeric)
                {
                    if (size > 0 && type == SAPbobsCOM.BoFieldTypes.db_Alpha)
                        myUserFieldsMD.Size = size;
                    myUserFieldsMD.EditSize = size;
                }
                myUserFieldsMD.SubType = subType;
                myUserFieldsMD.LinkedSystemObject = LinkedTable;


                int res = myUserFieldsMD.Add();
                if (res != 0)
                EventHandler.oApplication.StatusBar.SetText("Failed to add UserField masterid" + GlobalVariables.v_ErrCode + " " + GlobalVariables.v_ErrMsg, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(myUserFieldsMD);
                GC.WaitForPendingFinalizers();
                GC.Collect();

            }
        }

        public bool CreateUserFields(string TableName, string FieldName, string FieldDescription, SAPbobsCOM.BoFieldTypes type, int size = 0, SAPbobsCOM.BoFldSubTypes subType = SAPbobsCOM.BoFldSubTypes.st_None, string LinkedTable = "", string DefaultValue = "")
        {
            try
            {
                if (TableName.StartsWith("@") == true)
                {
                    if (!this.ColumnExists(TableName, FieldName))
                    {
                        SAPbobsCOM.UserFieldsMD v_UserField = null;
                        v_UserField = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields);
                        v_UserField.TableName = TableName;
                        v_UserField.Name = FieldName;
                        v_UserField.Description = FieldDescription;
                        v_UserField.Type = type;
                        if (type != SAPbobsCOM.BoFieldTypes.db_Date)
                        {
                            if (type != SAPbobsCOM.BoFieldTypes.db_Numeric)
                            {
                                if (size != 0)
                                {
                                    v_UserField.Size = size;
                                }
                            }
                            else
                            {
                                v_UserField.EditSize = size;
                            }
                          }
                        if (subType != SAPbobsCOM.BoFldSubTypes.st_None)
                        {
                            v_UserField.SubType = subType;
                        }
                        if (!string.IsNullOrEmpty(LinkedTable))
                            v_UserField.LinkedTable = LinkedTable;
                        if (!string.IsNullOrEmpty(DefaultValue))
                            v_UserField.DefaultValue = DefaultValue;

                        GlobalVariables.v_RetVal = v_UserField.Add();
                        if (GlobalVariables.v_RetVal != 0)
                        {
                            GlobalVariables.oCompany.GetLastError(out GlobalVariables.v_ErrCode, out GlobalVariables.v_ErrMsg);
                            EventHandler.oApplication.StatusBar.SetText("Failed to add UserField masterid" + GlobalVariables.v_ErrCode + " " + GlobalVariables.v_ErrMsg, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            System.Runtime.InteropServices.Marshal.ReleaseComObject(v_UserField);
                            v_UserField = null;
                            return false;
                        }
                        else
                        {
                            EventHandler.oApplication.StatusBar.SetText("[" + TableName + "] - " + FieldDescription + " added successfully!!!", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            System.Runtime.InteropServices.Marshal.ReleaseComObject(v_UserField);
                            v_UserField = null;
                            return true;
                        }
                    }
                    else
                    {
                        return false;
                    }
                }

                if (TableName.StartsWith("@") == false)
                {
                    if (!this.UDFExists(TableName, FieldName))
                    {
                        SAPbobsCOM.UserFieldsMD v_UserField = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields);
                        v_UserField.TableName = TableName;
                        v_UserField.Name = FieldName;
                        v_UserField.Description = FieldDescription;
                        v_UserField.Type = type;
                        if (type != SAPbobsCOM.BoFieldTypes.db_Date)
                        {
                            if (size != 0)
                            {
                                v_UserField.Size = size;
                            }
                        }
                        if (subType != SAPbobsCOM.BoFldSubTypes.st_None)
                        {
                            v_UserField.SubType = subType;
                        }
                        if (!string.IsNullOrEmpty(LinkedTable))
                            v_UserField.LinkedTable = LinkedTable;
                        GlobalVariables.v_RetVal = v_UserField.Add();
                        if (GlobalVariables.v_RetVal != 0)
                        {
                            GlobalVariables.oCompany.GetLastError(out GlobalVariables.v_ErrCode, out GlobalVariables.v_ErrMsg);
                            EventHandler.oApplication.StatusBar.SetText("Failed to add UserField " + FieldDescription + " - " + GlobalVariables.v_ErrCode + " " + GlobalVariables.v_ErrMsg, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            System.Runtime.InteropServices.Marshal.ReleaseComObject(v_UserField);
                            v_UserField = null;
                            return false;
                        }
                        else
                        {
                            EventHandler.oApplication.StatusBar.SetText(" & TableName & - " + FieldDescription + " added successfully!!!", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            System.Runtime.InteropServices.Marshal.ReleaseComObject(v_UserField);
                            v_UserField = null;
                            return true;
                        }

                    }
                    else
                    {
                        return false;
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
                return false;
            }
        }
        public bool RegisterUDO(string UDOCode, string UDOName, SAPbobsCOM.BoUDOObjType UDOType, string[,] FindField, SAPbobsCOM.BoYesNoEnum CanDelete, string UDOHTableName, string UDODTableName = "", string ChildTable = "", string ChildTable1 = "", string ChildTable2 = "", string ChildTable3 = "",
        string ChildTable4 = "", string ChildTable5 = "", string ChildTable6 = "", string ChildTable7 = "", string ChildTable8 = "", string ChildTable9 = "", SAPbobsCOM.BoYesNoEnum LogOption = SAPbobsCOM.BoYesNoEnum.tNO)
        {
            bool functionReturnValue = false;
            bool ActionSuccess = false;
            try
            {
                functionReturnValue = false;
                SAPbobsCOM.UserObjectsMD v_udoMD = null;
                v_udoMD = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserObjectsMD);
                v_udoMD.CanCancel = SAPbobsCOM.BoYesNoEnum.tYES;
                v_udoMD.CanClose = SAPbobsCOM.BoYesNoEnum.tYES;
                v_udoMD.CanCreateDefaultForm = SAPbobsCOM.BoYesNoEnum.tNO;
                v_udoMD.CanDelete = CanDelete;//SAPbobsCOM.BoYesNoEnum.tNO;
                v_udoMD.CanFind = SAPbobsCOM.BoYesNoEnum.tYES;
                v_udoMD.CanLog = SAPbobsCOM.BoYesNoEnum.tYES;
                v_udoMD.CanYearTransfer = SAPbobsCOM.BoYesNoEnum.tNO;
                v_udoMD.ManageSeries = SAPbobsCOM.BoYesNoEnum.tYES;
                v_udoMD.Code = UDOCode;
                v_udoMD.Name = UDOName;
                v_udoMD.TableName = UDOHTableName;
                v_udoMD.CanCreateDefaultForm = SAPbobsCOM.BoYesNoEnum.tYES;
                if (!string.IsNullOrEmpty(UDODTableName))
                {
                    v_udoMD.ChildTables.TableName = UDODTableName;
                    v_udoMD.ChildTables.Add();
                }

                if (!string.IsNullOrEmpty(ChildTable))
                {
                    v_udoMD.ChildTables.TableName = ChildTable;
                    v_udoMD.ChildTables.Add();
                }
                if (!string.IsNullOrEmpty(ChildTable1))
                {
                    v_udoMD.ChildTables.TableName = ChildTable1;
                    v_udoMD.ChildTables.Add();
                }
                if (!string.IsNullOrEmpty(ChildTable2))
                {
                    v_udoMD.ChildTables.TableName = ChildTable2;
                    v_udoMD.ChildTables.Add();
                }
                if (!string.IsNullOrEmpty(ChildTable3))
                {
                    v_udoMD.ChildTables.TableName = ChildTable3;
                    v_udoMD.ChildTables.Add();
                }
                if (!string.IsNullOrEmpty(ChildTable4))
                {
                    v_udoMD.ChildTables.TableName = ChildTable4;
                    v_udoMD.ChildTables.Add();
                }
                if (!string.IsNullOrEmpty(ChildTable5))
                {
                    v_udoMD.ChildTables.TableName = ChildTable5;
                    v_udoMD.ChildTables.Add();
                }
                if (!string.IsNullOrEmpty(ChildTable6))
                {
                    v_udoMD.ChildTables.TableName = ChildTable6;
                    v_udoMD.ChildTables.Add();
                }
                if (!string.IsNullOrEmpty(ChildTable7))
                {
                    v_udoMD.ChildTables.TableName = ChildTable7;
                    v_udoMD.ChildTables.Add();
                }
                if (!string.IsNullOrEmpty(ChildTable8))
                {
                    v_udoMD.ChildTables.TableName = ChildTable8;
                    v_udoMD.ChildTables.Add();
                }
                if (!string.IsNullOrEmpty(ChildTable9))
                {
                    v_udoMD.ChildTables.TableName = ChildTable9;
                    v_udoMD.ChildTables.Add();
                }

                //if (LogOption == SAPbobsCOM.BoYesNoEnum.tYES)
                //{
                //    v_udoMD.CanLog = SAPbobsCOM.BoYesNoEnum.tYES;
                //    v_udoMD.LogTableName = "A" + UDOHTableName;
                //}
                v_udoMD.ObjectType = UDOType;
                for (Int16 i = 0; i <= FindField.GetLength(0) - 1; i++)
                {
                    if (i > 0)
                        v_udoMD.FindColumns.Add();
                    v_udoMD.FindColumns.ColumnAlias = FindField[i, 0];
                    v_udoMD.FindColumns.ColumnDescription = FindField[i, 1];
                }
                int a = v_udoMD.Add();
                if (a == 0)
                {
                    functionReturnValue = true;
                    if (GlobalVariables.oCompany.InTransaction)
                        GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                    EventHandler.oApplication.StatusBar.SetText("Successfully Registered UDO >" + UDOCode + ">" + UDOName + " >" + GlobalVariables.oCompany.GetLastErrorDescription(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                }
                else
                {
                    EventHandler.oApplication.StatusBar.SetText("Failed to Register UDO >" + UDOCode + ">" + UDOName + " >" + GlobalVariables.oCompany.GetLastErrorDescription(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    MessageBox.Show(GlobalVariables.oCompany.GetLastErrorDescription());
                    functionReturnValue = false;
                }
                System.Runtime.InteropServices.Marshal.ReleaseComObject(v_udoMD);
                v_udoMD = null;
                GC.Collect();
                if (ActionSuccess == false & GlobalVariables.oCompany.InTransaction)
                    GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
            }
            catch (Exception)
            {
                if (GlobalVariables.oCompany.InTransaction)
                    GlobalVariables.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
            }
            return functionReturnValue;
        }
        #endregion

        #region "       Functions  & Methods            "
        public bool OpenReport(String ReportName,string DocNum)
        {
            bool functionReturnValue = false;
            try
            {
                String ReportData = string.Format("SELECT [MenuUID] FROM OCMN where [Name] = '" + ReportName + "'").Replace("[", "\"").Replace("]", "\"");
                SAPbobsCOM.Recordset ReportRec = GlobalVariables.oGFun.DoQuery(ReportData);
                if (ReportRec.RecordCount == 0)
                {
                    EventHandler.oApplication.StatusBar.SetText("Report is not available in system: ", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    return false;
                }
                else if (ReportRec.RecordCount != 0)
                {
                    String menuid = ReportRec.Fields.Item("MenuUID").Value;
                    EventHandler.oApplication.ActivateMenuItem(menuid);
                    SAPbouiCOM.Form oForm = EventHandler.oApplication.Forms.ActiveForm;
                    if (DocNum != "") { 
                    oForm.Items.Item("1000003").Specific.Value = DocNum;
                    oForm.Items.Item("1").Click();
                    oForm.Visible = false;
                    }
                    functionReturnValue = true;
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
                functionReturnValue = false;
            }
            finally
            {
            }
            return functionReturnValue;
        }
        public string GetServerDate()
		{
			try {
				SAPbobsCOM.SBObob rsetBob = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoBridge);
				SAPbobsCOM.Recordset rsetServerDate = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

				rsetServerDate = rsetBob.Format_StringToDate(EventHandler.oApplication.Company.ServerDate);

				return Convert.ToDateTime(rsetServerDate.Fields.Item(0).Value).ToString("yyyyMMdd");

			} catch (Exception ex) {
				GlobalVariables.oGFun.StatusBarErrorMsg("Get Server Date Function Failed : " + ex.Message);
				return "";
			} finally {
			}
		}
		public SAPbobsCOM.Recordset DoQuery(string strSql)
		{
			try {
				SAPbobsCOM.Recordset rsetCode = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
				rsetCode.DoQuery(strSql);
				return rsetCode;
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText("Execute Query Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
				return null;
			} finally {
			}
		}

        public bool isValidFrAndToDate(string FrDate, string ToDate)
        {
            try
            {
                SAPbobsCOM.Recordset rsetDate = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strQuery = @"Select case when To_DATE('" + FrDate + "') <= To_DATE('" + ToDate + "') Then 'True' else 'False' End from DUMMY";
                rsetDate.DoQuery(strQuery);
                return Convert.ToBoolean(rsetDate.Fields.Item(0).Value);
            }
            catch (Exception ex)
            {

                EventHandler.oApplication.StatusBar.SetText("IS valid From Date and To Date Function Failed :" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                return false;
            }

        }
        public bool removeValidValues(SAPbouiCOM.ComboBox _combo)
        {
            try
            {
                while (_combo.ValidValues.Count > 0)
                {
                    _combo.ValidValues.Remove(0, SAPbouiCOM.BoSearchKey.psk_Index);
                }
                return true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                return false;
            }
        }
        public bool setComboBoxInvoiceStype(SAPbouiCOM.ComboBox oComboBox, string strQry)
        {
            try
            {
                SAPbobsCOM.Recordset rsetValidValue = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                if (oComboBox.ValidValues.Count == 0)
                {
                    rsetValidValue.DoQuery(strQry);
                    rsetValidValue.MoveFirst();
                    for (int j = 0; j <= rsetValidValue.RecordCount - 1; j++)
                    {
                        oComboBox.ValidValues.Add(rsetValidValue.Fields.Item(0).Value, rsetValidValue.Fields.Item(1).Value);
                        rsetValidValue.MoveNext();
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("setComboBoxValue Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                return true;
            }
            finally
            {
            }

        }
        public bool setComboBoxCurrency(SAPbouiCOM.ComboBox oComboBox, string strQry)
        {
            try
            {
                SAPbobsCOM.Recordset rsetValidValue = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                if (oComboBox.ValidValues.Count == 0)
                {
                    rsetValidValue.DoQuery(strQry);
                    rsetValidValue.MoveFirst();
                    for (int j = 0; j <= rsetValidValue.RecordCount - 1; j++)
                    {
                        oComboBox.ValidValues.Add(rsetValidValue.Fields.Item(0).Value, rsetValidValue.Fields.Item(1).Value);
                        rsetValidValue.MoveNext();
                    }
                    
                }
                if ( oComboBox.ValidValues.Count > 0)
                {
                    oComboBox.Select("USD", SAPbouiCOM.BoSearchKey.psk_ByValue);
                }
                return true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("setComboBoxValue Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                return true;
            }
            finally
            {
            }

        }
        public void LoadComboBox(SAPbouiCOM.ComboBox oComboBox, string strQry)
        {
            try
            {
                while (oComboBox.ValidValues.Count > 0)
                {
                    oComboBox.ValidValues.Remove(0, SAPbouiCOM.BoSearchKey.psk_Index);
                }
                if (oComboBox.ValidValues.Count == 0)
                {
                    SAPbobsCOM.Recordset rsetValidValue = (SAPbobsCOM.Recordset)GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    //Dim strQry As String = "SELECT Code , Location FROM OLCT"

                    rsetValidValue.DoQuery(strQry);
                    rsetValidValue.MoveFirst();
                    oComboBox.ValidValues.Add("", "");
                    for (int j = 0; j <= rsetValidValue.RecordCount - 1; j++)
                    {
                        oComboBox.ValidValues.Add(Convert.ToString(rsetValidValue.Fields.Item(0).Value), Convert.ToString(rsetValidValue.Fields.Item(1).Value));
                        rsetValidValue.MoveNext();
                    }
                }

            }
            catch (Exception ex)
            {
                // GlobalVariables.oGFun.StatusBarErrorMsg("SetComboBoxValueRefresh Method Faild : " + ex.Message);
            }
            finally
            {
            }
        }

        public bool setComboBoxBranches(SAPbouiCOM.ComboBox oComboBox, string strQry)
		{
			try {
				SAPbobsCOM.Recordset rsetValidValue = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

				if (oComboBox.ValidValues.Count == 0) {
					rsetValidValue.DoQuery(strQry);
					rsetValidValue.MoveFirst();
					for (int j = 0; j <= rsetValidValue.RecordCount - 1; j++) {
						oComboBox.ValidValues.Add(rsetValidValue.Fields.Item(0).Value, rsetValidValue.Fields.Item(1).Value);
						rsetValidValue.MoveNext();
					}
				}
                return true;
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText("setComboBoxValue Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
				return true;
			} finally {
			}

		}
        public bool setComboBoxSeriesBranches(SAPbouiCOM.ComboBox oComboBox, string strQry)
        {
            try
            {
                SAPbobsCOM.Recordset rsetValidValue = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                removeValidValues(oComboBox);
                if (oComboBox.ValidValues.Count == 0)
                {
                    rsetValidValue.DoQuery(strQry);
                    rsetValidValue.MoveFirst();
                    for (int j = 0; j <= rsetValidValue.RecordCount - 1; j++)
                    {
                        oComboBox.ValidValues.Add(rsetValidValue.Fields.Item(0).Value, rsetValidValue.Fields.Item(1).Value);
                        rsetValidValue.MoveNext();
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("setComboBoxValue Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                return true;
            }
            finally
            {
            }

        }
        public bool setComboBoxInvoice(SAPbouiCOM.ComboBox oComboBox, string strQry)
        {
            try
            {
                SAPbobsCOM.Recordset rsetValidValue = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                if (oComboBox.ValidValues.Count == 0)
                {
                    rsetValidValue.DoQuery(strQry);
                    rsetValidValue.MoveFirst();
                    for (int j = 0; j <= rsetValidValue.RecordCount - 1; j++)
                    {
                        oComboBox.ValidValues.Add(rsetValidValue.Fields.Item(0).Value, rsetValidValue.Fields.Item(1).Value);
                        rsetValidValue.MoveNext();
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("setComboBoxValue Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                return true;
            }
            finally
            {
            }

        }

        public bool setComboBoxLeaves(SAPbouiCOM.ComboBox oComboBox, string strQry)
        {
            try
            {
                SAPbobsCOM.Recordset rsetValidValue = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                if (oComboBox.ValidValues.Count == 0)
                {
                    rsetValidValue.DoQuery(strQry);
                    rsetValidValue.MoveFirst();
                    for (int j = 0; j <= rsetValidValue.RecordCount - 1; j++)
                    {
                        oComboBox.ValidValues.Add(rsetValidValue.Fields.Item(0).Value, rsetValidValue.Fields.Item(1).Value);
                        rsetValidValue.MoveNext();
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("setComboBoxValue Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                return true;
            }
            finally
            {
            }

        }
        public int GetCodeGeneration(string TableName)
		{
			try {
				SAPbobsCOM.Recordset rsetCode = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
				string strCode = "Select IFNULL(Max(IFNULL(\"DocEntry\",0)),0) + 1 Code From \"" + Strings.Trim(TableName) + "\"";
				rsetCode.DoQuery(strCode);
				return Convert.ToInt32(rsetCode.Fields.Item("Code").Value);
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText("GetCodeGeneration Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
				return -1;
			} finally {
			}
		}
		public int GetCodeGenerationMaster(string TableName)
		{
			try {
				SAPbobsCOM.Recordset rsetCode = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
				string strCode = "Select IFNULL(Max(IFNULL(\"Code\",0)),0) + 1 Code From \"" + Strings.Trim(TableName) + "\"";
				rsetCode.DoQuery(strCode);
				return Convert.ToInt32(rsetCode.Fields.Item("Code").Value);
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText("GetCodeGeneration Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
				return -1;
			} finally {
			}
		}
		public void SetNewLine(SAPbouiCOM.Matrix oMatrix, SAPbouiCOM.DBDataSource oDBDSDetail, int RowID = 1, string ColumnUID = "")
		{
			try {
				if (ColumnUID.Equals("") == false) {
					if (oMatrix.VisualRowCount > 0) {
						if (oMatrix.Columns.Item(ColumnUID).Cells.Item(RowID).Specific.Value.Equals("") == false & RowID == oMatrix.VisualRowCount) {
							oMatrix.FlushToDataSource();
							oMatrix.AddRow();
							oDBDSDetail.InsertRecord(oDBDSDetail.Size);
							oDBDSDetail.Offset = oMatrix.VisualRowCount - 1;
							oDBDSDetail.SetValue("LineID", oDBDSDetail.Offset, oMatrix.VisualRowCount.ToString());

							oMatrix.SetLineData(oMatrix.VisualRowCount);
							oMatrix.FlushToDataSource();
						}
					} else {
						oMatrix.FlushToDataSource();
						oMatrix.AddRow();
						oDBDSDetail.InsertRecord(oDBDSDetail.Size);
						oDBDSDetail.Offset = oMatrix.VisualRowCount - 1;
						oDBDSDetail.SetValue("LineID", oDBDSDetail.Offset, oMatrix.VisualRowCount.ToString());

						oMatrix.SetLineData(oMatrix.VisualRowCount);
						oMatrix.FlushToDataSource();
					}

				} else {
					oMatrix.FlushToDataSource();
					oMatrix.AddRow();
					oDBDSDetail.InsertRecord(oDBDSDetail.Size);
					oDBDSDetail.Offset = oMatrix.VisualRowCount - 1;
					oDBDSDetail.SetValue("LineID", oDBDSDetail.Offset, oMatrix.VisualRowCount.ToString());

					oMatrix.SetLineData(oMatrix.VisualRowCount);
					oMatrix.FlushToDataSource();
				}
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText("SetNewLine Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
			}
		}
		public void ChooseFromListFilteration(SAPbouiCOM.Form oForm, string strCFL_ID, string strCFL_Alies, string strQuery)
		{
			try {
				SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item(strCFL_ID);
				SAPbouiCOM.Conditions oConds = null;
				SAPbouiCOM.Condition oCond = null;
				SAPbouiCOM.Conditions oEmptyConds = new SAPbouiCOM.Conditions();
				SAPbobsCOM.Recordset rsetCFL = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
				oCFL.SetConditions(oEmptyConds);
				oConds = oCFL.GetConditions();

				rsetCFL.DoQuery(strQuery);
				rsetCFL.MoveFirst();
				for (int i = 1; i <= rsetCFL.RecordCount; i++) {
					if (i == (rsetCFL.RecordCount)) {
						oCond = oConds.Add();
						oCond.Alias = strCFL_Alies;
						oCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
						oCond.CondVal = Strings.Trim(rsetCFL.Fields.Item(0).Value);
					} else {
						oCond = oConds.Add();
						oCond.Alias = strCFL_Alies;
						oCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
						oCond.CondVal = Strings.Trim(rsetCFL.Fields.Item(0).Value);
						oCond.Relationship = SAPbouiCOM.BoConditionRelationship.cr_OR;
					}
					rsetCFL.MoveNext();
				}
				if (rsetCFL.RecordCount == 0) {
					oCond = oConds.Add();
					oCond.Alias = strCFL_Alies;
					oCond.Relationship = SAPbouiCOM.BoConditionRelationship.cr_NONE;
					oCond.CondVal = "-1";
				}
				oCFL.SetConditions(oConds);
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText("Choose FromList Filter Global Fun. Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
			} finally {
			}
		}
		public void DeleteEmptyRowInFormDataEvent(SAPbouiCOM.Matrix oMatrix, string ColumnUID, SAPbouiCOM.DBDataSource oDBDSDetail)
		{
			try {
				if (oMatrix.VisualRowCount > 1) {
					int rows = oMatrix.RowCount;
					for (int i = 1; i <= rows - 1; i++) {
						if (oMatrix.Columns.Item(ColumnUID).Cells.Item(i).Specific.Value.Equals("")) {
							oMatrix.DeleteRow(i);
							oDBDSDetail.RemoveRecord(i - 1);
							oMatrix.FlushToDataSource();
							// rows -= 1
						}
					}
					if (oMatrix.Columns.Item(ColumnUID).Cells.Item(oMatrix.RowCount).Specific.Value.Equals("")) {
						oMatrix.DeleteRow(oMatrix.RowCount);
						oDBDSDetail.RemoveRecord(oMatrix.RowCount - 1);
						oMatrix.FlushToDataSource();
						// rows -= 1
					}
				} else if (oMatrix.VisualRowCount == 0) {
					GlobalVariables.oGFun.SetNewLine(oMatrix, oDBDSDetail);
				}
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText("Delete Empty RowIn Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
			} finally {
			}
		}
		public void StatusBarErrorMsg(string ErrorMsg)
		{
			try {
				EventHandler.oApplication.StatusBar.SetText(ErrorMsg, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
			} catch (Exception ex) {
				EventHandler.oApplication.StatusBar.SetText("StatusBar ErrorMsg Method Failed" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
			} finally {
			}
		}
        public void InsertDate(SAPbouiCOM.EditText date, DateTime DateTimeValue)
        {
            try
            {
                if (DateTimeValue > new DateTime(1920, 1, 1))
                {
                    date.Value = Convert.ToDateTime(DateTimeValue).ToString("yyyyMMdd");
                }
                else
                {
                    date.Value = "";
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }
        public void AddValueToTable(string Code,string Name,string Category)
        {
            try
            {
                if (!ValueExists("@PAYFORMS", "Code", Code))
                {
                    SAPbobsCOM.UserTable oUserTable = GlobalVariables.oCompany.UserTables.Item("PAYFORMS");
                    oUserTable.Code = Code;
                    oUserTable.Name = Name;
                    oUserTable.UserFields.Fields.Item("U_CatId").Value = Category;
                    int ret = oUserTable.Add();
                    if (ret != 0)
                        EventHandler.oApplication.StatusBar.SetText(GlobalVariables.oCompany.GetLastErrorDescription(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }
            }
            catch(Exception ex)
            {
                throw ex;
            }
        }

        public void AddValueToXSTable(string Code, string Name)
        {
            try
            {
                if (!ValueExists("@XSLK", "Code", Code))
                {
                    //SAPbobsCOM.UserTable oUserTable = GlobalVariables.oCompany.UserTables.Item("XSLK");
                    //oUserTable.Code = Code;
                    //oUserTable.Name = Name;
                    //oUserTable.UserFields.Fields.Item("U_XSAID").Value = Code;
                    //oUserTable.UserFields.Fields.Item("U_XAD").Value = DateTime.Now.ToString("yyyyMMdd");
                    //int ret = oUserTable.Add();
                    //DateTime CurrentDate = DateTime.MinValue;
                    //string cDate = DateTime.Now.ToShortDateString();
                    //DateTime.TryParseExact(cDate, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out CurrentDate);

                    SAPbobsCOM.GeneralService oGeneralService = null;
                    SAPbobsCOM.GeneralData oGeneralData = null;
                    SAPbobsCOM.CompanyService sCmp = null;
                    SAPbobsCOM.GeneralDataParams oGeneralParams;

                    sCmp = GlobalVariables.oCompany.GetCompanyService();
                    oGeneralService = sCmp.GetGeneralService("XSLK");
                    oGeneralData = (SAPbobsCOM.GeneralData)oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                    oGeneralData.SetProperty("Code", "PR");
                    oGeneralData.SetProperty("Name", "Payroll Addon");
                    oGeneralData.SetProperty("U_XSAID", "PR");
                    oGeneralData.SetProperty("U_XAD",DateTime.Now);
                     oGeneralService.Add(oGeneralData);
                    //if (ret != 0)
                      //  EventHandler.oApplication.StatusBar.SetText(GlobalVariables.oCompany.GetLastErrorDescription(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                }
 
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }
        public bool IsUserAuthorized(string MenuId)
        {
            try
            {
                string UserCode = GlobalVariables.oCompany.UserName;
                if (IsSuperUser(UserCode) == false)
                {
                    if (IsMenuExist(MenuId) == false)
                        return true;
                    else
                    {
                        SAPbobsCOM.Recordset rs = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        bool oFlag = false;
                        rs.DoQuery("SELECT 1 FROM \"@PUSERAUTH1\"  WHERE \"Code\" = '" + UserCode + "' AND \"U_MenuId\" = '" + MenuId + "' AND \"U_IsAuth\" = 'Full Authorization'");
                        if (!rs.EoF)
                            oFlag = true;
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                        rs = null;
                        GC.Collect();
                        return oFlag;
                    }
                }
                else
                    return true;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        public bool IsMenuExist(string MenuId)
        {
            try
            {
                SAPbobsCOM.Recordset rs = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                bool oFlag = false;
                rs.DoQuery("Select 1 from \"@PAYFORMS\" Where \"Code\"=" + "'" + MenuId + "'");
                if (!rs.EoF)
                    oFlag = true;
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                rs = null;
                GC.Collect();
                return oFlag;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        public bool IsSuperUser(string UserCode)
        {
            try
            {
                SAPbobsCOM.Recordset rs = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                bool oFlag = false;
                rs.DoQuery("Select 1 from OUSR Where SUPERUSER = 'Y' AND USER_CODE =" + "'" + UserCode + "'");
                if (!rs.EoF)
                    oFlag = true;
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                rs = null;
                GC.Collect();
                return oFlag;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        #endregion

        #region "       Attachment Functions     "
        public async Task<string> FetchDataAsync(string url, string accessToken)
        {
            using (HttpClient httpClient = new HttpClient())
            {
                try
                {
                    httpClient.DefaultRequestHeaders.Add("key", accessToken);
                    HttpResponseMessage response = await httpClient.GetAsync(url);

                    if (response.IsSuccessStatusCode)
                    {
                        return await response.Content.ReadAsStringAsync();
                    }
                    else
                    {
                        EventHandler.oApplication.StatusBar.SetText($"Error: {response.ReasonPhrase}",
                            SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                        return null;
                    }
                }
                catch (HttpRequestException ex)
                {
                    EventHandler.oApplication.StatusBar.SetText(ex.Message,
                        SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    throw;
                }
            }
        }
        public string FetchData(string url, string accessToken)
        {
            using (HttpClient httpClient = new HttpClient())
            {
                try
                {
                    string query = @"SELECT ""U_Access"" FROM ""@OAUTH"" WHERE ""Code"" = '1'";
                 SAPbobsCOM.Recordset orec=   DoQuery(query);

                    if (orec.RecordCount > 0)
                    {
                        var a = orec.Fields.Item(0).Value;
                        httpClient.DefaultRequestHeaders.Add("Authorization", "Bearer eyJhbGciOiJSUzI1NiJ9.eyJpc3MiOiJodHRwczovL2FwcC56ZW5oci5jb20iLCJhcHAiOiJTQVAgQjEgSW50ZWdyYXRpb24iLCJhcHBfaWQiOjg2LCJpYXQiOjE3NDcxMjQwNTgsImF1ZCI6ImZ5SnFwQVJScHVVcXd6VGNhNTVJb2tVVl80S19IMmZLaTJ1clM1RklRbmMiLCJqdGkiOiJiNWU3YmNjZC01OTRmLTQ1NjAtOGVkZS0yOTIyOTY1YmJjZDgiLCJzdWIiOm51bGwsInNjb3BlcyI6WyJyZWFkOmFpcnRpY2tldF9wb2xpY3kiLCJyZWFkOmFpcnRpY2tldF90cmFuc2FjdGlvbiIsInJlYWQ6YXBwcm92YWxfdGVtcGxhdGUiLCJyZWFkOmFzc2V0IiwicmVhZDphc3NldF9hY3Rpdml0eSIsInJlYWQ6YXNzZXRfYXNzaWdubWVudCIsInJlYWQ6YXNzZXRfdHlwZSIsImNyZWF0ZTphdHRlbmRhbmNlX2RldGFpbCIsInJlYWQ6YXR0ZW5kYW5jZV9yZWNvcmQiLCJyZWFkOmF0dGVuZGFuY2VfdHJhbnNhY3Rpb24iLCJyZWFkOmJhbmsiLCJyZWFkOmJhbmtfYWNjb3VudCIsInJlYWQ6YmFua19icmFuY2giLCJyZWFkOmJyYW5jaCIsInJlYWQ6YnJhbmNoX2JhbmtfYWNjb3VudCIsInJlYWQ6Y29tcGV0ZW5jaWVzIiwicmVhZDpjb3VudHJ5IiwicmVhZDpkb2N1bWVudCIsInJlYWQ6ZG9jdW1lbnRfdHlwZSIsInJlYWQ6ZW1wbG95ZWUiLCJhY2Nlc3NlZF9lbXBsb3llZXNfYnJhbmNoZXM6ZW1wbG95ZWUiLCJyZWFkOmVtcGxveWVlX2FpcnRpY2tldF9iYWxhbmNlIiwicmVhZDplbXBsb3llZV9haXJ0aWNrZXRzIiwicmVhZDplbXBsb3llZV9zaGlmdCIsInJlYWQ6ZmFtaWx5IiwicmVhZDpmaW5hbmNpYWxfaW5mbyIsInJlYWQ6ZmluYW5jaWFsX3RyYW5zYWN0aW9uIiwicmVhZDpmaW5hbmNpYWxfdHJhbnNhY3Rpb25fcmVxdWVzdCIsInJlYWQ6Z292ZXJubWVudGFsX2luZm9ybWF0aW9uIiwicmVhZDpocl9sZXR0ZXIiLCJyZWFkOmludGVncmF0aW9uX21hcCIsInJlYWQ6bG9hbiIsInJlYWQ6bG9hbl9yZXF1ZXN0IiwicmVhZDpsb2FuX3R5cGUiLCJyZWFkOm1pc2NlbGxhbmVvdXNfcmVxdWVzdCIsInJlYWQ6bWlzY2VsbGFuZW91c190eXBlIiwicmVhZDpvdmVydGltZSIsInJlYWQ6b3ZlcnRpbWVfcmVxdWVzdCIsInJlYWQ6b3ZlcnRpbWVfdHlwZSIsInJlYWQ6cHJvZmVzc2lvbmFsX2luZm8iLCJyZWFkOnJlY3VycmluZ190cmFuc2FjdGlvbiIsInJlYWQ6cmVxdWVzdF9ldmVudCIsInJlYWQ6c2VsZl9vbmJvYXJkaW5nIiwicmVhZDp0ZXJtaW5hdGlvbiIsInJlYWQ6dGVybWluYXRpb25fc2V0dXAiLCJyZWFkOnRpbWVvZmYiLCJyZWFkOnRpbWVvZmZfdHJhbnNhY3Rpb25fcmVxdWVzdCIsInJlYWQ6d29ya19sb2NhdGlvbiIsInJlYWQ6d29ya19zaGlmdCJdLCJyZXNvdXJjZSI6eyJ0eXBlIjoiQnJhbmNoIiwiaWQiOjU0NjB9LCJwcm9wcyI6eyJhY2Nlc3NlZF9icmFuY2hlc19pZHMiOltdLCJjb21wYW55X2lkIjozNzk1LCJicmFuY2hfaWQiOm51bGwsInVzZXJfaWQiOm51bGwsImVtcGxveWVlX2lkIjpudWxsLCJuYW1lIjoiVGhlIEFtZXJpY2FuIFVuaXZlcnNpdHkgT2YgS3VyZGlzdGFuIiwiZW1haWwiOm51bGwsImNvbmZpcm1lZF9hdCI6bnVsbCwidW5sb2NrX3Rva2VuIjpudWxsLCJhY3RpdmUiOnRydWV9LCJleHAiOjE3NDcxMjc2NTgsImJyYW5jaF9pZHMiOm51bGx9.nHY7WLhqB2Y2ihDezVW5zY7aN6BpEm04TpzTsnQ4fDovnbOGjryCxaT_JJJGa-uaNmFvP1Ebyrf_-BMTmuQ4FP4KdfAu_0f0MDLncq98SlveWoOXXUmEftWV_UT7CuZ9Optm1LUk4AJMkR-4ROL2l2Io_hIk9L9KXQRNQETl_XyAVOXT0oTvwUBgtRzxeNdCkHqYntVafQVUcSJr1Z_YWCwGJJKJ_uCAy6JY7WWz7NSjsP1FprEMitZJHJwMHNvz-iRwBdlLx1ftVRdEvpTVRF2NmmL2iFGDNKvFq-82p9rNefmPKdtiYJ2ZBPhioMSvz7PN7iDxLkirLG9FbYD3Gg") ;
                    }
                    HttpResponseMessage response = httpClient.GetAsync(url).Result;

                    if (response.IsSuccessStatusCode)
                    {
                        return response.Content.ReadAsStringAsync().Result;
                    }
                    else
                    {
                        EventHandler.oApplication.StatusBar.SetText($"Error: {response.ReasonPhrase}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                        return null;
                    }
                }
                catch (HttpRequestException ex)
                {
                    EventHandler.oApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    throw;
                }
            }
        }
        public T PostJsonEmployeet<T>(string url, object log, string method, string sessionId)
        {
            try
            {
                // Create and configure the HttpWebRequest
                var httpWebRequest = (HttpWebRequest)WebRequest.Create(url);
                httpWebRequest.ContentType = "application/json";
                httpWebRequest.Method = method;
                httpWebRequest.KeepAlive = true;
                httpWebRequest.ServerCertificateValidationCallback += (sender, certificate, chain, sslPolicyErrors) => true;
                httpWebRequest.Headers.Add("B1S-WCFCompatible", "true");
                httpWebRequest.Headers.Add("B1S-MetadataWithoutSession", "true");
                httpWebRequest.Accept = "*/*";
                httpWebRequest.ServicePoint.Expect100Continue = false;
                httpWebRequest.Headers.Add("Accept-Encoding", "gzip, deflate, br");
                httpWebRequest.AutomaticDecompression = DecompressionMethods.GZip;

                // Set cookies
                var cookies = new CookieContainer();
                cookies.Add(new Cookie("B1SESSION", sessionId) { Domain = "192.168.40.180" });
                cookies.Add(new Cookie("ROUTEID", ".node1") { Domain = "192.168.40.180" });
                httpWebRequest.CookieContainer = cookies;

                // Serialize the log object to JSON and write it to the request stream
                var json = JsonConvert.SerializeObject(log);
                using (var streamWriter = new StreamWriter(httpWebRequest.GetRequestStream()))
                {
                    streamWriter.Write(json);
                }

                // Execute the request and read the response
                using (var response = (HttpWebResponse)httpWebRequest.GetResponse())
                using (var streamReader = new StreamReader(response.GetResponseStream()))
                {
                    var result = streamReader.ReadToEnd();
                    return JsonConvert.DeserializeObject<T>(result);
                }
            }
            catch (WebException webEx)
            {
                string errorResponse = string.Empty;

                if (webEx.Response != null)
                {
                    using (var errorStream = new StreamReader(webEx.Response.GetResponseStream()))
                    {
                        errorResponse = errorStream.ReadToEnd(); // Capture the full error response

                    }
                }
                JEError json = JsonConvert.DeserializeObject<JEError>(errorResponse);

                string message = $"SAP Error: {webEx.Message}. Full error response: {json.error.message.value.ToString()}";
                EventHandler.oApplication.StatusBar.SetText(message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);

                throw new Exception(message, webEx);
            }
            catch (Exception ex)
            {
                string message = $"SAP Error: {ex.Message}";
                EventHandler.oApplication.StatusBar.SetText(message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                throw;
            }
        }



        public T PostJsonRequest<T>(string url, object log,string Method)
        {
            // Create and configure the HttpWebRequest
            var httpWebRequest = (HttpWebRequest)WebRequest.Create(url);
            httpWebRequest.ContentType = "application/json";
            httpWebRequest.Method = Method;
            httpWebRequest.KeepAlive = true;
            httpWebRequest.ServerCertificateValidationCallback += (sender, certificate, chain, sslPolicyErrors) => true;
            httpWebRequest.Headers.Add("B1S-WCFCompatible", "true");
            httpWebRequest.Headers.Add("B1S-MetadataWithoutSession", "true");
            httpWebRequest.Accept = "*/*";
            httpWebRequest.ServicePoint.Expect100Continue = false;
            httpWebRequest.Headers.Add("Accept-Encoding", "gzip, deflate, br");
            httpWebRequest.AutomaticDecompression = DecompressionMethods.GZip;

            // Serialize the object to JSON and write to the request stream
            var json = JsonConvert.SerializeObject(log);
            using (var streamWriter = new StreamWriter(httpWebRequest.GetRequestStream()))
            {
                streamWriter.Write(json);
            }

            // Get the response and deserialize it
            using (var httpResponse = (HttpWebResponse)httpWebRequest.GetResponse())
            {
                using (var streamReader = new StreamReader(httpResponse.GetResponseStream()))
                {
                    var result = streamReader.ReadToEnd();
                    return JsonConvert.DeserializeObject<T>(result);
                }
            }
        }



        public T ParseDataFromJwtToken<T>(string token)
        {

            var parts = token.Split('.');
            if (parts.Length != 3)
            {
                throw new ArgumentException("Invalid JWT token format.");
            }


            string payload = parts[1];
            string jsonPayload = Base64UrlDecode(payload);

            var jsonObject = JObject.Parse(jsonPayload);
            string formattedJson = JsonConvert.SerializeObject(jsonObject, Formatting.Indented);
            T data = JsonConvert.DeserializeObject<T>(formattedJson);

            return data;
        }

        public string Base64UrlDecode(string input)
        {
            string output = input.Replace('-', '+').Replace('_', '/');

            switch (output.Length % 4)
            {
                case 2: output += "=="; break;
                case 3: output += "="; break;
            }

            var converted = Convert.FromBase64String(output);
            return Encoding.UTF8.GetString(converted);
        }

        //public List<PositionAndDepartment> GetPositionsByEmployeeId(Professioanl professionalData, int employeeId)
        //{
        //    var positions = professionalData.data
        //        .Where(d => d.employee_id == employeeId)
        //        .Select(d => new PositionAndDepartment
        //        {
        //            Position = d.position,
        //            Department = d.department,
        //            EmployeeId = (d.employment_number)
        //        })
        //        .ToList();

        //    return positions;
        //}
        public class WindowWrapper : System.Windows.Forms.IWin32Window
		{

			private IntPtr _hwnd;
			public WindowWrapper(IntPtr handle)
			{
				_hwnd = handle;
			}

			public System.IntPtr Handle {
				get { return _hwnd; }
			}

		}

        public bool isAllowed(string MenuId)
        {
            try
            {
                if (IsMenuExist(MenuId) == false)
                    return true;
                else
                {


                    bool vAllowed = true;
                    SAPbobsCOM.Recordset rsetCount = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    string strQuery = @"Select ""Code"",""U_XAD"",""U_XSKEY"" FROM ""@XSLK""  Where ""U_XSAID""='PR'";
                    rsetCount.DoQuery(strQuery);
                    if (rsetCount.RecordCount== 0)
                    {
                        vAllowed = true;
                        EventHandler.oApplication.StatusBar.SetText("Please Configure your License at the earliest by Updating it ", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                    }
                    else
                    {
                        DateTime currentSystemDate = DateTime.Now;
                        DateTime AddonInstallDate = Convert.ToDateTime(rsetCount.Fields.Item("U_XAD").Value);
                        double TemporaryAllowed = 15 - (currentSystemDate - AddonInstallDate).Days;
                        string LicenseKey = rsetCount.Fields.Item("U_XSKEY").Value;
                        if (string.IsNullOrEmpty(LicenseKey))
                        {
                            if (TemporaryAllowed > 0 && TemporaryAllowed <= 15)
                            {
                                vAllowed = true;
                                EventHandler.oApplication.StatusBar.SetText("Please Update your License!. " + TemporaryAllowed + " Days Left to run Payroll", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                            else
                            { 
                                vAllowed = false;
                                EventHandler.oApplication.StatusBar.SetText("Please Update your License! Contact BLX. Trial Period is finished................... " , SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            }
                        }
                        else
                        {

                            string[] vLICARRVAL = getHanaDBKey();
                            string vSystemHanaKey = vLICARRVAL[0].ToString();
                            string vLicKey = vLICARRVAL[1].ToString();
                            string DecPrdKey = Decrypt(vLicKey);
                            string[] LicenseValues = FillVariableData(DecPrdKey);
                            string vHanaKey = LicenseValues[0];
                            DateTime vStartDate = DateTime.MinValue;
                            string sDate = LicenseValues[1];
                            DateTime.TryParseExact(sDate, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out vStartDate);
                            DateTime vEndDate = DateTime.MinValue;
                            string eDate = LicenseValues[2];
                            DateTime.TryParseExact(eDate, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out vEndDate);
                            Int32 vLicenseCountAllowed = Convert.ToInt32(LicenseValues[3]);
                            Int32 vLicEmployeeCountAllowed = Convert.ToInt32(LicenseValues[4]);
                            Int32 vHRMSEmployeeCount = getEmployeeCount();
                            DateTime vEndDate2 = vEndDate.AddDays(-10);
                            double DateDiff = (vEndDate2 - currentSystemDate).Days;

                            if (vSystemHanaKey == vHanaKey)
                            {
                                if (DateDiff > 0 && DateDiff <= 10)
                                {
                                    EventHandler.oApplication.StatusBar.SetText("License duration will expire on " + vEndDate.ToShortDateString() + " Please renew your contract", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                    //MessageBox.Show("License duration will expire on " + vEndDate.ToShortDateString() + " Please renew your contract","" , MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                }
                                if (currentSystemDate < vEndDate)
                                {
                                    vAllowed = true;
                                }
                                else
                                    vAllowed = false;
                                if (vLicEmployeeCountAllowed < vHRMSEmployeeCount)
                                {
                                    EventHandler.oApplication.StatusBar.SetText("License Employee Count decreases! Please ask BLX to increase Employeee Count", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                                    vAllowed = false;
                                }
                            }
                            else
                            {
                                vAllowed = false;


                            }
                        }
                    }
                    return vAllowed;
                }
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }

        private int getEmployeeCount()
        {
            try
            {
                SAPbobsCOM.Recordset rs = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                int EmpCount = 0;
                rs.DoQuery("Select Count(8) as \"EMPCOUNT\" from \"OHEM\" Where \"U_Payroll\"<>''");
                if (rs.RecordCount != 0)
                    EmpCount = Convert.ToInt32(rs.Fields.Item("EMPCOUNT").Value);

                System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                rs = null;
                GC.Collect();
                return EmpCount;
            }
            catch (Exception ex)
            {
                
                throw ex;
            }
            
        }

        public string[] getHanaDBKey()
        {
            try
            {
                string[] licVal = new string[] {"",""};
                SAPbobsCOM.Recordset rsetHK = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string strCode = "Select \"U_XHKEY\",\"U_XSKEY\" From \"@XSLK\" WHERE \"U_XSAID\"='PR'";
                rsetHK.DoQuery(strCode);
                rsetHK.MoveFirst();
                licVal[0] = Convert.ToString(rsetHK.Fields.Item("U_XHKEY").Value);
                licVal[1] = Convert.ToString(rsetHK.Fields.Item("U_XSKEY").Value);
                // return rsetHK.Fields.Item("XSHK").Value;
                return licVal;
            }
            catch (Exception ex)
            {
                throw ex;
                //EventHandler.oApplication.StatusBar.SetText("GetLicenseKey Function Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                
            }
            
        }

        public string Decrypt(string cipherText)
        {
            string EncryptionKey = "MAKV2SPBNI99212";
            cipherText = cipherText.Replace(" ", "+");
            byte[] cipherBytes = Convert.FromBase64String(cipherText);
            using (Aes encryptor = Aes.Create())
            {
                Rfc2898DeriveBytes pdb = new Rfc2898DeriveBytes(EncryptionKey, new byte[] { 0x49, 0x76, 0x61, 0x6e, 0x20, 0x4d, 0x65, 0x64, 0x76, 0x65, 0x64, 0x65, 0x76 });
                encryptor.Key = pdb.GetBytes(32);
                encryptor.IV = pdb.GetBytes(16);
                using (MemoryStream ms = new MemoryStream())
                {
                    using (CryptoStream cs = new CryptoStream(ms, encryptor.CreateDecryptor(), CryptoStreamMode.Write))
                    {
                        cs.Write(cipherBytes, 0, cipherBytes.Length);
                        cs.Close();
                    }
                    cipherText = Encoding.Unicode.GetString(ms.ToArray());
                }
            }
            return cipherText;

        }

        public string[] FillVariableData(string DecPrdKey)
        {
            try
            {
                string pattern = "|";
                DateTime dtS, dtE;
                int vNoofUsersAllowed = 0;
                List<int> list = GetPositions(DecPrdKey, pattern);
                int[] posX = new int[5];
                string[] licVal = new string[] { "", "", "", "","" };
                int position = 0, position1 = 0, position2 = 0, position3=0, position4 = 0;
                for (int i = 0; i < list.Count; i++)
                {
                    posX[i] = list[i];
                    //MessageBox.Show(posX[i].ToString());
                    if (i == 0)
                    {
                        position = posX[i];
                        //MessageBox.Show(DecPrdKey.Substring(0, posX[i]));
                       //lDBName = DecPrdKey.Substring(0, posX[i]);
                        licVal[0] = DecPrdKey.Substring(0, posX[i]);
                    }
                    else if (i == 1)
                    {
                        position1 = posX[i];
                        //MessageBox.Show(DecPrdKey.Substring(position + 1, posX[i] - 1 - position));
                        //lStartDate = Convert.ToDateTime(DecPrdKey.Substring(position + 1, posX[i] - 1 - position));
                        licVal[1] = DecPrdKey.Substring(position + 1, posX[i] - 1 - position);
                    }
                    else if (i == 2)
                    {
                        position2 = posX[i];
                        //MessageBox.Show(DecPrdKey.Substring(position1 + 1, posX[i] - 1 - position1));
                        //lEndDate = Convert.ToDateTime(DecPrdKey.Substring(position1 + 1, posX[i] - 1 - position1));
                        licVal[2] = DecPrdKey.Substring(position1 + 1, posX[i] - 1 - position1);
                    }
                    else if (i == 3)
                    {
                        position3 = posX[i];
                        //MessageBox.Show(DecPrdKey.Substring(position2 + 1, posX[i] - 1 - position2));
                        //vLicAllowed = Convert.ToInt32(DecPrdKey.Substring(position2 + 1, posX[i] - 1 - position2));
                        licVal[3] = DecPrdKey.Substring(position2 + 1, posX[i] - 1 - position2);
                    }
                    else if (i == 4)
                    {
                        position4 = posX[i];
                        //MessageBox.Show(DecPrdKey.Substring(position2 + 1, posX[i] - 1 - position2));
                        //vLicAllowed = Convert.ToInt32(DecPrdKey.Substring(position2 + 1, posX[i] - 1 - position2));
                        licVal[4] = DecPrdKey.Substring(position3 + 1, posX[i] - 1 - position3);
                    }
                }
                return licVal;
            }
            catch (Exception ex)
            {

                throw ex;
            }
        }
        public List<int> GetPositions(string source, string searchString)
        {
            List<int> ret = new List<int>();
            int len = searchString.Length;
            int start = -len;
            while (true)
            {
                start = source.IndexOf(searchString, start + len);
                if (start == -1)
                {
                    break;
                }
                else
                {
                    ret.Add(start);
                }
            }
            return ret;
        }

        #endregion

    }
}


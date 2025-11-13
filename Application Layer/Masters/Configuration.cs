using Microsoft.IdentityModel.Tokens;
using Newtonsoft.Json.Linq;
using Payroll.Application_Layer.Masters;
using Payroll.Application_Layer.Transactions;
using Payroll.Models;
using SAPbouiCOM;
using stdole;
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
    public class Configuration

    {

        private SAPbouiCOM.Form frmConfiguration;
        private SAPbouiCOM.DBDataSource oDBDSHeader, oDBDSDetail;
        private SAPbouiCOM.EditText url,clientID,clientSecret,authorizationCode, accessToken,tokenValidity,refreshToken,redirectUrl,serviceLyerUrl,Username,Password,edBranch;
        private SAPbouiCOM.Conditions oConsF = null;
        private SAPbouiCOM.Condition oConF = null;
        private SAPbouiCOM.ChooseFromList oCFL = null;
        private SAPbouiCOM.Matrix oMatrix;
        private SAPbouiCOM.PictureBox oPicture;
        private SAPbouiCOM.ComboBox cmbDepartment;
        SAPbobsCOM.Recordset oRecordSet;
        string query = "";
        DateTime validity;
        string accessTokens = "";


        SAPbouiCOM.StaticText oStatic;
        public void LoadConfiguration()
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmConfiguration, GlobalVariables.oConfigID, GlobalVariables.oConfigXml);
                frmConfiguration = EventHandler.oApplication.Forms.Item(GlobalVariables.oConfigID);
                url= frmConfiguration.Items.Item("3").Specific;
                clientID= frmConfiguration.Items.Item("4").Specific;
                clientSecret= frmConfiguration.Items.Item("5").Specific;
                authorizationCode= frmConfiguration.Items.Item("6").Specific;
                accessToken= frmConfiguration.Items.Item("7").Specific;
                tokenValidity= frmConfiguration.Items.Item("8").Specific;
                refreshToken= frmConfiguration.Items.Item("9").Specific;
                redirectUrl = frmConfiguration.Items.Item("10").Specific;
                serviceLyerUrl = frmConfiguration.Items.Item("Item_7").Specific;
                Username = frmConfiguration.Items.Item("Item_11").Specific;
                Password = frmConfiguration.Items.Item("Item_14").Specific;
                edBranch = frmConfiguration.Items.Item("Item_17").Specific;
                InitForm();
                string baseDirectory = AppDomain.CurrentDomain.BaseDirectory;
                frmConfiguration.EnableMenu("1292", true);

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
                frmConfiguration.Freeze(true);
                SAPbobsCOM.Recordset rset;
                string strQuery = @"SELECT ""U_URL"",""U_ID"",""U_Secret"",""U_Code"",""U_Access"",""U_Validity"",""U_Refresh"",""U_Redirect"",""U_SURL"",""U_Username"",""U_Password"",""U_Branch"" FROM ""@BLC_OCONF"" WHERE ""Code""='ZH'";
                //string strQuery = @"SELECT ""U_URL"",""U_ID"",""U_Secret"",""U_Code"",""U_Access"",""U_Validity"",""U_Refresh"",""U_Redirect"" ,""U_SURL"",""U_Username"",""U_Password"", ""U_Branch"" FROM ""@BLC_OCONF"" where ""Code""='ZH'";
                rset =GlobalVariables.oGFun.DoQuery(strQuery);
                if (rset.RecordCount>0)
                {
                    url.Value = rset.Fields.Item("U_URL").Value;
                    clientID.Value = rset.Fields.Item("U_ID").Value;
                    clientSecret.Value = rset.Fields.Item("U_Secret").Value;
                    authorizationCode.Value = rset.Fields.Item("U_Code").Value;
                    accessToken.Value = rset.Fields.Item("U_Access").Value;
                    tokenValidity.Value = rset.Fields.Item("U_Validity").Value;
                    refreshToken.Value = rset.Fields.Item("U_Refresh").Value;
                    redirectUrl.Value = rset.Fields.Item("U_Redirect").Value;
                    serviceLyerUrl.Value = rset.Fields.Item("U_SURL").Value;
                    Username.Value = rset.Fields.Item("U_Username").Value;
                    Password.Value = rset.Fields.Item("U_Password").Value;
                    edBranch.Value = rset.Fields.Item("U_Branch").Value;
                }
           
                frmConfiguration.Freeze(false);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("InitForm Method Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                frmConfiguration.Freeze(false);
            }
        }





        public bool ValidateAll()
        {
            bool ValidateAllRet = false;
            try
            {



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
                                            if (pVal.BeforeAction == false & (frmConfiguration.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE | frmConfiguration.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE))
                                            {
                                                if (ValidateAll() == false)
                                                {
                                                    System.Media.SystemSounds.Asterisk.Play();
                                                    BubbleEvent = false;
                                                    return;
                                                  
                                                }
                                                else
                                                {

                                                    SaveOrUpdateOAuthConfig();


                                                }

                                             

                                            }
                                            break;

                                        }
                                    case "Connect":
                                        {
                                            if (pVal.BeforeAction == false & (frmConfiguration.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE | frmConfiguration.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE))
                                            {
                                                var Token = GetAccessToken();
                                                if(!string.IsNullOrEmpty(Token.access_token))
                                                {
                                                    string query = $@"UPDATE ""@BLC_OCONF"" SET ""U_Access""='{Token.access_token}',""U_Refresh""='{Token.refresh_token}',""U_Validity""='{DateTime.Now.AddSeconds(Token.expires_in)}' WHERE ""Code""='ZH'";
                                                    GlobalVariables.oGFun.DoQuery(query);

                                                }
                                                //string accessToken =this.accessToken.Value;
                                                //string baseUrl = "https://api.zenhr.com/integration/v1/";

                                                //GlobalFunctions oFGN = new GlobalFunctions();
                                                //string Connection = oFGN.FetchData($"{baseUrl}ping", accessToken);
                                                //if (Connection !=null)
                                                //{
                                                //    var response = oFGN.ParseDataFromJwtToken<Ping>(Connection.ToString());
                                                //    if (response.data.ping == "Pong")
                                                //    {
                                                //        EventHandler.oApplication.StatusBar.SetText("Successfully Connected to ZenHR.", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                                                //    }
                                                //    else
                                                //    {
                                                //        EventHandler.oApplication.StatusBar.SetText("Unable to Connect to ZenHR. Please Check the accessToken or API Settings.", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                                                //    }
                                                //}
                                                //else
                                                //{
                                                //    EventHandler.oApplication.StatusBar.SetText("Unable to Connect to ZenHR. Please Check the accessToken or API Settings.", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error);

                                                //}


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

                    case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED:
                        {
                            try
                            {
                                switch (pVal.ItemUID)
                                {
                                    case "1":
                                        {
                                            if (pVal.BeforeAction == false & pVal.ActionSuccess & frmConfiguration.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                                            {
                                                InitForm();
                                            }

                                            break;
                                        }


                                    case "btnTest":
                                        {
                                            if (pVal.BeforeAction == false)
                                            {
                                                GetRefreshAccessToken(out accessTokens);
                                                if(accessTokens !=null)
                                                {
                                                    GetBranch(accessTokens);

                                                }
                                            }
                                           
                                            break;
                                        }
                                    case "btnTrans":
                                        {
                                            if(pVal.BeforeAction == false)
                                            {
                                                GetRefreshAccessToken(out accessTokens);
                                                if (accessTokens != null)
                                                {
                                                    SyncFinancialTypes();

                                                }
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
                                            if (frmConfiguration.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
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
                                            if (frmConfiguration.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE & pVal.BeforeAction == false)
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

        private Auth2Response GetAccessToken()
        {
            var token = OAuthHelper.GetOAuth2TokenAsync(this.url.Value, this.clientID.Value, this.clientSecret.Value, this.authorizationCode.Value,this.redirectUrl.Value).GetAwaiter().GetResult();

            return token;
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

        private  void GetBranch(string accessToken)
        {
            try
            {
                var branches =  OAuthHelper.GetData<BarnchData>(URLS.branchUrl, accessToken);
                if (branches?.data != null && branches.data.Length > 0)
                {
                    var branch = branches.data.FirstOrDefault();
                    string query = $@"UPDATE ""@BLC_OCONF"" SET ""U_Branch"" = '{branch.id}' WHERE ""Code"" = 'ZH'";
                    GlobalVariables.oGFun.DoQuery(query);

                    EventHandler.oApplication.StatusBar.SetText($"✅ Found branch ID: {branch.id}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                }
                else
                {
                    EventHandler.oApplication.StatusBar.SetText("⚠️ No branch data found from ZenHR.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText($"❌ Error fetching branch: {ex.Message}", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }



        private string GetAccessTokenRefresh(string Url, string clientId, string clientSecret, string refreshToken, string Code, string RedirectUrl)
        {
            var token = OAuthHelper.RefreshAccessTokenAsync(Url, clientId, clientSecret, refreshToken, Code, RedirectUrl).GetAwaiter().GetResult();
            if (token.access_token != null)
            {
                string query = $@"UPDATE ""@BLC_OCONF"" SET ""U_Access""='{token.access_token}',""U_Refresh""='{token.refresh_token}',""U_Validity""='{DateTime.Now.AddSeconds(token.expires_in)}' WHERE ""Code""='ZH'";
                GlobalVariables.oGFun.DoQuery(query);
            }


            return token.access_token;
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
                                            if (frmConfiguration.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
                                                frmConfiguration.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE;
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
                            if (frmConfiguration.Mode != SAPbouiCOM.BoFormMode.fm_FIND_MODE & EventInfo.BeforeAction == true)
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
        private int GetImageResourceID(string resourceName)
        {
            // This is a placeholder function. You need to implement your logic for fetching the resource ID.
            int resourceId = -1; // Default to -1 if the resource is not found.

            try
            {
                // Example logic to get resource ID, replace with your actual resource management code
                // This is a mockup as SAP B1 might have its own resource management implementation
                // e.g., if you have a dictionary of resource names and IDs
                var resourceDictionary = new Dictionary<string, int>
        {
            { "images", 1001 } // Example resource name and ID
            // Add more resources as needed
        };

                if (resourceDictionary.ContainsKey(resourceName))
                {
                    resourceId = resourceDictionary[resourceName];
                }
            }
            catch (Exception ex)
            {
                // Handle exceptions if necessary
                Console.WriteLine("Error fetching resource ID: " + ex.Message);
            }

            return resourceId;
        }



        private  void SyncFinancialTypes()
        {
            
            try
            {
                int row = 0;
                List<SapLogin> list = new List<SapLogin>();
                string empUrl = $"{URLS.branchUrl}/{edBranch.Value}/financial_transaction_types";
                GlobalFunctions oFGN = new GlobalFunctions();
                //oStatic.Caption = "Please wait, fetching data from API...";
                var types = OAuthHelper.GetData<FinancialTypes>(empUrl, accessTokens.ToString());
                var log = new SapLogin
                {
                    CompanyDB = GlobalVariables.oCompany.CompanyDB,
                    UserName = Username.Value,
                    Password = Password.Value
                };
                var selectedTypes = types.data.Where(t => t.direction == "incomes" || t.direction == "deductions").ToList();


                var b1Session = oFGN.PostJsonRequest<B1Session>(URLS.Login, log, "POST");
                row = 1;
                foreach (var item in selectedTypes)
                {
                    //oStatic.Caption = $@"Syncing Financial Types (Incomes) ({row} of {selectedTypes.Count})...";
                    postIncome(item, b1Session.SessionId);

                    row++;
                }
                //oStatic.Caption = "Incomes and Deductions Center Sync Complete.";


            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText(ex.Message.ToString(), SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        private void postIncome(DatumFT _income, string sessionId)
        {
            try
            {
                GlobalFunctions oFGN = new GlobalFunctions();

                if (_income != null)
                {
                    string code = _income.id.ToString();
                    string name = string.IsNullOrEmpty(_income.name.en) ? "Unnamed Type" : _income.name.en;

                    string elGroup = _income.direction == "incomes" ? "A" :
                             _income.direction == "deductions" ? "D" : "N";

                    // ===================== 1️⃣ Check if record exists in SAP =====================
                    SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    string query = $@"SELECT ""Code"" FROM ""@OEMD"" WHERE ""Code""='{code}'";
                    rset.DoQuery(query);

                    // ===================== Building payload (UDT fields) to successfully getting Data on Master data UI =====================
                    var incomeData = new
                    {
                        Code = code,                                     // unique code for SAP
                        Name = name.Length > 50 ? name : name,     // trim name safely
                        U_ElGroup = elGroup,
                        U_EType = "Recurring",                  // Default as requested
                        U_ValTyp = "Variable",                  // Default as requested
                        U_PaidCat = "Salary",
                        U_Active = "Y"
                    };

                    // ===================== 3️⃣ Create or Update in SAP =====================
                    if (rset.RecordCount > 0)
                    {
                        // ✅ Record exists → Update
                        string updateUrl = $"{URLS.incomeUrl}('{code}')";
                        oFGN.PostJsonEmployeet<object>(updateUrl, incomeData, "PATCH", sessionId);

                        EventHandler.oApplication.StatusBar.SetText(
                            $"✅ Updated Financial Type: {name}",
                            SAPbouiCOM.BoMessageTime.bmt_Short,
                            SAPbouiCOM.BoStatusBarMessageType.smt_Success
                        );
                    }
                    else
                    {
                        // ❌ Record not exists → Create
                        oFGN.PostJsonEmployeet<object>(URLS.incomeUrl, incomeData, "POST", sessionId);

                        EventHandler.oApplication.StatusBar.SetText(
                            $"🆕 Created Financial Type: {name}",
                            SAPbouiCOM.BoMessageTime.bmt_Short,
                            SAPbouiCOM.BoStatusBarMessageType.smt_Success
                        );
                    }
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

        public void SaveOrUpdateOAuthConfig()
        {
            try
            {
                // Get UDO General Service for 'oconf'
                var companyService = GlobalVariables.oCompany.GetCompanyService();
                var oGeneralService = (SAPbobsCOM.GeneralService)companyService.GetGeneralService("OCONF");

                // Create parameter object to find record by Code
                var oParams = (SAPbobsCOM.GeneralDataParams)
                    oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams);
                oParams.SetProperty("Code", URLS.recordCode);

                SAPbobsCOM.GeneralData oGeneralData = null;

                try
                {
                    oGeneralData = oGeneralService.GetByParams(oParams);
                    oGeneralData.SetProperty("U_URL", this.url.Value);
                    oGeneralData.SetProperty("U_ID", this.clientID.Value);
                    oGeneralData.SetProperty("U_Secret", this.clientSecret.Value);
                    oGeneralData.SetProperty("U_Code", this.authorizationCode.Value);
                    oGeneralData.SetProperty("U_Access", this.accessToken.Value);
                    oGeneralData.SetProperty("U_Validity", this.tokenValidity.Value);
                    oGeneralData.SetProperty("U_Refresh", this.refreshToken.Value);
                    oGeneralData.SetProperty("U_Redirect", this.redirectUrl.Value);
                    oGeneralData.SetProperty("U_SURL", this.serviceLyerUrl.Value);
                    oGeneralData.SetProperty("U_Username", this.Username.Value);
                    oGeneralData.SetProperty("U_Password", this.Password.Value);

                    oGeneralService.Update(oGeneralData);

                    EventHandler.oApplication.StatusBar.SetText(
                     $"[OCONF] Configuration with Code '{URLS.recordCode}' updated successfully.",
                        SAPbouiCOM.BoMessageTime.bmt_Short,
                        SAPbouiCOM.BoStatusBarMessageType.smt_Success
                    );
                }
                catch
                {
                    // 🚀 Record not found — create a new one
                    oGeneralData = (SAPbobsCOM.GeneralData)
                        oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData);
                    oGeneralData.SetProperty("Code", URLS.recordCode);
                    oGeneralData.SetProperty("Name", URLS.recordCode);
                    oGeneralData.SetProperty("U_URL", this.url.Value);
                    oGeneralData.SetProperty("U_ID", this.clientID.Value);
                    oGeneralData.SetProperty("U_Secret", this.clientSecret.Value);
                    oGeneralData.SetProperty("U_Code", this.authorizationCode.Value);
                    oGeneralData.SetProperty("U_Access", this.accessToken.Value);
                    oGeneralData.SetProperty("U_Validity", this.tokenValidity.Value);
                    oGeneralData.SetProperty("U_Refresh", this.refreshToken.Value);
                    oGeneralData.SetProperty("U_Redirect", this.redirectUrl.Value);
                    oGeneralData.SetProperty("U_SURL", this.serviceLyerUrl.Value);
                    oGeneralData.SetProperty("U_Username", this.Username.Value);
                    oGeneralData.SetProperty("U_Password", this.Password.Value);

                    oGeneralService.Add(oGeneralData);

                    EventHandler.oApplication.StatusBar.SetText(
                      $"[OCONF] Configuration with Code '{URLS.recordCode}' added successfully.",
                        SAPbouiCOM.BoMessageTime.bmt_Short,
                        SAPbouiCOM.BoStatusBarMessageType.smt_Success
                    );
                }
            }
            catch (Exception ex)
            {
                int errCode;
                string errMsg;
                GlobalVariables.oCompany.GetLastError(out errCode, out errMsg);

               EventHandler.oApplication.StatusBar.SetText(
                    $"[OCONF Error] {errMsg ?? ex.Message}",
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Error
                );
            }
        }


    }
}

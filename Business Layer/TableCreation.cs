using Microsoft.VisualBasic;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Diagnostics;
using System.Windows.Forms;
using SAPbobsCOM;
namespace Payroll
{
	public class TableCreation
	{
        public TableCreation()
		{
            try
            {
                this.UploadData();
                this.ElementMaster();
                this.PayrollMaster();      
                this.PayrolProcess();
                this.PostiotnsUDT();
                this.ElementTransactions();
                this.SystemForms();
                this.Configuration();
                this.PRGLdetermination();

                #region Start Code for Views
                string vSchema = GlobalVariables.oCompany.CompanyDB;
                if (this.CheckViewExists("VW_PAYROLLGLDET") == false)
                {
                    try
                    {
                        string viewDefination = @"CREATE VIEW """ + vSchema + @""".VW_PAYROLLGLDET  AS SELECT
	                                          m.""U_PMCode"" PMCODE,CASE WHEN d.""U_PECode"" = 'ADV' 
	                                          THEN 'Advance' else d.""U_PECode"" end PECODE,
	                                          d.""U_PEGLDRC"" DRAC,d.""U_PEGLCRC"" CRAC 
	                                          FROM """ + vSchema + @""".""@PGDM"" m INNER JOIN """ + vSchema + @""".""@PGDM1"" d ON m.""DocEntry"" = d.""DocEntry"" 
	                                          WHERE m.""U_PMCode"" IS NOT NULL AND m.""U_PMCode"" <> ''
                                              UNION ALL SELECT ""U_PMCode"",'Salary',""U_BSDAC"",""U_BSCAC"" 
	                                          FROM """ + vSchema + @""".""@PGDM"" WHERE ""U_PMCode"" IS NOT NULL  AND ""U_PMCode"" <> ''
	                                          UNION ALL SELECT ""U_PMCode"",'Cash',""U_CASHAC"" ""U_BSDAC"",""U_CASHAC"" ""U_BSDAC"" 
	                                          FROM """ + vSchema + @""".""@PGDM"" WHERE ""U_PMCode"" IS NOT NULL 
	                                          AND ""U_PMCode"" <> ''";
                        CreateView(viewDefination);
                        EventHandler.oApplication.StatusBar.SetText("VW_PAYROLLGLDET Successfully Created");
                    }
                    catch (Exception ex)
                    {
                        EventHandler.oApplication.StatusBar.SetText("VW_PAYROLLGLDET " + ex.Message.ToString());
                    }
                }
                if (this.CheckViewExists("VW_PAYROLLPROCESS") == false)
                {
                    try
                    {
                        string viewDefination =
                 @"CREATE VIEW """ + vSchema + @""".VW_PAYROLLPROCESS AS 
  SELECT
      m.""U_PayrolID"",
      m.""U_Year"",
      m.""U_Month"",
      d.""U_ElGroup"",
      d.""U_EmpCode"",
      o.""CostCenter"",
      o.""bankBranch"",
      d.""U_Category"" AS ""U_Category"",
      d.""U_Amount"",
      m.""Remark""
  FROM """ + vSchema + @""".""@PPRO"" m
  INNER JOIN """ + vSchema + @""".""@PPRO1"" d 
      ON m.""DocEntry"" = d.""DocEntry""
  INNER JOIN """ + vSchema + @""".OHEM o 
      ON o.""Code"" = d.""U_EmpCode""";

                        CreateView(viewDefination);
                        EventHandler.oApplication.StatusBar.SetText("VW_PAYROLLPROCESS Successfully Created");
                    }
                    catch (Exception ex)
                    {
                        EventHandler.oApplication.StatusBar.SetText("VW_PAYROLLPROCESS " + ex.Message.ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.StatusBar.SetText("Table Creation Failed: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }
        #endregion End Code for Views

        private bool CheckViewExists(string ViewName)
        {
            try
            {
                SAPbobsCOM.Recordset rs = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                bool oFlag = true;
                string strQuery = "Select 1 from sys.objects Where SCHEMA_NAME='" + Strings.Trim(GlobalVariables.oCompany.CompanyDB) + "' and  OBJECT_NAME='" + Strings.Trim(ViewName) + "'";
                rs.DoQuery(strQuery);
                if (rs.EoF)
                    oFlag = false;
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

        private void CreateView(string ViewDefination)
        {
            try
            {
                SAPbobsCOM.Recordset rs = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                rs.DoQuery(ViewDefination);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rs);
                rs = null;
                GC.Collect();
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
        private void PRGLdetermination()
        {
            try

            {
                this.PayrolGLDeterminationHeader();
                this.PayrolGLDeterminationDetail();
                if (!GlobalVariables.oGFun.UDOExists("PGDM"))
                {
                    string[,] FindField = new string[,] { { "DocEntry", "DocEntry" }, { "DocNum", "DocNum" } };
                    GlobalVariables.oGFun.RegisterUDO("PGDM", "Payroll GL Determination", SAPbobsCOM.BoUDOObjType.boud_Document, FindField, SAPbobsCOM.BoYesNoEnum.tYES, "PGDM", "PGDM1");
                    FindField = null;
                }
            }

            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }


        private void PayrolGLDeterminationHeader()
        {
            try
            {
                GlobalVariables.oGFun.CreateTable("PGDM", "Payroll GLD Header", SAPbobsCOM.BoUTBTableType.bott_Document);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "PMCode", "PM Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "PMDesc", "PM Descripition", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "BSDAC", "Basic Dr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "BSDAD", "Basic Dr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "BSCAC", "Basic Cr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "BSCAD", "Basic Cr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "ARRDAC", "Arrear Dr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "ARRDAD", "Arrear Dr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "ARRCAC", "Arrear Cr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "ARRCAD", "Arrear Cr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "GRDAC", "Gratuity Dr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "GRDAD", "Gratuity Dr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "GRCAC", "Gratuity Cr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "GRCAD", "Gratuity Cr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "EOSDAC", "EOS Dr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "EOSDAD", "EOS Dr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "EOSCAC", "EOS Cr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "EOSCAD", "EOS Cr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "INTDAC", "Inc Tax Dr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "INTDAD", "Inc Tax Dr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "INTCAC", "Inc Tax Cr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "INTCAD", "Inc Tax Cr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "CASHAC", "Cash Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "CASHAD", "Cash Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);

                GlobalVariables.oGFun.CreateUserFields("@PGDM", "MCDAC", "Medical Ceiling Dr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "MCDAD", "Medical Ceiling Dr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "MCCAC", "Medical Ceiling Cr Act Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM", "MCCAD", "Medical Ceiling Cr Act Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }


        private void PayrolGLDeterminationDetail()
        {
            try
            {
                GlobalVariables.oGFun.CreateTable("PGDM1", "Payrol GL Determination Detail", SAPbobsCOM.BoUTBTableType.bott_DocumentLines);
                GlobalVariables.oGFun.CreateUserFields("@PGDM1", "GLDType", "GL Determination Type", SAPbobsCOM.BoFieldTypes.db_Alpha, 30);
                GlobalVariables.oGFun.CreateUserFields("@PGDM1", "PECode", "Pay Element Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PGDM1", "PEDesc", "Pay Element Description", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM1", "PEGLDRC", "Pay Element GL Dr Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM1", "PEGLDRD", "Pay Element GL Dr Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM1", "PEGLCRC", "Pay Element GL Cr Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PGDM1", "PEGLCRD", "Pay Element GL Cr Desc", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        public void PayrollMaster()
        {
            try

            {
                this.PayrollMasterHeader();
                this.PayrollMasterDetail();
                if (!GlobalVariables.oGFun.UDOExists("PPRM"))
                {
                    string[,] FindField = new string[,] { { "Code", "Element Code" }, { "Name", "Element Description" } };
                    GlobalVariables.oGFun.RegisterUDO("PPRM", "Payroll Master", SAPbobsCOM.BoUDOObjType.boud_MasterData, FindField, SAPbobsCOM.BoYesNoEnum.tYES, "PPRM", "PPRM1");
                    FindField = null;


                }
            }

            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
            finally
            {
            }
        }


        public void PayrollMasterHeader()
        {

            try
            {

                GlobalVariables.oGFun.CreateTable("PPRM", "Payroll Master Header", SAPbobsCOM.BoUTBTableType.bott_MasterData);
                GlobalVariables.oGFun.CreateUserFields("@PPRM", "AttAct", "Attendance Activation", SAPbobsCOM.BoFieldTypes.db_Alpha, 1, SAPbobsCOM.BoFldSubTypes.st_None, "", "N");
                GlobalVariables.oGFun.CreateUserFields("@PPRM", "TaxRate", "Tax Rate", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Percentage);
                GlobalVariables.oGFun.CreateUserFields("@PPRM", "TaxMin", "Tax Min Salary", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@PPRM", "TaxMax", "Tax Max Salary", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@PPRM", "SocRate", "Social Security Employee Rate", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Percentage);
                GlobalVariables.oGFun.CreateUserFields("@PPRM", "ComRate", "Social Security Employer Rate", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Percentage);
                GlobalVariables.oGFun.CreateUserFields("@PPRM", "SocMin", "Social Security Min Salary", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@PPRM", "SocMax", "Social Security Max Salary", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@PPRM", "SocMax", "Social Security Max Salary", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }

        public void PayrollMasterDetail()
        {

            try
            {
                GlobalVariables.oGFun.CreateTable("PPRM1", "Payroll Master Detail", SAPbobsCOM.BoUTBTableType.bott_MasterDataLines);
                GlobalVariables.oGFun.CreateUserFields("@PPRM1", "Payelm", "Pay Element", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PPRM1", "Desc", "Pay Element Description", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PPRM1", "ElType", "Element Type", SAPbobsCOM.BoFieldTypes.db_Alpha, 20);
                GlobalVariables.oGFun.CreateUserFields("@PPRM1", "PayValue", "Pay Value", SAPbobsCOM.BoFieldTypes.db_Numeric);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }

        public void PayrolProcess()
        {
            try

            {
                this.PayrolProcessHeader();
                this.PayrolProcessDetail();
                if (!GlobalVariables.oGFun.UDOExists("PPRO"))
                {
                    string[,] FindField = new string[,] { { "DocEntry", "DocEntry" }, { "DocNum", "DocNum" } };
                    GlobalVariables.oGFun.RegisterUDO("PPRO", "Payrol Processing Data", SAPbobsCOM.BoUDOObjType.boud_Document, FindField, SAPbobsCOM.BoYesNoEnum.tYES, "PPRO", "PPRO1");
                    FindField = null;
                }
            }

            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        public void PayrolProcessHeader()
        {

            try
            {
                GlobalVariables.oGFun.CreateTable("PPRO", "Payrol Process Header", SAPbobsCOM.BoUTBTableType.bott_Document);
                GlobalVariables.oGFun.CreateUserFields("@PPRO", "PayrolID", "Payrol ID", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PPRO", "Year", "Year", SAPbobsCOM.BoFieldTypes.db_Alpha, 20);
                GlobalVariables.oGFun.CreateUserFields("@PPRO", "Month", "Month", SAPbobsCOM.BoFieldTypes.db_Alpha, 20);
                GlobalVariables.oGFun.CreateUserFields("@PPRO", "CurrId", "Currency", SAPbobsCOM.BoFieldTypes.db_Alpha, 20);
                GlobalVariables.oGFun.CreateUserFields("@PPRO", "ExchRate", "ExchRate", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Rate);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        public void PayrolProcessDetail()
        {

            try
            {
                GlobalVariables.oGFun.CreateTable("PPRO1", "Payrol Process Detail", SAPbobsCOM.BoUTBTableType.bott_DocumentLines);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "EmpCode", "Employee Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "Category", "Category", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "DocNum", "DocNum", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "BPLId", "BPLId", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "ElGroup", "ElGroup", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "Amount", "Amount", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "OTGNo", "OTGNo", SAPbobsCOM.BoFieldTypes.db_Numeric, 11);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "PostStatus", "PostStatus", SAPbobsCOM.BoFieldTypes.db_Alpha, 10);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "JENO", "JENO", SAPbobsCOM.BoFieldTypes.db_Numeric, 11);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "GAmount", "GAmount", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "ProInSal", "Process In Salary", SAPbobsCOM.BoFieldTypes.db_Alpha, 1);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "PayDate", "PayDate", SAPbobsCOM.BoFieldTypes.db_Date, 8);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "SSBasic", "S.S Basic", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "TaxableAmt", "Taxable Amount", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Rate);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "TaxExemAmt", "TaxExemAmt", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Rate);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "Taxable", "Taxable", SAPbobsCOM.BoFieldTypes.db_Alpha, 1);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "FixTax", "Fix Tax", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "TaxPer", "Tax%", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Rate);
                GlobalVariables.oGFun.CreateUserFields("@PPRO1", "ElTaxPer", "Tax Per", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Percentage);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }

        public void UploadData()
        {
            try

            {
                this.UploadHeader();
                this.UploadDetail();
                if (!GlobalVariables.oGFun.UDOExists("UT_OUPL"))
                {
                    string[,] FindField = new string[,] { { "DocEntry", "DocEntry" }, { "DocNum", "DocNum" } };
                    GlobalVariables.oGFun.RegisterUDO("UT_OUPL", "UploadData", SAPbobsCOM.BoUDOObjType.boud_Document, FindField, SAPbobsCOM.BoYesNoEnum.tYES, "OUPL", "UPL1");
                    FindField = null;
                }
            }

            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        public void UploadHeader()
        {

            try
            {
                GlobalVariables.oGFun.CreateTable("OUPL", "Payrol Process Header", SAPbobsCOM.BoUTBTableType.bott_Document);
                GlobalVariables.oGFun.CreateUserFields("@OUPL", "Year", "Year", SAPbobsCOM.BoFieldTypes.db_Alpha, 11);
                GlobalVariables.oGFun.CreateUserFields("@OUPL", "Month", "Month", SAPbobsCOM.BoFieldTypes.db_Alpha, 11);

            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        public void UploadDetail()
        {

            try
            {
                GlobalVariables.oGFun.CreateTable("UPL1", "Payrol Process Detail", SAPbobsCOM.BoUTBTableType.bott_DocumentLines);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "EmpCode", "Employee Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "Transaction_Type", "transaction_type", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "Type", "type", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "ElCode", "Element Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "ElName", "Element Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 200);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "ElGroup", "ElGroup", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "Amount", "Amount", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "BAmount", "Amount", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "Add", "Addition", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "Ded", "Deduction", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "Con", "Contribution", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "Overtime", "Overtime", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "Tax", "Tax", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);
                GlobalVariables.oGFun.CreateUserFields("@UPL1", "Net", "Net Pay", SAPbobsCOM.BoFieldTypes.db_Float, 20, SAPbobsCOM.BoFldSubTypes.st_Sum);

            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        #region Upload Data
 

        #endregion

        #region PR GL Determination

        private void PayrollGLUDT()
        {
            GlobalVariables.oGFun.CreateTable("OGLD", "Payrol GL Determination Detail", SAPbobsCOM.BoUTBTableType.bott_NoObject);
            GlobalVariables.oGFun.CreateUserFields("@OGLD", "Dept", "Department", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "Debit", "Debit Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "Credit", "Credit Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "AddCo", "Addtional Course Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "AddCoc", "Addtional Course Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);

            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "CreHD", "Credit Hours Differences Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "CreHDc", "Credit Hours Differences Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "EduK", "Education Allowance (Kids) Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "EduKc", "Education Allowance (Kids) Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "HouAl", "Housing Allowance Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "HouAlc", "Housing Allowance Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "Loan", "Loan Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "Loanc", "Loan Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "LoSet", "Loan Settlement Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "LoSetc", "Loan Settlement Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "MonEr", "Monthly Errors Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "MonErc", "Monthly Errors Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "OldAl", "Old Staff Allowance Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "OldAlc", "Old Staff Allowance Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "OthAl", "Other Allowance", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "OthAlc", "Other Allowance Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "OverTime", "colRovertime Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "OverTimec", "colRovertime Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "OthInc", "Other Income Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "OthIncc", "Other Income Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "PerLo", "Personal Loan Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "PerLoc", "Personal Loan Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "PosAl", "Position Allowance Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "PosAlc", "Position Allowance Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "SalAd", "Salary Advance Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "SalAdc", "Salary Advance Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "SpeAl", "Special Allowance Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "SpeAlc", "Special Allowance Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "TaxEr", "Tax Errors Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "TaxErc", "Tax Errors Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "Trans", "Transportation Allowance Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "Transc", "Transportation Allowance Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "UniAl", "University Allowance Account", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);
            GlobalVariables.oGFun.CheckAndCreateDefaultUserFieldwithSystemTable("@OGLD", "UniAlc", "University Allowance Clearing", BoFieldTypes.db_Alpha, BoFldSubTypes.st_None, 50, SAPbobsCOM.UDFLinkedSystemObjectTypesEnum.ulChartOfAccounts);





        }

        #endregion PR GL Determination
        public void ElementMaster()
        {
            try

            {
                this.ElementMasterHeader();
                if (!GlobalVariables.oGFun.UDOExists("OEMD"))
                {
                    string[,] FindField = new string[,] { { "Code", "Element Code" }, { "Name", "Element Description" } };
                    GlobalVariables.oGFun.RegisterUDO("OEMD", "Element Master Data", SAPbobsCOM.BoUDOObjType.boud_MasterData, FindField, SAPbobsCOM.BoYesNoEnum.tNO, "OEMD");
                    FindField = null;
                }
            }

            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        public void ElementMasterHeader()
        {

            try
            {

                GlobalVariables.oGFun.CreateTable("OEMD", "Element Master Data", SAPbobsCOM.BoUTBTableType.bott_MasterData);
                GlobalVariables.oGFun.CreateUserFields("@OEMD", "ElGroup", "Element Group", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@OEMD", "EType", "Element Type", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@OEMD", "ValTyp", "Value Type", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@OEMD", "PaidCat", "Paid Category", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@OEMD", "Remarks", "Reamrks", SAPbobsCOM.BoFieldTypes.db_Memo, 800);
                GlobalVariables.oGFun.CreateUserFields("@OEMD", "Active", "Active", SAPbobsCOM.BoFieldTypes.db_Alpha, 1);
                GlobalVariables.oGFun.CreateUserFields("@OEMD", "ProInSal", "Process In Salary", SAPbobsCOM.BoFieldTypes.db_Alpha, 1);
                GlobalVariables.oGFun.CreateUserFields("@OEMD", "Limit", "Limit", SAPbobsCOM.BoFieldTypes.db_Numeric, 11);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        #region elementtransactions
        public void ElementTransactions()
        {
            try

            {
                this.ElementTransactionHeader();
                this.ElementTransactionDetail();
                if (!GlobalVariables.oGFun.UDOExists("PETR"))
                {
                    string[,] FindField = new string[,] { { "DocEntry", "DocEntry" }, { "DocNum", "DocNum" } };
                    GlobalVariables.oGFun.RegisterUDO("PETR", "ETD", SAPbobsCOM.BoUDOObjType.boud_Document, FindField, SAPbobsCOM.BoYesNoEnum.tYES, "PETR", "PETR1");
                    FindField = null;
                }
            }

            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
            finally
            {
            }
        }
        public void ElementTransactionHeader()
        {

            try
            {
                GlobalVariables.oGFun.CreateTable("PETR", "Element Transaction Header", SAPbobsCOM.BoUTBTableType.bott_Document);
                GlobalVariables.oGFun.CreateUserFields("@PETR", "EmpCode", "Employee Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
                GlobalVariables.oGFun.CreateUserFields("@PETR", "EmpName", "Employee Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PETR", "BSalary", "Basic Salary", SAPbobsCOM.BoFieldTypes.db_Numeric, 11);
                GlobalVariables.oGFun.CreateUserFields("@PETR", "GSalary", "Gross Salary", SAPbobsCOM.BoFieldTypes.db_Numeric, 11);
                GlobalVariables.oGFun.CreateUserFields("@PETR", "Reference", "Reference", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PETR", "Year", "Year", SAPbobsCOM.BoFieldTypes.db_Alpha, 20);
                GlobalVariables.oGFun.CreateUserFields("@PETR", "Month", "Month", SAPbobsCOM.BoFieldTypes.db_Alpha, 20);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        public void ElementTransactionDetail()
        {

            try
            {
                GlobalVariables.oGFun.CreateTable("PETR1", "Element Transaction Detail", SAPbobsCOM.BoUTBTableType.bott_DocumentLines);
                GlobalVariables.oGFun.CreateUserFields("@PETR1", "PayElm", "Pay Element", SAPbobsCOM.BoFieldTypes.db_Alpha, 20);
                GlobalVariables.oGFun.CreateUserFields("@PETR1", "PayDesc", "Pay Element Description", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("@PETR1", "ElType", "Element Type", SAPbobsCOM.BoFieldTypes.db_Alpha, 20);
               
                GlobalVariables.oGFun.CreateUserFields("@PETR1", "PayValue", "Pay Value", SAPbobsCOM.BoFieldTypes.db_Numeric);
            }
            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
        }
        private void SystemForms()
        {
            try
            {

 
                GlobalVariables.oGFun.CreateUserFields("OHEM", "JobTitle", "JobTitle", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);
                GlobalVariables.oGFun.CreateUserFields("OHEM", "Department", "Department", SAPbobsCOM.BoFieldTypes.db_Alpha, 100);

            }
            catch (Exception ex)
            {
                throw ex;
            }

        }
        #endregion elementmaster

        #region Postitons

        private void PostiotnsUDT()
        {
            GlobalVariables.oGFun.CreateTable("OPOS", "Employees Postions", SAPbobsCOM.BoUTBTableType.bott_NoObject);
            GlobalVariables.oGFun.CreateUserFields("@OPOS", "dCode", "Postions Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CreateUserFields("@OPOS", "dName", "Postion Name", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);

        }

        #endregion Postitons


        #region Config


        public void Configuration()
        {
            try

            {
                this.ConfigurationTable();
                if (!GlobalVariables.oGFun.UDOExists("OCONF"))
                {
                    string[,] FindField = new string[,] { { "DocEntry", "DocEntry" } };
                    GlobalVariables.oGFun.RegisterUDO("OCONF", "ZHConfiguration", SAPbobsCOM.BoUDOObjType.boud_MasterData, FindField, SAPbobsCOM.BoYesNoEnum.tYES, "BLC_OCONF", "");
                    FindField = null;
                }
            }

            catch (Exception ex)
            {
                EventHandler.oApplication.MessageBox(ex.Message);
            }
            finally
            {
            }
        }


        private void ConfigurationTable()
        {
            GlobalVariables.oGFun.CreateTable("BLC_OCONF", "ZenHR-Configuration", SAPbobsCOM.BoUTBTableType.bott_MasterData);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "URL", "ZenHr URL", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "Redirect", "Redirect URL", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "ID", "Client ID", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "Secret", "Client Secret", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "Code", "Authorization Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "Access", "Access Token", SAPbobsCOM.BoFieldTypes.db_Memo);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "Validity", "Token Validity", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "Refresh", "Refresh Token", SAPbobsCOM.BoFieldTypes.db_Memo);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "SURL", "Service Layer URL", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "Username", "Username", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "Password", "Password", SAPbobsCOM.BoFieldTypes.db_Alpha, 250);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "Branch", "Branch", SAPbobsCOM.BoFieldTypes.db_Alpha, 50);
            GlobalVariables.oGFun.CreateUserFields("@BLC_OCONF", "DimCode", "Dimension Code", SAPbobsCOM.BoFieldTypes.db_Alpha, 11);


        }

        #endregion Postitons
    }

}

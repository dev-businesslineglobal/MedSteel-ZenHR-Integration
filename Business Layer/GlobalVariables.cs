using Microsoft.VisualBasic;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Diagnostics;
using System.Windows.Forms;
using Payroll.Models;
namespace Payroll
{

	/// <summary>
	/// GGlobally whatever variable do you want declare here 
	/// We can use any class and module from here  
	/// </summary>
	/// <remarks></remarks>
	public static class GlobalVariables
	{

		#region " ... Common For SAP ..."
		public static SAPbobsCOM.Company oCompany;
		public static GlobalFunctions oGFun = new GlobalFunctions();
		public static SAPbouiCOM.Form oForm;
        public static SAPbouiCOM.Application oApplication;

       

        #endregion

        #region " ... Common For Forms ..."

        //ElementMasterData
        public static string salarybrID = "SalaryBR";
        public static string salarybrxml = "Presentation_Layer.Transactions.SalaryBR.xml";
        public static SalaryBR oSalaryBR = new SalaryBR();

        public static string glID = "OGLD";
        public static string glxml = "Presentation_Layer.Masters.GL.xml";
        public static PayrollGL oGL = new PayrollGL();

        public static string oConfigID = "OCONF";
        public static string oConfigXml = "Presentation_Layer.Masters.Configuration.xml";
        public static Configuration oConfig = new Configuration();

        public static string PostionsID = "OPOS";
        public static string PostionsXML = "Presentation_Layer.Masters.Postions.Xml";
        public static Positions oPostions = new Positions();

        public static string DepartmentID = "ODEPT";
        public static string DepartmentXml = "Presentation_Layer.Masters.Departments.xml";
        public static Departments oDepartment = new Departments();

        public static string payrollmasterID = "PPRM";
        public static string payrollmasterxml = "Presentation_Layer.Masters.PayrollMaster.xml";
        public static PayrollMaster oPayrollMaster = new PayrollMaster();

        public static string payrolprocessID = "PPRO";
        public static string payrolprocessxml = "Presentation_Layer.Transactions.PayrolProcess.xml";
        public static PayrolProcess oPayrolProcess = new PayrolProcess();

        public static string payrolpaymentID = "PPRO1";
        public static string payrolpaymentxml = "Presentation_Layer.Transactions.PayrolPayment.xml";
        public static PayrolPayment oPayrolPayment = new PayrolPayment();

        public static string elementtransactionID = "PETR";
        public static string elementtransactionxml = "Presentation_Layer.Transactions.ElementTransactions.xml";
        public static ElementTransactions oElementTransaction = new ElementTransactions();
        public static string viewjeID = "frmViewJE";
        public static string viewjexml = "Presentation_Layer.Transactions.frmViewJE.xml";
        public static ViewJE oViewJE = new ViewJE();

        public static string payrollistID = "PayrolList";
        public static string payrollistxml = "Presentation_Layer.Transactions.PayrolList.xml";
        public static PayrolList oPayrolList = new PayrolList();

        public static string gldeterminationID = "PGDM";
        public static string gldeterminationxml = "Presentation_Layer.Transactions.PRGLDetermination.xml";
        public static PRGLDetermination oGldetermination = new PRGLDetermination();
        public static string elementmasterID = "OEMD";
        public static string elementmasterXML = "Presentation_Layer.Masters.ElementMasterData.xml";
        public static ElementMasterData oElementMaster = new ElementMasterData();

        public static string uploaddataID = "OUPL";
        public static string uploaddataXML = "Presentation_Layer.Transactions.UploadData.xml";
        public static UploadData oUploadData = new UploadData();


        #endregion

        #region " ... Gentral Purpose ..."
        public static long v_RetVal;
        public static int v_ErrCode;
        public static string v_ErrMsg = "";
        public static string addonName = "Payroll";
		public static string sQuery = "";
			#endregion
	}
}

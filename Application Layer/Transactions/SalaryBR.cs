using Payroll.Models;
using System;

namespace Payroll
{
    public class SalaryBR
    {
        SAPbouiCOM.Form frmSalaryBR;
        private SAPbouiCOM.DataTable dtSalaryBR;
        public SalaryEmployeeData globaldata = new SalaryEmployeeData();
        public PayrollGroup payrolldata = new PayrollGroup();
        private SAPbouiCOM.Matrix mtSalaryBR;
        private SAPbouiCOM.Column colElCode, colElName, colDocNum, colDRAmt, colCRAmt, colRemark;
        public string sEmpCode, sEmpName, sPayrollId, sPeriod, sDate, sSalaryUnit, sCurrId;
        private SAPbouiCOM.EditText txtEmpCode, txtEmpName;
        private decimal DRAmt = 0, CRAmt = 0;
        public void LoadSalaryBR(string Table = "")
        {
            try
            {
                GlobalVariables.oGFun.LoadXML(frmSalaryBR, GlobalVariables.salarybrID, GlobalVariables.salarybrxml);
                frmSalaryBR = EventHandler.oApplication.Forms.Item(GlobalVariables.salarybrID);
                SAPbobsCOM.Recordset rset = GlobalVariables.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                this.txtEmpCode = this.frmSalaryBR.Items.Item("txtEmpCode").Specific;
                this.txtEmpName = this.frmSalaryBR.Items.Item("txtEmpName").Specific;
                dtSalaryBR = frmSalaryBR.DataSources.DataTables.Item("dtSalaryBR");
                mtSalaryBR = frmSalaryBR.Items.Item("mtSalaryBR").Specific;
                colElCode = mtSalaryBR.Columns.Item("colElCode");
                colElName = mtSalaryBR.Columns.Item("colElName");
                colDocNum = mtSalaryBR.Columns.Item("colDocNum");
                colDRAmt = mtSalaryBR.Columns.Item("colDRAmt");
                colCRAmt = mtSalaryBR.Columns.Item("colCRAmt");
                colRemark = mtSalaryBR.Columns.Item("colRemark");
                colElCode.DataBind.Bind("dtSalaryBR", "ElCode");
                colElName.DataBind.Bind("dtSalaryBR", "ElName");
                colDocNum.DataBind.Bind("dtSalaryBR", "DocNum");
                colDRAmt.DataBind.Bind("dtSalaryBR", "DRAmt");
                colCRAmt.DataBind.Bind("dtSalaryBR", "CRAmt");
                colRemark.DataBind.Bind("dtSalaryBR", "Remark");
                System.Data.DataTable dtElement = new System.Data.DataTable();
                dtElement.Columns.Add("ElCode", typeof(string));
                dtElement.Columns.Add("ElName", typeof(string));
                this.txtEmpCode.Value = sEmpCode;
                this.txtEmpName.Value = sEmpName;
                if (this.globaldata != null)
                {
                    if (globaldata.breakDownList != null)
                    {
                        // Clear existing rows
                        this.dtSalaryBR.Rows.Clear();

                        // ------------------------------
                        // Add Basic Salary Row
                        // ------------------------------
                        this.dtSalaryBR.Rows.Add(1);
                        int idx = this.dtSalaryBR.Rows.Count - 1;

                        this.dtSalaryBR.SetValue("ElCode", idx, "Salary");
                        this.dtSalaryBR.SetValue("ElName", idx, "Basic Salary");
                        this.dtSalaryBR.SetValue("DRAmt", idx, globaldata.basicSalary.ToString() ?? "0");

                        // ------------------------------
                        // Add Breakdown List (Additions / Deductions)
                        // ------------------------------
                        foreach (var item in globaldata.breakDownList)
                        {
                            this.dtSalaryBR.Rows.Add(1);
                            idx = this.dtSalaryBR.Rows.Count - 1;

                            this.dtSalaryBR.SetValue("ElCode", idx, item.elementCode );
                            this.dtSalaryBR.SetValue("ElName", idx, item.elementName );

                            string amount = item.amount.ToString() ?? "0";
                            string transType = item.transaction_type?.ToLower() ?? "";

                            if (transType == "deductions" ||
                                transType == "company_contributions" ||
                                transType == "SocialSecurity" ||
                                transType == "tax")
                            {
                                this.dtSalaryBR.SetValue("CRAmt", idx, amount);
                            }
                            else
                            {
                                this.dtSalaryBR.SetValue("DRAmt", idx, amount);
                            }
                        }

                        // ------------------------------
                        // Add Absence Details
                        // ------------------------------
                        if (globaldata.absenceDetails != null)
                        {
                            foreach (var item in globaldata.absenceDetails)
                            {
                                this.dtSalaryBR.Rows.Add(1);
                                idx = this.dtSalaryBR.Rows.Count - 1;

                                this.dtSalaryBR.SetValue("ElCode", idx, item.id.ToString() ?? "");
                                this.dtSalaryBR.SetValue("ElName", idx, item.type ?? "");
                                this.dtSalaryBR.SetValue("DRAmt", idx, item.amount.ToString() ?? "0");
                            }
                        }
                    }

                }

                if (this.payrolldata != null)
                {
                    if (payrolldata.Details != null)
                    {
                        this.dtSalaryBR.Rows.Clear();
                        int index1 = this.dtSalaryBR.Rows.Count;
                        this.dtSalaryBR.Rows.Add(1);
                        this.dtSalaryBR.SetValue("ElCode", index1, "Salary");
                        this.dtSalaryBR.SetValue("ElName", index1, "Basic Salary");
                        this.dtSalaryBR.SetValue("DRAmt", index1, payrolldata.basicSalary);
                        foreach (var item in payrolldata.Details)
                        {

                            int index = this.dtSalaryBR.Rows.Count;
                            this.dtSalaryBR.Rows.Add(1);
                            this.dtSalaryBR.SetValue("ElCode", index, item.elementCode);
                            this.dtSalaryBR.SetValue("ElName", index, item.elementName);
                            if (item.transaction_type == "deductions" || item.transaction_type == "company_contributions" || item.transaction_type == "SocialSecurity" || item.transaction_type == "Tax")
                            {
                                this.dtSalaryBR.SetValue("CRAmt", index, item.amount.ToString());


                            }
                            else
                            {
                                this.dtSalaryBR.SetValue("DRAmt", index, item.amount.ToString());

                            }


                        }

                    }
                }

                //if (this.sdtSalaryBR == null)
                //{
                //    string strQuery = "";
                //    if (sPeriod != null)

                //        if(Table=="PPROH")
                //        {
                //            strQuery = @"SELECT d.""U_Category"", IFNULL(o.""Name"", d.""U_Category"") AS ""Name"", CASE WHEN d.""U_ElGroup"" IN ('S','A','R') THEN ""U_Amount"" ELSE 0 END DRAMT,
                //                    CASE WHEN d.""U_ElGroup"" NOT IN ('S', 'A','R') THEN ""U_Amount"" ELSE 0 END CRAMT,""U_DocNum"" FROM ""@PPROH"" m
                //                    INNER JOIN ""@PPROH1"" d ON m.""DocEntry"" = d.""DocEntry""
                //                    LEFT JOIN ""@OEMD"" o ON o.""Code"" = d.""U_Category""
                //                    WHERE m.""U_PayrolID"" = '" + this.sPayrollId + @"' AND m.""U_Period"" = '" + this.sPeriod + @"' AND d.""U_EmpCode"" = '" + sEmpCode + @"'
                //                    AND ""U_Amount"" <> 0 ORDER BY d.""VisOrder""";

                //        }
                //        else
                //        {
                //            strQuery = @"SELECT d.""U_Category"", IFNULL(o.""Name"", d.""U_Category"") AS ""Name"", CASE WHEN d.""U_ElGroup"" IN ('S','A','R') THEN ""U_Amount"" ELSE 0 END DRAMT,
                //                    CASE WHEN d.""U_ElGroup"" NOT IN ('S', 'A','R') THEN ""U_Amount"" ELSE 0 END CRAMT,""U_DocNum"" FROM ""@PPRO"" m
                //                    INNER JOIN ""@PPRO1"" d ON m.""DocEntry"" = d.""DocEntry""
                //                    LEFT JOIN ""@OEMD"" o ON o.""Code"" = d.""U_Category""
                //                    WHERE m.""U_PayrolID"" = '" + this.sPayrollId + @"' AND m.""U_Period"" = '" + this.sPeriod + @"' AND d.""U_EmpCode"" = '" + sEmpCode + @"'
                //                    AND ""U_Amount"" <> 0 ORDER BY d.""VisOrder""";
                //        }



                //    else
                //        strQuery = @"SELECT d.""U_Category"", IFNULL(o.""Name"", d.""U_Category"") AS ""Name"", CASE WHEN d.""U_ElGroup"" IN ('S','A','R') THEN ""U_Amount"" ELSE 0 END DRAMT,
                //                    CASE WHEN d.""U_ElGroup"" NOT IN ('S', 'A','R') THEN ""U_Amount"" ELSE 0 END CRAMT,'' ""U_DocNum"" FROM ""@PPRODW"" m
                //                    INNER JOIN ""@PPRODW1"" d ON m.""DocEntry"" = d.""DocEntry""
                //                    LEFT JOIN ""@OEMD"" o ON o.""Code"" = d.""U_Category""
                //                    WHERE m.""U_PayrolID"" = '" + this.sPayrollId + @"' AND m.""U_SalUnit"" = '" + this.sSalaryUnit + @"'
                //                    AND m.""U_CurrId"" = '" + this.sCurrId + @"' AND m.""U_Date"" = '" + sDate + @"' AND d.""U_EmpCode"" = '" + sEmpCode + @"'
                //                    AND ""U_Amount"" <> 0 ORDER BY d.""VisOrder""";
                //    rset.DoQuery(strQuery);
                //    if (rset.RecordCount > 0)
                //    {
                //        this.dtSalaryBR.Rows.Clear();
                //        for (int i = 0; i < rset.RecordCount; i++)
                //        {
                //            this.dtSalaryBR.Rows.Add(1);
                //            int index = this.dtSalaryBR.Rows.Count - 1;
                //            this.dtSalaryBR.SetValue("ElCode", index, Convert.ToString(rset.Fields.Item("U_Category").Value));
                //            this.dtSalaryBR.SetValue("ElName", index, Convert.ToString(rset.Fields.Item("Name").Value));
                //            this.dtSalaryBR.SetValue("DocNum", index, Convert.ToString(rset.Fields.Item("U_DocNum").Value));
                //            this.dtSalaryBR.SetValue("DRAmt", index, Convert.ToString(rset.Fields.Item("DRAMT").Value));
                //            this.dtSalaryBR.SetValue("CRAmt", index, Convert.ToString(rset.Fields.Item("CRAMT").Value));
                //            this.dtSalaryBR.SetValue("Remark", index, "");
                //            rset.MoveNext();
                //        }
                //    }
                //}
                //else
                //{
                //    this.dtSalaryBR.Rows.Clear();
                //    if (sdtSalaryBR != null && sdtSalaryBR.Rows.Count > 0)
                //    {
                //        System.Data.DataRow dr1 = null;
                //        System.Data.DataRow[] dra = null;
                //        dtElement.Rows.Clear();
                //        string strQuery = @"SELECT ""Code"",""Name"" FROM ""@OEMD""";
                //        rset.DoQuery(strQuery);
                //        if (rset.RecordCount > 0)
                //        {
                //            for (int i = 0; i < rset.RecordCount; i++)
                //            {
                //                dr1 = dtElement.NewRow();
                //                dr1["ElCode"] = Convert.ToString(rset.Fields.Item("Code").Value);
                //                dr1["ElName"] = Convert.ToString(rset.Fields.Item("Name").Value);
                //                dtElement.Rows.Add(dr1);
                //                rset.MoveNext();
                //            }
                //        }
                //        foreach (System.Data.DataRow dr in sdtSalaryBR.Rows)
                //        {
                //            decimal.TryParse(Convert.ToString(dr["DRAmount"]), out DRAmt);
                //            decimal.TryParse(Convert.ToString(dr["CRAmount"]), out CRAmt);
                //            if (DRAmt != 0 || CRAmt != 0)
                //            {
                //                dra = dtElement.Select("ElCode = '"+ Convert.ToString(dr["ElCode"]) + "'");
                //                int index = this.dtSalaryBR.Rows.Count;
                //                this.dtSalaryBR.Rows.Add(1);
                //                this.dtSalaryBR.SetValue("ElCode", index, Convert.ToString(dr["ElCode"]));
                //                if (dra.Length > 0)
                //                    this.dtSalaryBR.SetValue("ElName", index, dra[0]["ElName"]);
                //                else
                //                    this.dtSalaryBR.SetValue("ElName", index, Convert.ToString(dr["ElCode"]));
                //                this.dtSalaryBR.SetValue("DocNum", index, Convert.ToString(dr["DocNum"]));
                //                this.dtSalaryBR.SetValue("DRAmt", index, Convert.ToString(dr["DRAmount"]));
                //                this.dtSalaryBR.SetValue("CRAmt", index, Convert.ToString(dr["CRAmount"]));
                //                this.dtSalaryBR.SetValue("Remark", index, Convert.ToString(dr["Remark"]));
                //            }
                //        }
                //    }
                //}
                mtSalaryBR.LoadFromDataSource();
            }
            catch (Exception ex)
            {
                GlobalVariables.oApplication.StatusBar.SetText("Load XML Method in Element Master Data Failed:" + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
            }
        }
        public void ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, ref bool BubbleEvent)
        {
        }
        public void FormDataEvent(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, ref bool BubbleEvent)
        {
        }
        public void MenuEvent(ref SAPbouiCOM.MenuEvent pVal, ref bool BubbleEvent)
        {
        }
    }
}

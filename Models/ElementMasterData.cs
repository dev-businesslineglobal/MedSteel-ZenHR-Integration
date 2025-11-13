using Microsoft.VisualBasic.Logging;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{
    public class PayrollElement
    {
        public string ElCode { get; set; }
        public string ElType { get; set; }
        public string ElGroup { get; set; }
        public string ValTyp { get; set; }
        public string PaidCat { get; set; }
        public decimal PayValue { get; set; }
        public string ProInSal { get; set; }
        public string Limit { get; set; }
        public string CalcFrom { get; set; }
        public string Taxable { get; set; }
        public string ElTaxPer { get; set; }
    }




    public class SalaryEmployeeData
    {
        public string employeeCode { get; set; }
        public string employeeName { get; set; }
        public string position { get; set; }
        public string department { get; set; }

        public int totalDays { get; set; }
        public float workedDays { get; set; }
        public float absenceDays { get; set; }

        public float basicSalary { get; set; }
        public float netSalary { get; set; }
        public int grossSalary { get; set; }
        public List< Absence> absenceDetails { get; set; }
        public float totalAddition { get; set; }
        public float totalDeduction { get; set; }
        public float totalContributions { get; set; }
        public float totalTax { get; set; }
        public float totalOvertime { get; set; }

        public List<BreakDown> breakDownList { get; set; }
    }

    public class BreakDown
    {
        public int elementCode { get; set; }
        public string elementName { get; set; }
        public float amount { get; set; }
        public float absence { get; set; }
        public string transaction_type { get; set; }
        public string type { get; set; }
    }

    public class Absence
    {
        public int id { get; set; }
        public string name { get; set; }
        public string type { get; set; }
        public float amount { get; set; }
        public string currency { get; set; }
        public string exchange_amount { get; set; }
    }
}

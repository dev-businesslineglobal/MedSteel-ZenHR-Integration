using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{
    public class Salary
    {
        public int current_page { get; set; }
        public int per_page { get; set; }
        public int total_number_of_records { get; set; }
        public int total_pages { get; set; }
        public SalaryData[] data { get; set; }
        public int exp { get; set; }
    }

    public class SalaryData
    {
        public int id { get; set; }
        public int employee_id { get; set; }
        public float days_worked { get; set; }
        public int month { get; set; }
        public int year { get; set; }
        public DateTime from_date { get; set; }
        public DateTime to_date { get; set; }
        public string status { get; set; }
        public object incomes_and_deductions { get; set; }
        public object company_contributions { get; set; }
        public float? basic_salary { get; set; }
        public string basic_salary_currency { get; set; }
        public float? ss_salary { get; set; }
        public string ss_salary_currency { get; set; }
        public float? worth_salary { get; set; }
        public string worth_salary_currency { get; set; }
        public float? total_salary { get; set; }
        public string total_salary_currency { get; set; }
        public float? net_income { get; set; }
        public string net_income_currency { get; set; }
        public float? net_deduction { get; set; }
        public string net_deduction_currency { get; set; }
        public float absence { get; set; }
        public int financial_datum_id { get; set; }
        public float absence_amount { get; set; }
        public string absence_amount_currency { get; set; }
        public string timeoff_balance { get; set; }
        public float overtime_duration { get; set; }
        public float part_time_salary { get; set; }
        public string part_time_salary_currency { get; set; }
        public object part_time_transactions { get; set; }
        public int professional_datum_id { get; set; }
        public object out_of_payroll { get; set; }
    }

    public class PayrollData
    {
        public string id { get; set; }
        public double Addition { get; set; }
        public double Deduction { get; set; }
        public double Contribution { get; set; }
        public double Netpay { get; set; }
        public string department { get; set; }

    }

    public class ProcessedJEData
    {
        public string id { get; set; }
        public int DocNum { get; set; }
        public int JournalEntryNo { get; set; }
       

    }
    public class EmployeeData
    {
        public int DocNum { get; set; }
        public int JournalEntryNo { get; set; }
    }

}

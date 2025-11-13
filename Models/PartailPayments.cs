using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{
    public class PartailPayments
    {
        public string EmpCode { get; set; }
        public double PartailNetPay { get; set; }

     
    }

    public class JEPayments
    {
        public string EmpCode { get; set; }
        public long DocEntry { get; set; }
        public string Department { get; set; }
        public string Position { get; set; }
        public double NetPay { get; set; }
        public double Addition { get; set; }
        public double Deduction { get; set; }
        public double Contribution { get; set; }
        public double GrossSalary { get; set; }
        public double BasicSalary { get; set; }
        public double Addtional_Course { get; set; }
        public double Credit_Hours_Differences { get; set; }
        public double Education_Allowance_Kids { get; set; }
        public double Housing_Allowance { get; set; }
        public double Loan { get; set; }
        public double Loan_Settelment { get; set; }
        public double Monthly_Errors	 { get; set; }
        public double Old_Staff_Allowance { get; set; }
        public double Other_Allowance { get; set; }
        public double Career_Allowance { get; set; }
        public double Other_Income { get; set; }
        public double Overtime { get; set; }
        public double Personal_Loan { get; set; }
        public double Tax { get; set; }
        public double CompanySocialSecurity { get; set; }
        public double SocialSecurity { get; set; }
        public double Position_Allowance { get; set; }
        public double Salary_Advance { get; set; }
        public double Special_Allowance { get; set; }
        public double Tax_Errors { get; set; }
        public double Transportation_allowance { get; set; }
        public double University_Allowance { get; set; }
        public double Regular_Overtine { get; set; }
        public double Weekend_Overtine { get; set; }
        public double Holiday_Overtine { get; set; }


    }
}

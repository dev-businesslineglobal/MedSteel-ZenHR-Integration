using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{
    public class EmployeeSalaryInfo
    {
        public int EmployeeId { get; set; }
        public string EmployeeName { get; set; }
        public string Department { get; set; }
        public List<FinancialTypes> Incomes { get; set; } = new List<FinancialTypes>();
        public List<FinancialTypes> Deductions { get; set; } = new List<FinancialTypes>();
    }
}

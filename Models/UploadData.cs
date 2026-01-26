using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{
    public class uploadData
    {
        public string empCode { get; set; }
        public string empName { get; set; }
        public string elementCode { get; set; }
        public string elementName{ get; set; }
        public double amount { get; set; }
        public double basicSalary { get; set; }
        public double netSalary { get; set; }
        public double addition { get; set; }
        public double deduction { get; set; }
        public double contribution { get; set; }
        public double overtime { get; set; }
        public double tax { get; set; }
        public string transaction_type { get; set; }
        public string type { get; set; }




    }

    public class ProcessedData
    {
        public string empCode { get; set; }
        public string DocNum { get; set; }
    }
    public class PayrollGroup
    {
        public string empCode { get; set; }
        public string empName { get; set; }
        public double basicSalary { get; set; }
        public double netSalary { get; set; }
        public double addition { get; set; }
        public double deduction { get; set; }
        public double contribution { get; set; }
        public double overtime { get; set; }
        public double tax { get; set; }
        public List<uploadData> Details { get; set; }
    }

}

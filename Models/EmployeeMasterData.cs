using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{

    public class EmployeeMaster
    {
     
        public string LastName { get; set; }
        public string FirstName { get; set; }

        public string MobilePhone { get; set; }    
        public string eMail { get; set; }
        public DateTime? StartDate { get; set; }      
        public double Salary { get; set; }
     
        public string SalaryCurrency { get; set; }

        public object CostCenterCode { get; set; }
        public string Religion { get; set; }         
        public string PassportNumber { get; set; }         
        public string EmployeeCode { get; set; }
        public string U_JobTitle { get; set; }
        public string U_Department { get; set; }

    }

}

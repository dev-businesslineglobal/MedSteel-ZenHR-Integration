using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{

    public class ProfitCenters
    {
        public string CenterCode { get; set; }
        public string CenterName { get; set; }
        public DateTime? EffectiveFrom { get; set; }
        public string EffectiveTo { get; set; }
        public string InWhichDimension { get; set; }
        public string U_EmployeeID { get; set; }
    }

}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{
    public class FinancialTypes
    {
        public object[] allowed_actions { get; set; }
        public PaginationFT pagination { get; set; }
        public DatumFT[] data { get; set; }
    }

    public class PaginationFT
    {
        public int current_page { get; set; }
        public int per_page { get; set; }
        public int total_entries { get; set; }
        public int total_pages { get; set; }
    }

    public class DatumFT
    {
        public int id { get; set; }
        public NameFT name { get; set; }
        public float? amount { get; set; }
        public string payroll_status { get; set; }
        public bool is_fixed { get; set; }
        public bool one_time { get; set; }
        public string direction { get; set; }
        public object min { get; set; }
        public object max { get; set; }
        public bool ability_to_request { get; set; }
        public bool exempted { get; set; }
        public bool pro_rata { get; set; }
        public bool mandatory_notes { get; set; }
        public bool hiring_termination_pro_rata { get; set; }
        public bool include_in_fixed_income { get; set; }
        public bool included_in_ss { get; set; }
        public bool active { get; set; }
        public object gl_account_number { get; set; }
        public object clearance_account { get; set; }
        public object[] integration_maps { get; set; }
        public DateTime created_at { get; set; }
        public DateTime updated_at { get; set; }
    }

    public class NameFT
    {
        public string ar { get; set; }
        public string en { get; set; }
    }
}

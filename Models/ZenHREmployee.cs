using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{

    public class ZenHREmployee
    {
        public Datum[] data { get; set; }
    }


    public class Datum
    {
        public int id { get; set; }
        public int branch_id { get; set; }
        public string employment_number { get; set; }
        public string email { get; set; }
        public string username { get; set; }
        public User user { get; set; }
        public string birthdate { get; set; }
        public string hiring_date { get; set; }
        public string fixing_date { get; set; }
        public string termination_date { get; set; }
        public string gender { get; set; }
        public string marital_status { get; set; }
        public string mobile_number { get; set; }
        public string number { get; set; }
        public string ext_number { get; set; }
        public string personal_email { get; set; }
        public string religion { get; set; }
        public bool citizen { get; set; }
        public string labour_card { get; set; }
        public string end_of_contract { get; set; }
        public string mol_number { get; set; }
        public string resident_id { get; set; }
        public object labour_card_expiry { get; set; }
        public string passport_number { get; set; }
        public string passport_issue_date { get; set; }
        public string address { get; set; }
        public string contract_type { get; set; }
        public string contract_end_date { get; set; }
        public string[] nationalities { get; set; }
        public string national_id { get; set; }
        public bool active { get; set; }
        public string sponsor_id { get; set; }
        public string sponsor_name { get; set; }
        public DateTime created_at { get; set; }
        public DateTime updated_at { get; set; }
        public Professional_Datum professional_datum { get; set; }
        public Financial_Datum financial_datum { get; set; }
    }

  
  
 




 



  
}

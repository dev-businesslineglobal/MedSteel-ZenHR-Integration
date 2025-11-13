using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{


 

    public class VendorPayments
    {
        public int DocNum { get; set; }
        public string DocType { get; set; }
       
        public DateTime DocDate { get; set; }
      
        public string CashAccount { get; set; }

        public double CashSum { get; set; }

        public object CounterReference { get; set; }
 
        public object JournalRemarks { get; set; }

       

      
        public string DocObjectCode { get; set; }

          
        public Paymentaccount[] PaymentAccounts { get; set; }
      
    }


    public class Paymentaccount
    {
  
        public string AccountCode { get; set; }
        public double SumPaid { get; set; }
       
        public object ProfitCenter { get; set; }
      
    }


}

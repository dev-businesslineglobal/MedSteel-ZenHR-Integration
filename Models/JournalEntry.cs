using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{



    public class JournalEntry
    {

        public DateTime ReferenceDate { get; set; }
        public string Memo { get; set; }
        public string JdtNum { get; set; }
        public string Reference { get; set; }
        public string Reference2 { get; set; }
        public DateTime TaxDate { get; set; }
        public DateTime DueDate { get; set; }
        public DateTime VatDate { get; set; }
        public Journalentryline[] JournalEntryLines { get; set; }
    }






    public class Journalentryline
    {

        public string AccountCode { get; set; }
        public double Debit { get; set; }
        public double Credit { get; set; }
        public DateTime DueDate { get; set; }
        public DateTime TaxDate { get; set; }

        public string CostingCode { get; set; }
        public string CostingCode3 { get; set; }
        public string U_JobTitle { get; set; }
        public string U_EmpType { get; set; }
    }


    public class PostingError
    {
        public Error error { get; set; }
    }

    public class Error
    {
        public int code { get; set; }
        public Message message { get; set; }
    }

    public class Message
    {
        public string lang { get; set; }
        public string value { get; set; }
    }


    public class PayrollGLS
    {
        public string BasicSalaryDebit { get; set; }
        public string BasicSalaryCredit { get; set; }
        public string ElementName { get; set; }
        public string DebitGl { get; set; }
        public string CreditGL { get; set; }
        public string ElementType { get; set; }
    }

    public class JEError
    {
        public SapError error { get; set; }
    }

    public class SapError
    {
        public int code { get; set; }
        public SapMessage message { get; set; }
    }

    public class SapMessage
    {
        public string lang { get; set; }
        public string value { get; set; }
    }



}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Application_Layer.Transactions
{
    internal class SapLogin
    {

      
            public string CompanyDB { get; set; }
            public string Password { get; set; }
            public string UserName { get; set; }
        

    }
    public class B1Session
    {
        public string Version { get; set; }
        public int? SessionTimeout { get; set; }
        public string SessionId { get; set; }
    }
}

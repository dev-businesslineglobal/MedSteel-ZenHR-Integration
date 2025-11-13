using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{

    public class Ping
    {
        public Data data { get; set; }
    }

    public class Data
    {
        public string ping { get; set; }
    }

}

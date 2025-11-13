using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Models
{
    internal sealed class URLS
    {
        public static string branchUrl = "https://app.zenhr.com/api/v3/branches";
        public static string Login = @"https://192.168.40.180:50000/b1s/v1/Login";
        public static string incomeUrl = "https://192.168.40.180:50000/b1s/v1/OEMD";
        public const string recordCode = "ZH";
        public const string SAP_AUK_SERVICE_BASE_URL = "https://auk.vdc.services:50000/b1s/v1";
    }
}

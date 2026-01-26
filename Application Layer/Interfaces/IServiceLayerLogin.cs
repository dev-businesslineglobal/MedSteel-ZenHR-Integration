using B1SLayer;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Payroll.Application_Layer
{
    public interface IServiceLayerLogin
    {
        Task<bool> LoginAsync(string username, string password, string companyDB);
        Task LogoutAsync();
        SLConnection Connection { get; }             
    }
}

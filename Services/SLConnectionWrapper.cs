using B1SLayer;
using Payroll.Application_Layer;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Threading.Tasks;

namespace InterBranch.Services
{
    public class SLConnectionWrapper : IServiceLayerLogin, IDisposable
    {
        private SLConnection _sl;
        private readonly string _baseUrl;

        public SLConnectionWrapper(string baseUrl)
        {
            _baseUrl = baseUrl ?? throw new ArgumentNullException(nameof(baseUrl));
        }

        public SLConnection Connection => _sl;
        public string SessionId => _sl?.SessionCacheKey ?? string.Empty;

        public async Task<bool> LoginAsync(string username, string password, string companyDB)
        {
            // Must create brand new instance every time
            _sl = new SLConnection(
                serviceLayerRoot: _baseUrl,
                companyDB: companyDB,
                userName: username,
                password: password
            );

            try
            {
                await _sl.LoginAsync();
                return true;
            }
            catch
            {
                _sl = null;
                return false;
            }
        }

        public async Task LogoutAsync()
        {
            if (_sl == null) return;

            try
            {
                await _sl.LogoutAsync();
            }
            catch { /* ignore logout errors */ }
            finally
            {
                _sl = null;
            }
        }

        // ReLogin is no longer a separate method
        // B1SLayer now does it AUTOMATICALLY on any 401 error
        // So we just expose a manual trigger if you really want it:
        public async Task<bool> ForceReLoginAsync()
        {
            if (_sl == null) return false;

            await LogoutAsync();                    // Force logout
            return await LoginAsync(_sl.UserName, _sl.Password, _sl.CompanyDB);
        }

        public void Dispose()
        {
            LogoutAsync().Wait(); // Simple sync-over-async disposal
        }
    }
}
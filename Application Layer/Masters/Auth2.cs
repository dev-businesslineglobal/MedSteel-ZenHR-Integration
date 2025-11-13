using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using System.Threading.Tasks;
using System.Web.UI.WebControls;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Payroll.Models;
using RestSharp;

namespace Payroll.Application_Layer.Masters
{
    public class OAuthHelper
    {
        public static async Task<Auth2Response> GetOAuth2TokenAsync(string tokenUrl, string clientId, string clientSecret, string authorizationCode, string redirectUri)
        {
            using (var client = new HttpClient())
            {
                var postData = new[]
                {
                new KeyValuePair<string, string>("grant_type", "authorization_code"),
                new KeyValuePair<string, string>("code", authorizationCode),
                new KeyValuePair<string, string>("redirect_uri", redirectUri),
                new KeyValuePair<string, string>("client_id", clientId),
                new KeyValuePair<string, string>("client_secret", clientSecret)
            };

                var request = new HttpRequestMessage(HttpMethod.Post, tokenUrl)
                {
                    Content = new FormUrlEncodedContent(postData)
                };
                request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

                var response = await client.SendAsync(request).ConfigureAwait(false);
                var content = await response.Content.ReadAsStringAsync().ConfigureAwait(false);

                if (response.IsSuccessStatusCode)
                {
                    var authData = System.Text.Json.JsonSerializer.Deserialize<Auth2Response>(content, new JsonSerializerOptions
                    {
                        PropertyNameCaseInsensitive = true
                    });

                    if (authData != null)
                        return authData;
                    else
                        throw new Exception("Failed to deserialize token response.");
                }
                else
                {
                    throw new Exception($"Access token request failed: {response.StatusCode}\n{content}");
                }
            }
        }

        // This function exchanges the refresh token for a new access token
        public static async Task<Auth2Response> RefreshAccessTokenAsync(
       string tokenUrl,
       string clientId,
       string clientSecret,
       string refreshToken,
       string authorizationCode,
       string redirectUri)
        {
            using (var client = new HttpClient())
            {
                // Step 1: Try refresh token
                var postData = new[]
                {
            new KeyValuePair<string, string>("grant_type", "refresh_token"),
            new KeyValuePair<string, string>("refresh_token", refreshToken),
            new KeyValuePair<string, string>("client_id", clientId),
            new KeyValuePair<string, string>("client_secret", clientSecret)
        };

                var request = new HttpRequestMessage(HttpMethod.Post, tokenUrl)
                {
                    Content = new FormUrlEncodedContent(postData)
                };
                request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

                var response = await client.SendAsync(request);
                var content = await response.Content.ReadAsStringAsync();

                if (response.IsSuccessStatusCode)
                {
                    return JsonConvert.DeserializeObject<Auth2Response>(content);
                }
                else
                {
                    // Step 2: Handle expired or invalid refresh token
                    if (content.IndexOf("invalid_grant", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        content.IndexOf("expired_token", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        // Try getting new token via Authorization Code grant
                        var authCodeData = new[]
                        {
                    new KeyValuePair<string, string>("grant_type", "authorization_code"),
                    new KeyValuePair<string, string>("code", authorizationCode),
                    new KeyValuePair<string, string>("redirect_uri", redirectUri),
                    new KeyValuePair<string, string>("client_id", clientId),
                    new KeyValuePair<string, string>("client_secret", clientSecret)
                };

                        var authCodeRequest = new HttpRequestMessage(HttpMethod.Post, tokenUrl)
                        {
                            Content = new FormUrlEncodedContent(authCodeData)
                        };
                        authCodeRequest.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

                        var authCodeResponse = await client.SendAsync(authCodeRequest);
                        var authCodeContent = await authCodeResponse.Content.ReadAsStringAsync();

                        if (authCodeResponse.IsSuccessStatusCode)
                        {
                            return JsonConvert.DeserializeObject<Auth2Response>(authCodeContent);
                        }
                        else
                        {
                            throw new Exception($"Authorization code request failed: {authCodeResponse.StatusCode}\n{authCodeContent}");
                        }
                    }

                    // Step 3: Other errors
                    throw new Exception($"Refresh token request failed: {response.StatusCode}\n{content}");
                }
            }
        }




        public static T GetData<T>(string url, string bearerToken)
        {
            try
            {
                var client = new RestClient();
                var request = new RestRequest(url, Method.Get);
                request.AddHeader("Authorization", $"Bearer {bearerToken}");

                RestResponse response = client.Execute(request);

                if (!response.IsSuccessful)
                {
                    throw new HttpRequestException($"Request failed with status code {response.StatusCode}: {response.Content}");
                }

                var dataObject = JsonConvert.DeserializeObject<T>(response.Content);

                return dataObject;
            }
            catch (Exception ex)
            {
                throw new Exception($"Get Data request failed: {ex.Message}");
            }
        }




    }
}

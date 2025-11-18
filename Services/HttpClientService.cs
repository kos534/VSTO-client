using System;
using System.IO;
using System.Net;
using System.Text;
using System.Threading.Tasks;

namespace my_addin.Services
{
    public class HttpClientService : IHttpClientService
    {
        private readonly IErrorHandlerService _errorHandler;
        private string _baseUrl = "http://localhost";
        private string _authToken;

        public HttpClientService(IErrorHandlerService errorHandler)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
        }

        public void SetBaseUrl(string baseUrl)
        {
            _baseUrl = baseUrl?.TrimEnd('/') ?? "http://localhost";
        }

        public void SetAuthToken(string token)
        {
            _authToken = token;
        }

        public void ClearAuthToken()
        {
            _authToken = null;
        }

        public async Task<string> PostAsync(string url, string jsonData)
        {
            try
            {
                var fullUrl = url.StartsWith("http") ? url : $"{_baseUrl}/{url.TrimStart('/')}";
                
                _errorHandler.LogInfo($"POST request to: {fullUrl}");
                _errorHandler.LogInfo($"Request data: {jsonData}");

                using (var webClient = new WebClient())
                {
                    webClient.Headers.Add("Content-Type", "application/json");
                    webClient.Headers.Add("Accept", "application/json");
                    webClient.Headers.Add("User-Agent", "PowerPoint-AddIn/1.0");
                    
                    if (!string.IsNullOrEmpty(_authToken))
                    {
                        webClient.Headers.Add("Authorization", $"Bearer {_authToken}");
                    }

                    var responseBytes = await webClient.UploadDataTaskAsync(fullUrl, "POST", Encoding.UTF8.GetBytes(jsonData));
                    var responseContent = Encoding.UTF8.GetString(responseBytes);

                    _errorHandler.LogInfo($"Response content: {responseContent}");

                    return responseContent;
                }
            }
            catch (WebException ex)
            {
                var response = ex.Response as HttpWebResponse;
                var statusCode = response?.StatusCode ?? HttpStatusCode.InternalServerError;
                
                string errorContent = string.Empty;
                if (response != null)
                {
                    using (var reader = new StreamReader(response.GetResponseStream()))
                    {
                        errorContent = reader.ReadToEnd();
                    }
                }

                _errorHandler.LogError(ex, $"HTTP request failed with status {statusCode}: {errorContent}");
                throw new Exception($"HTTP request failed with status {statusCode}: {errorContent}", ex);
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, $"Error in POST request to {url}");
                throw;
            }
        }

        public async Task<string> GetAsync(string url)
        {
            try
            {
                var fullUrl = url.StartsWith("http") ? url : $"{_baseUrl}/{url.TrimStart('/')}";
                
                _errorHandler.LogInfo($"GET request to: {fullUrl}");

                using (var webClient = new WebClient())
                {
                    webClient.Headers.Add("Accept", "application/json");
                    webClient.Headers.Add("User-Agent", "PowerPoint-AddIn/1.0");

                    var responseContent = await webClient.DownloadStringTaskAsync(fullUrl);

                    _errorHandler.LogInfo($"Response content: {responseContent}");

                    return responseContent;
                }
            }
            catch (WebException ex)
            {
                var response = ex.Response as HttpWebResponse;
                var statusCode = response?.StatusCode ?? HttpStatusCode.InternalServerError;
                
                string errorContent = string.Empty;
                if (response != null)
                {
                    using (var reader = new StreamReader(response.GetResponseStream()))
                    {
                        errorContent = reader.ReadToEnd();
                    }
                }

                _errorHandler.LogError(ex, $"HTTP request failed with status {statusCode}: {errorContent}");
                throw new Exception($"HTTP request failed with status {statusCode}: {errorContent}", ex);
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, $"Error in GET request to {url}");
                throw;
            }
        }

    }
}

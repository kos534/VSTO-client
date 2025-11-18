using System;
using System.Threading.Tasks;

namespace my_addin.Services
{
    /// <summary>
    /// Interface for HTTP client service
    /// </summary>
    public interface IHttpClientService
    {
        /// <summary>
        /// Sends a POST request to the specified URL with JSON data
        /// </summary>
        /// <param name="url">The URL to send the request to</param>
        /// <param name="jsonData">JSON data to send</param>
        /// <returns>Response content as string</returns>
        Task<string> PostAsync(string url, string jsonData);

        /// <summary>
        /// Sends a GET request to the specified URL
        /// </summary>
        /// <param name="url">The URL to send the request to</param>
        /// <returns>Response content as string</returns>
        Task<string> GetAsync(string url);

        /// <summary>
        /// Sets the base URL for API requests
        /// </summary>
        /// <param name="baseUrl">Base URL (e.g., "http://localhost:8000")</param>
        void SetBaseUrl(string baseUrl);

        /// <summary>
        /// Sets the authentication token for API requests
        /// </summary>
        /// <param name="token">Authentication token</param>
        void SetAuthToken(string token);

        /// <summary>
        /// Clears the authentication token
        /// </summary>
        void ClearAuthToken();
    }
}

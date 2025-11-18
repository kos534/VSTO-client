using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Microsoft.Win32;
using my_addin.Core;
using my_addin.Models;

namespace my_addin.Services
{
    public class AuthenticationService : IAuthenticationService
    {
        private readonly IErrorHandlerService _errorHandler;
        private readonly IHttpClientService _httpClient;
        private bool _isAuthenticated;
        private string _currentUserEmail;
        private string _currentUserName;
        private string _currentToken;
        private readonly string _authDataPath;
        private const string API_BASE_URL = "http://localhost:8000";
        
        private const bool OFFLINE_MODE = true;

        public event EventHandler<bool> AuthenticationStateChanged;

        public bool IsAuthenticated => _isAuthenticated;
        public string CurrentUserEmail => _currentUserEmail;

        public AuthenticationService(IErrorHandlerService errorHandler)
        {
            _errorHandler = errorHandler ?? throw new ArgumentNullException(nameof(errorHandler));
            _httpClient = new HttpClientService(errorHandler);
            _httpClient.SetBaseUrl(API_BASE_URL);
            _authDataPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "my-addin", "auth.json");
            _isAuthenticated = false;
            _currentUserEmail = string.Empty;
            _currentUserName = string.Empty;
        }

        public void CheckAuthenticationOnStartup()
        {
            try
            {
                _errorHandler.LogInfo("Checking authentication state on startup...");
                
                if (File.Exists(_authDataPath))
                {
                    File.Delete(_authDataPath);
                    _errorHandler.LogInfo("Cleared existing authentication data");
                }
                
                _isAuthenticated = false;
                _currentUserEmail = string.Empty;
                _currentUserName = string.Empty;
                _currentToken = string.Empty;
                
                _errorHandler.LogInfo("Starting in unauthenticated state - authentication task pane should be visible");
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error checking authentication on startup");
                _isAuthenticated = false;
                _currentUserEmail = string.Empty;
            }
        }

        public void SetAuthenticationState(bool isAuthenticated, string email = "")
        {
            _isAuthenticated = isAuthenticated;
            _currentUserEmail = email;
            OnAuthenticationStateChanged(isAuthenticated);
        }

        public bool SignIn(string email, string password)
        {
            try
            {
                _errorHandler.LogInfo($"Attempting sign in for: {email}");
                
                if (string.IsNullOrEmpty(email) || string.IsNullOrEmpty(password))
                {
                    _errorHandler.LogWarning("Sign in failed: Empty email or password");
                    return false;
                }

                if (OFFLINE_MODE)
                {
                    // Offline mode - accept any email/password combination
                    _errorHandler.LogInfo("Running in offline mode - accepting any credentials");
                    
                    var macAddress = NetworkUtils.GetMacAddress();
                    var ipAddress = NetworkUtils.GetLocalIpAddress();

                    var authData = new AuthData
                    {
                        Email = email,
                        Name = email.Split('@')[0], // Use email prefix as name
                        MacAddress = macAddress,
                        Token = "offline-token-" + Guid.NewGuid().ToString("N").Substring(0, 8),
                        SignInTime = DateTime.UtcNow,
                        IsAuthenticated = true
                    };

                    SaveAuthData(authData);
                    
                    _isAuthenticated = true;
                    _currentUserEmail = email;
                    _currentUserName = authData.Name;
                    
                    _errorHandler.LogInfo($"Offline sign in successful for: {email}");
                    OnAuthenticationStateChanged(true);
                    
                    return true;
                }
                else
                {
                    // Online mode - use Laravel backend
                    var macAddress = NetworkUtils.GetMacAddress();
                    var ipAddress = NetworkUtils.GetLocalIpAddress();

                    var signInRequest = new SignInRequest
                    {
                        Email = email,
                        Password = password,
                        MacAddress = macAddress,
                        IpAddress = ipAddress
                    };

                    var jsonData = JsonConvert.SerializeObject(signInRequest);
                    var response = _httpClient.PostAsync("api/auth/login", jsonData).Result;

                    var authResponse = JsonConvert.DeserializeObject<AuthResponse>(response);
                    
                    if (authResponse.Success && authResponse.User != null)
                    {
                        var authData = new AuthData
                        {
                            Email = authResponse.User.Email,
                            Name = authResponse.User.Name,
                            MacAddress = authResponse.User.MacAddress,
                            Token = authResponse.Token,
                            SignInTime = DateTime.UtcNow,
                            IsAuthenticated = true
                        };

                        SaveAuthData(authData);
                        
                        _isAuthenticated = true;
                        _currentUserEmail = authResponse.User.Email;
                        _currentUserName = authResponse.User.Name;
                        _currentToken = authResponse.Token;
                        
                        _httpClient.SetAuthToken(_currentToken);
                        
                        _errorHandler.LogInfo($"Sign in successful for: {email}");
                        OnAuthenticationStateChanged(true);
                        
                        return true;
                    }
                    else
                    {
                        _errorHandler.LogWarning($"Sign in failed: {authResponse.Message}");
                        return false;
                    }
                }
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error during sign in");
                return false;
            }
        }

        public bool SignUp(string email, string password, string name)
        {
            try
            {
                _errorHandler.LogInfo($"Attempting sign up for: {email}");
                
                if (string.IsNullOrEmpty(email) || string.IsNullOrEmpty(password) || string.IsNullOrEmpty(name))
                {
                    _errorHandler.LogWarning("Sign up failed: Empty email, password, or name");
                    return false;
                }

                if (OFFLINE_MODE)
                {
                    // Offline mode - accept any sign up data
                    _errorHandler.LogInfo("Running in offline mode - accepting any sign up data");
                    
                    var macAddress = NetworkUtils.GetMacAddress();
                    var ipAddress = NetworkUtils.GetLocalIpAddress();

                    var authData = new AuthData
                    {
                        Email = email,
                        Name = name,
                        MacAddress = macAddress,
                        Token = "offline-token-" + Guid.NewGuid().ToString("N").Substring(0, 8),
                        SignInTime = DateTime.UtcNow,
                        IsAuthenticated = true
                    };

                    SaveAuthData(authData);
                    
                    _isAuthenticated = true;
                    _currentUserEmail = email;
                    _currentUserName = name;
                    
                    _errorHandler.LogInfo($"Offline sign up successful for: {email}");
                    OnAuthenticationStateChanged(true);
                    
                    return true;
                }
                else
                {
                    // Online mode - use Laravel backend
                    var macAddress = NetworkUtils.GetMacAddress();
                    var ipAddress = NetworkUtils.GetLocalIpAddress();

                    // Create sign up request
                    var signUpRequest = new SignUpRequest
                    {
                        Name = name,
                        Email = email,
                        Password = password,
                        PasswordConfirmation = password,
                        MacAddress = macAddress,
                        IpAddress = ipAddress
                    };

                    var jsonData = JsonConvert.SerializeObject(signUpRequest);
                    var response = _httpClient.PostAsync("api/auth/register", jsonData).Result;

                    var authResponse = JsonConvert.DeserializeObject<AuthResponse>(response);
                    
                    if (authResponse.Success && authResponse.User != null)
                    {
                        var authData = new AuthData
                        {
                            Email = authResponse.User.Email,
                            Name = authResponse.User.Name,
                            MacAddress = authResponse.User.MacAddress,
                            Token = authResponse.Token,
                            SignInTime = DateTime.UtcNow,
                            IsAuthenticated = true
                        };

                        SaveAuthData(authData);
                        
                        _isAuthenticated = true;
                        _currentUserEmail = authResponse.User.Email;
                        _currentUserName = authResponse.User.Name;
                        _currentToken = authResponse.Token;
                        
                        _httpClient.SetAuthToken(_currentToken);
                        
                        _errorHandler.LogInfo($"Sign up successful for: {email}");
                        OnAuthenticationStateChanged(true);
                        
                        return true;
                    }
                    else
                    {
                        _errorHandler.LogWarning($"Sign up failed: {authResponse.Message}");
                        return false;
                    }
                }
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error during sign up");
                return false;
            }
        }

        public void SignOut()
        {
            try
            {
                _errorHandler.LogInfo($"Signing out user: {_currentUserEmail}");
                
                if (!OFFLINE_MODE && !string.IsNullOrEmpty(_currentToken))
                {
                    try
                    {
                        var response = _httpClient.PostAsync("api/auth/logout", "{}").Result;
                        _errorHandler.LogInfo($"Logout API response: {response}");
                    }
                    catch (Exception ex)
                    {
                        _errorHandler.LogWarning($"Failed to call logout API, continuing with local logout: {ex.Message}");
                    }
                }
                
                _isAuthenticated = false;
                _currentUserEmail = string.Empty;
                _currentUserName = string.Empty;
                _currentToken = string.Empty;
                
                _httpClient.ClearAuthToken();
                
                if (File.Exists(_authDataPath))
                {
                    File.Delete(_authDataPath);
                }
                
                _errorHandler.LogInfo("Sign out successful");
                OnAuthenticationStateChanged(false);
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error during sign out");
            }
        }

        private void SaveAuthData(AuthData authData)
        {
            try
            {
                var directory = Path.GetDirectoryName(_authDataPath);
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                var json = JsonConvert.SerializeObject(authData, Formatting.Indented);
                File.WriteAllText(_authDataPath, json);
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error saving authentication data");
                throw;
            }
        }

        private AuthData LoadAuthData()
        {
            try
            {
                if (!File.Exists(_authDataPath))
                    return null;

                var json = File.ReadAllText(_authDataPath);
                return JsonConvert.DeserializeObject<AuthData>(json);
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error loading authentication data");
                return null;
            }
        }

        private void OnAuthenticationStateChanged(bool isAuthenticated)
        {
            try
            {
                AuthenticationStateChanged?.Invoke(this, isAuthenticated);
            }
            catch (Exception ex)
            {
                _errorHandler.LogError(ex, "Error firing authentication state changed event");
            }
        }

        private class AuthData
        {
            public string Email { get; set; }
            public string Name { get; set; }
            public string MacAddress { get; set; }
            public string Token { get; set; }
            public DateTime SignInTime { get; set; }
            public bool IsAuthenticated { get; set; }
        }
    }
}

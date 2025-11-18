using System;

namespace my_addin.Models
{
    /// <summary>
    /// Sign up request model
    /// </summary>
    public class SignUpRequest
    {
        public string Name { get; set; }
        public string Email { get; set; }
        public string Password { get; set; }
        public string PasswordConfirmation { get; set; }
        public string MacAddress { get; set; }
        public string IpAddress { get; set; }
    }

    /// <summary>
    /// Sign in request model
    /// </summary>
    public class SignInRequest
    {
        public string Email { get; set; }
        public string Password { get; set; }
        public string MacAddress { get; set; }
        public string IpAddress { get; set; }
    }

    /// <summary>
    /// Authentication response model
    /// </summary>
    public class AuthResponse
    {
        public bool Success { get; set; }
        public string Message { get; set; }
        public UserData User { get; set; }
        public string Token { get; set; }
    }

    /// <summary>
    /// User data model
    /// </summary>
    public class UserData
    {
        public int Id { get; set; }
        public string Name { get; set; }
        public string Email { get; set; }
        public string MacAddress { get; set; }
        public DateTime CreatedAt { get; set; }
        public DateTime UpdatedAt { get; set; }
    }

    /// <summary>
    /// Error response model
    /// </summary>
    public class ErrorResponse
    {
        public string Message { get; set; }
        public string[] Errors { get; set; }
    }
}

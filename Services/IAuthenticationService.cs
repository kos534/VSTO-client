using System;

namespace my_addin.Services
{
    /// <summary>
    /// Interface for authentication service
    /// </summary>
    public interface IAuthenticationService
    {
        /// <summary>
        /// Gets whether the user is currently authenticated
        /// </summary>
        bool IsAuthenticated { get; }

        /// <summary>
        /// Gets the current user's email if authenticated
        /// </summary>
        string CurrentUserEmail { get; }

        /// <summary>
        /// Event fired when authentication state changes
        /// </summary>
        event EventHandler<bool> AuthenticationStateChanged;

        /// <summary>
        /// Attempts to sign in with email and password
        /// </summary>
        /// <param name="email">User email</param>
        /// <param name="password">User password</param>
        /// <returns>True if sign in successful</returns>
        bool SignIn(string email, string password);

        /// <summary>
        /// Attempts to sign up with email and password
        /// </summary>
        /// <param name="email">User email</param>
        /// <param name="password">User password</param>
        /// <param name="name">User name</param>
        /// <returns>True if sign up successful</returns>
        bool SignUp(string email, string password, string name);

        /// <summary>
        /// Signs out the current user
        /// </summary>
        void SignOut();

        /// <summary>
        /// Checks if user is authenticated on startup
        /// </summary>
        void CheckAuthenticationOnStartup();
    }
}

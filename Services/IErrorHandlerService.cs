using System;

namespace my_addin.Services
{
    public interface IErrorHandlerService
    {
        void HandleError(Exception exception, string userMessage, string title = "エラー");
        void LogError(Exception exception, string context);
        void LogInfo(string message);
        void LogWarning(string message);
        void ShowWarning(string message, string title = "警告");
        void ShowInfo(string message, string title = "情報");
        bool ExecuteWithErrorHandling(Action action, string operationName, string userMessage = null);
        T ExecuteWithErrorHandling<T>(Func<T> function, string operationName, string userMessage = null, T defaultValue = default(T));
        string GetLogFilePath();
        void CleanupOldLogs();
    }

    public class NullErrorHandler : IErrorHandlerService
    {
        public void HandleError(Exception exception, string userMessage, string title = "エラー") { }
        public void LogError(Exception exception, string context) { }
        public void LogInfo(string message) { }
        public void LogWarning(string message) { }
        public void ShowWarning(string message, string title = "警告") { }
        public void ShowInfo(string message, string title = "情報") { }
        public bool ExecuteWithErrorHandling(Action action, string operationName, string userMessage = null) { return true; }
        public T ExecuteWithErrorHandling<T>(Func<T> function, string operationName, string userMessage = null, T defaultValue = default(T)) { return defaultValue; }
        public string GetLogFilePath() { return string.Empty; }
        public void CleanupOldLogs() { }
    }
}

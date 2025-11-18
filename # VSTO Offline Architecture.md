# VSTO Offline Architecture

How to build your VSTO application to work offline with cached license validation.

## 🎯 Key Design Principles

1. **Cache-First Strategy**: Always check local cache before network
2. **Grace Period**: Allow extended offline use with periodic online sync
3. **Secure Storage**: Encrypt sensitive license data on client
4. **Periodic Validation**: Background sync when online
5. **Graceful Degradation**: Clear messaging when offline

---

## 📦 Architecture Overview

```
┌─────────────────────────────────────────────────────────────┐
│                      VSTO Application                        │
├─────────────────────────────────────────────────────────────┤
│                                                              │
│  ┌─────────────────┐         ┌──────────────────┐          │
│  │  UI Layer       │         │  Cache Manager   │          │
│  │  (Ribbon/UI)    │◄────────┤  (Local Storage) │          │
│  └────────┬────────┘         └──────────────────┘          │
│           │                                                  │
│           ▼                                                  │
│  ┌─────────────────┐         ┌──────────────────┐          │
│  │ License Manager │         │  Network Service │          │
│  │                 │◄────────┤  (API Calls)     │          │
│  └─────────────────┘         └──────────────────┘          │
│                                                              │
└─────────────────────────────────────────────────────────────┘
           │                          │
           │                          ▼
           │                  ┌──────────────────┐
           └─────────────────►│  Laravel Backend │
                              └──────────────────┘
```

---

## 💾 Local Data Storage Structure

### Cached License Data (JSON)

**Location:** User AppData or Registry

```json
{
  "license": {
    "license_key": "PPT-ABC123XYZ456",
    "product_type": "pro",
    "status": "active",
    "features": ["feature1", "feature2", "feature3"],
    "max_devices": 5,
    "expires_at": "2025-12-31T23:59:59Z"
  },
  "validation": {
    "last_validated_at": "2025-11-03T10:30:00Z",
    "next_validation_due": "2025-11-10T10:30:00Z",
    "validation_interval_days": 7,
    "grace_period_days": 30,
    "is_offline_valid": true
  },
  "machine": {
    "mac_address": "AA:BB:CC:DD:EE:FF",
    "device_name": "My Computer",
    "activated_at": "2025-11-01T08:00:00Z"
  },
  "sync": {
    "last_sync_at": "2025-11-03T10:30:00Z",
    "sync_failed_count": 0,
    "pending_activities": []
  }
}
```

---

## 🔄 Offline Validation Flow

### Validation Decision Tree

```
App Starts / Feature Access
    │
    ▼
Is cache available?
    │ NO ──────────────► Show: "Please activate license online"
    │ YES
    ▼
Extract cached license
    │
    ▼
Check if still within grace period?
    │ NO ──────────────► Mark as expired, disable features
    │ YES
    ▼
Is online?
    │ YES ──────► Validate with backend (Update cache if valid)
    │ NO
    ▼
Use cached validation
    │
    ▼
Enable features based on cached features
```

---

## 🛡️ Security Considerations

### 1. Local Storage Encryption

Always encrypt sensitive license data stored locally.

```csharp
public class SecureStorage
{
    private static string GetStoragePath()
    {
        return Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "YourCompany",
            "YourApp",
            "license.dat"
        );
    }

    public static void SaveLicenseData(LicenseData data)
    {
        string json = JsonConvert.SerializeObject(data);
        byte[] encrypted = Encrypt(json);
        File.WriteAllBytes(GetStoragePath(), encrypted);
    }

    public static LicenseData LoadLicenseData()
    {
        if (!File.Exists(GetStoragePath()))
            return null;

        byte[] encrypted = File.ReadAllBytes(GetStoragePath());
        string json = Decrypt(encrypted);
        return JsonConvert.DeserializeObject<LicenseData>(json);
    }

    // Use DPAPI or custom encryption
    private static byte[] Encrypt(string data)
    {
        // Use Windows DPAPI or custom encryption
        byte[] plainBytes = Encoding.UTF8.GetBytes(data);
        return ProtectedData.Protect(plainBytes, null, DataProtectionScope.CurrentUser);
    }

    private static string Decrypt(byte[] encrypted)
    {
        byte[] plainBytes = ProtectedData.Unprotect(encrypted, null, DataProtectionScope.CurrentUser);
        return Encoding.UTF8.GetString(plainBytes);
    }
}
```

### 2. Cache Integrity

Validate cached data hasn't been tampered with.

```csharp
public class CacheIntegrity
{
    public static string GenerateChecksum(LicenseData data)
    {
        string serialized = JsonConvert.SerializeObject(data);
        using (var sha256 = SHA256.Create())
        {
            byte[] hash = sha256.ComputeHash(Encoding.UTF8.GetBytes(serialized));
            return Convert.ToBase64String(hash);
        }
    }

    public static bool ValidateChecksum(LicenseData data, string storedChecksum)
    {
        string calculatedChecksum = GenerateChecksum(data);
        return calculatedChecksum == storedChecksum;
    }
}
```

---

## 🔧 Implementation Guide

### Step 1: Define Data Models

```csharp
public class CachedLicenseData
{
    public LicenseInfo License { get; set; }
    public ValidationInfo Validation { get; set; }
    public MachineInfo Machine { get; set; }
    public SyncInfo Sync { get; set; }
    public string Checksum { get; set; }
}

public class LicenseInfo
{
    public string LicenseKey { get; set; }
    public string ProductType { get; set; }
    public string Status { get; set; }
    public List<string> Features { get; set; }
    public int MaxDevices { get; set; }
    public DateTime ExpiresAt { get; set; }
}

public class ValidationInfo
{
    public DateTime LastValidatedAt { get; set; }
    public DateTime NextValidationDue { get; set; }
    public int ValidationIntervalDays { get; set; }
    public int GracePeriodDays { get; set; }
    public bool IsOfflineValid { get; set; }
}

public class MachineInfo
{
    public string MacAddress { get; set; }
    public string DeviceName { get; set; }
    public DateTime ActivatedAt { get; set; }
}

public class SyncInfo
{
    public DateTime LastSyncAt { get; set; }
    public int SyncFailedCount { get; set; }
    public List<PendingActivity> PendingActivities { get; set; }
}
```

### Step 2: License Manager Implementation

```csharp
public class OfflineLicenseManager
{
    private const int DefaultValidationIntervalDays = 7;
    private const int DefaultGracePeriodDays = 30;
    
    public async Task<LicenseValidationResult> ValidateLicenseAsync()
    {
        // 1. Try to load from cache
        var cached = SecureStorage.LoadLicenseData();
        
        if (cached == null)
        {
            return new LicenseValidationResult
            {
                IsValid = false,
                Reason = "No cached license found",
                RequiresOnline = true
            };
        }

        // 2. Validate cache integrity
        if (!CacheIntegrity.ValidateChecksum(cached, cached.Checksum))
        {
            return new LicenseValidationResult
            {
                IsValid = false,
                Reason = "Cache integrity check failed",
                RequiresOnline = true
            };
        }

        // 3. Check expiration
        if (DateTime.Now > cached.License.ExpiresAt)
        {
            return new LicenseValidationResult
            {
                IsValid = false,
                Reason = "License expired",
                RequiresOnline = true
            };
        }

        // 4. Check if online validation is needed
        bool needsOnlineValidation = DateTime.Now > cached.Validation.NextValidationDue;
        bool isOnline = CheckInternetConnection();

        if (needsOnlineValidation && isOnline)
        {
            // Perform online validation
            var onlineResult = await ValidateWithBackendAsync(cached.License.LicenseKey);
            
            if (onlineResult.IsValid)
            {
                // Update cache
                UpdateCacheWithValidation(cached, onlineResult);
                SecureStorage.SaveLicenseData(cached);
                return onlineResult;
            }
            else
            {
                // Check if still in grace period
                if (IsWithinGracePeriod(cached))
                {
                    return new LicenseValidationResult
                    {
                        IsValid = true,
                        IsFromCache = true,
                        IsInGracePeriod = true,
                        License = cached.License
                    };
                }
                else
                {
                    return onlineResult;
                }
            }
        }

        // 5. Use cache validation
        if (DateTime.Now <= cached.Validation.NextValidationDue || IsWithinGracePeriod(cached))
        {
            return new LicenseValidationResult
            {
                IsValid = true,
                IsFromCache = true,
                License = cached.License
            };
        }

        return new LicenseValidationResult
        {
            IsValid = false,
            Reason = "Grace period expired. Please connect to internet.",
            RequiresOnline = true
        };
    }

    private bool IsWithinGracePeriod(CachedLicenseData cached)
    {
        if (!cached.Validation.IsOfflineValid)
            return false;

        var gracePeriodEnd = cached.Validation.LastValidatedAt
            .AddDays(cached.Validation.GracePeriodDays);
        
        return DateTime.Now <= gracePeriodEnd;
    }

    private async Task<LicenseValidationResult> ValidateWithBackendAsync(string licenseKey)
    {
        try
        {
            // Call your backend API
            var response = await _httpClient.PostAsync(
                $"{ApiBaseUrl}/api/license/validate",
                new StringContent(JsonConvert.SerializeObject(new
                {
                    license_key = licenseKey,
                    mac_address = GetMacAddress()
                }))
            );

            if (response.IsSuccessStatusCode)
            {
                var result = await response.Content.ReadAsStringAsync();
                var validation = JsonConvert.DeserializeObject<ApiValidationResponse>(result);
                
                return new LicenseValidationResult
                {
                    IsValid = validation.Success,
                    License = MapLicense(validation.License),
                    IsFromCache = false
                };
            }

            return new LicenseValidationResult
            {
                IsValid = false,
                Reason = "Backend validation failed",
                RequiresOnline = true
            };
        }
        catch (Exception ex)
        {
            // Network error - return grace period result
            return new LicenseValidationResult
            {
                IsValid = false,
                Reason = "Network error: " + ex.Message,
                RequiresOnline = true
            };
        }
    }

    private void UpdateCacheWithValidation(CachedLicenseData cached, LicenseValidationResult result)
    {
        cached.License.Status = result.License.Status;
        cached.License.Features = result.License.Features;
        cached.License.ExpiresAt = result.License.ExpiresAt;
        cached.Validation.LastValidatedAt = DateTime.UtcNow;
        cached.Validation.NextValidationDue = DateTime.UtcNow.AddDays(DefaultValidationIntervalDays);
        cached.Sync.LastSyncAt = DateTime.UtcNow;
        cached.Sync.SyncFailedCount = 0;
        
        // Recalculate checksum
        cached.Checksum = CacheIntegrity.GenerateChecksum(cached);
    }

    private bool CheckInternetConnection()
    {
        try
        {
            using (var client = new HttpClient())
            {
                client.Timeout = TimeSpan.FromSeconds(3);
                var response = client.GetAsync(ApiBaseUrl + "/api/ping").Result;
                return response.IsSuccessStatusCode;
            }
        }
        catch
        {
            return false;
        }
    }
}
```

### Step 3: Backend Sync on Activation

```csharp
public async Task<ActivationResult> ActivateLicenseAsync(string licenseKey)
{
    // 1. Try online activation first
    if (CheckInternetConnection())
    {
        try
        {
            var result = await ActivateWithBackendAsync(licenseKey);
            
            if (result.Success)
            {
                // Cache the activation
                var cachedData = new CachedLicenseData
                {
                    License = result.License,
                    Validation = new ValidationInfo
                    {
                        LastValidatedAt = DateTime.UtcNow,
                        NextValidationDue = DateTime.UtcNow.AddDays(DefaultValidationIntervalDays),
                        ValidationIntervalDays = DefaultValidationIntervalDays,
                        GracePeriodDays = DefaultGracePeriodDays,
                        IsOfflineValid = true
                    },
                    Machine = new MachineInfo
                    {
                        MacAddress = GetMacAddress(),
                        DeviceName = Environment.MachineName,
                        ActivatedAt = DateTime.UtcNow
                    },
                    Sync = new SyncInfo
                    {
                        LastSyncAt = DateTime.UtcNow,
                        SyncFailedCount = 0,
                        PendingActivities = new List<PendingActivity>()
                    }
                };
                
                cachedData.Checksum = CacheIntegrity.GenerateChecksum(cachedData);
                SecureStorage.SaveLicenseData(cachedData);
                
                return result;
            }
        }
        catch (Exception ex)
        {
            // Network error - could queue for later
            LogError("Activation failed: " + ex.Message);
        }
    }

    // 2. Cannot activate offline
    return new ActivationResult
    {
        Success = false,
        Message = "Internet connection required for activation"
    };
}
```

### Step 4: Background Periodic Sync

```csharp
public class BackgroundSyncService
{
    private Timer _syncTimer;
    
    public void StartPeriodicSync()
    {
        // Check every 6 hours
        _syncTimer = new Timer(
            async (state) => await PerformSyncAsync(),
            null,
            TimeSpan.Zero,
            TimeSpan.FromHours(6)
        );
    }

    private async Task PerformSyncAsync()
    {
        var cached = SecureStorage.LoadLicenseData();
        if (cached == null || !CheckInternetConnection())
            return;

        try
        {
            var result = await ValidateWithBackendAsync(cached.License.LicenseKey);
            
            if (result.IsValid)
            {
                UpdateCacheWithValidation(cached, result);
                SecureStorage.SaveLicenseData(cached);
                LogInfo("Background sync successful");
            }
        }
        catch (Exception ex)
        {
            LogError("Background sync failed: " + ex.Message);
            cached.Sync.SyncFailedCount++;
            SecureStorage.SaveLicenseData(cached);
        }
    }
}
```

---

## ⚙️ Configuration Options

### Recommended Settings

```csharp
public class LicenseConfig
{
    // Validation interval
    public int ValidationIntervalDays { get; set; } = 7;
    
    // Grace period
    public int GracePeriodDays { get; set; } = 30;
    
    // Background sync
    public bool EnableBackgroundSync { get; set; } = true;
    public int BackgroundSyncIntervalHours { get; set; } = 6;
    
    // Network timeout
    public int NetworkTimeoutSeconds { get; set; } = 10;
    
    // Retry settings
    public int MaxRetryAttempts { get; set; } = 3;
    public int RetryDelaySeconds { get; set; } = 5;
}
```

---

## 🚨 Offline Scenarios & Handling

### Scenario 1: First Activation (Offline)
- **User Action:** Enters license key offline
- **Behavior:** Show error "Internet connection required for initial activation"
- **UI:** Gray out "Activate" button, show warning icon

### Scenario 2: Normal Operation (Offline within grace)
- **User Action:** Opens app after 3 days offline
- **Behavior:** Use cached license, enable features
- **UI:** Show subtle "offline mode" indicator (optional)

### Scenario 3: Grace Period Expiring Soon
- **User Action:** Opens app after 25 days offline
- **Behavior:** Show warning, allow use for 5 more days
- **UI:** Yellow banner: "Please connect to internet within 5 days"

### Scenario 4: Grace Period Expired
- **User Action:** Opens app after 35 days offline
- **Behavior:** Disable features, force online validation
- **UI:** Red banner: "License validation expired. Internet connection required."

### Scenario 5: Corrupted Cache
- **User Action:** Opens app with tampered cache
- **Behavior:** Clear cache, require re-activation
- **UI:** Error message: "License data corrupted. Please activate again."

---

## 📊 User Experience Flow

### App Startup Flow

```
Startup
  ├─► Load cached license
  │
  ├─► Cache exists?
  │   ├─ NO  → Show activation dialog
  │   │          ├─ Have license key?
  │   │          │   ├─ YES → Try activate
  │   │          │   └─ NO  → Show purchase/enter key options
  │   │          └─ Offline? → Show "Requires internet for activation"
  │   │
  │   └─ YES → Validate cache
  │          ├─ Valid and within grace?
  │          │   └─ YES → Start app, check online in background
  │          │
  │          └─ Invalid or grace expired?
  │              ├─ Online? → Re-validate with backend
  │              └─ Offline? → Show "Please connect to internet"
  │
  └─► Start background sync service (if enabled)
```

### Feature Access Flow

```
User clicks feature
  ├─► Check if feature enabled in cached license
  │   ├─ YES → Allow access
  │   │         (Log usage for analytics)
  │   │
  │   └─ NO  → Show upgrade/purchase dialog
  │
  ├─► If offline > 7 days, show gentle reminder
  │   "Working offline. Sync recommended."
  │
  └─► If offline > 25 days, show warning
      "Please connect to internet soon."
```

---

## 🔐 Additional Security Measures

### 1. Device Binding in Cache

Include device-specific data in cache to prevent copying.

```csharp
var deviceFingerprint = GenerateDeviceFingerprint();
// Include in checksum calculation to prevent cache copying
```

### 2. Time-Based Validation

Check system time hasn't been tampered with.

```csharp
public bool IsSystemTimeValid(CachedLicenseData cached)
{
    // Check last sync time vs local time changes
    if (cached.Sync.LastSyncAt > DateTime.UtcNow.AddHours(2))
    {
        return false; // System time might have been manipulated
    }
    return true;
}
```

### 3. Cache Expiration Strategy

```csharp
// Never allow offline use beyond X days
private const int MaxOfflineDays = 30;

public bool IsOfflineAccessAllowed(CachedLicenseData cached)
{
    var daysOffline = (DateTime.UtcNow - cached.Validation.LastValidatedAt).TotalDays;
    return daysOffline <= MaxOfflineDays;
}
```

---

## ✅ Testing Checklist

### Offline Scenarios to Test

- [ ] First activation offline → Should fail gracefully
- [ ] App usage 1 day offline → Should work normally
- [ ] App usage 7 days offline → Should work (grace period)
- [ ] App usage 25 days offline → Should show warning but work
- [ ] App usage 35 days offline → Should require online validation
- [ ] Corrupted cache → Should clear and re-require activation
- [ ] System time tampered → Should detect and require validation
- [ ] Network intermittent → Should use cache fallback
- [ ] Background sync success → Should update cache silently
- [ ] Background sync failure → Should not affect current session

---

## 📝 Summary

### Key Takeaways

1. **Cache Strategy**: Store validated license data encrypted locally
2. **Grace Period**: Allow 30 days offline use after last validation
3. **Periodic Sync**: Background validation every 6 hours when online
4. **Security**: Encrypt cache, validate integrity, prevent tampering
5. **UX**: Clear messaging about offline status and validation needs

### Recommended Flow

```
Online → Validate with backend → Cache result
  ↓
Offline → Use cache within grace period
  ↓
Back online → Background sync → Update cache
  ↓
Grace period expiring → Warn user to sync
```

This architecture provides a robust offline experience while maintaining license security.


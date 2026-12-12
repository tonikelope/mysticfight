/**
 * ============================================================================
 * MysticFight - RGB Control & Hardware Monitor Integration
 * Author: Gemini (& tonikelope, at least i want to believe it).
 *
 * Description:
 * This application synchronizes independent MSI and supported Razer HID RGB
 * controllers with temperatures retrieved via LibreHardwareMonitor (LHM).
 * ============================================================================
 */

#include "resource.h" // Ensure this exists in your project
#include "RazerOrnataController.h"
#include "AppUpdater.h"

 // -----------------------------------------------------------------------------
 // STANDARD LIBRARY INCLUDES
 // -----------------------------------------------------------------------------
#include <algorithm>
#include <atomic>
#include <cstddef>
#include <cstdint>
#include <cwctype>
#include <ctime>
#include <fstream>
#include <math.h>
#include <memory>
#include <mutex>
#include <set>
#include <string>
#include <thread>
#include <vector>
#include <map>

// -----------------------------------------------------------------------------
// JSON LIBRARY (MODERN PARSING)
// -----------------------------------------------------------------------------
#include <nlohmann/json.hpp>
using json = nlohmann::json;

// -----------------------------------------------------------------------------
// WINDOWS & COM INCLUDES
// -----------------------------------------------------------------------------
#include <windows.h>
#include <comdef.h>
#include <comip.h>
#include <commdlg.h>
#include <commctrl.h>
#include <shellapi.h>
#include <shlobj.h>
#include <taskschd.h>
#include <tlhelp32.h>
#include <winhttp.h>

// Linker instructions for Modern UI Visual Styles
#pragma comment(linker,"\"/manifestdependency:type='win32' \
name='Microsoft.Windows.Common-Controls' version='6.0.0.0' \
processorArchitecture='*' publicKeyToken='6595b64144ccf1df' language='*'\"")

// -----------------------------------------------------------------------------
// LIBRARY LINKING
// -----------------------------------------------------------------------------
#pragma comment(lib, "comdlg32.lib")
#pragma comment(lib, "OleAut32.lib")
#pragma comment(lib, "Shell32.lib")
#pragma comment(lib, "winhttp.lib")
#pragma comment(lib, "winmm.lib")
#pragma comment(lib, "comctl32.lib")


// ============================================================================
// CONSTANTS & DEFINITIONS
// ============================================================================

// MSI SDK Error Constants
#define MLAPI_OK                 0
#define MLAPI_ERROR             -1
#define MLAPI_TIMEOUT           -2
#define MLAPI_NO_IMPLEMENTED    -3
#define MLAPI_NOT_INITIALIZED   -4
#define MLAPI_INVALID_ARGUMENT  -101
#define MLAPI_DEVICE_NOT_FOUND  -102
#define MLAPI_NOT_SUPPORTED     -103

// UI & Tray Identifiers
#define WM_TRAYICON             (WM_USER + 1)

// Engine -> UI thread messages (posted by the LED engine thread, handled by WndProc)
#define WM_APP_STATUS           (WM_APP + 1)   // wParam: 0=normal, 1=restarting, 2=connecting, 3=retrying
#define WM_APP_LETSDANCE        (WM_APP + 2)   // show the startup notification
#define WM_APP_HWREADY          (WM_APP + 4)   // hardware snapshot (re)built; refresh an open dialog
#define WM_APP_RAZERREADY       (WM_APP + 5)   // read-only Razer HID detection changed
#define WM_APP_UPDATE_RESULT    (WM_APP + 6)
#define WM_APP_SHOW_UPDATES     (WM_APP + 7)
#define WM_APP_INSTALL_UPDATE   (WM_APP + 8)
#define ID_TRAY_EXIT            1001
#define ID_TRAY_CONFIG          2001
#define ID_TRAY_LOG             3001
#define ID_TRAY_ABOUT           4001
#define ID_TRAY_PROFILE_BASE    5000

// Dynamic profile switching menu IDs begin here (bounded by MAX_PROFILE_COUNT).
#define ID_TRAY_PROFILE_START   5000 

// Application Metadata
const wchar_t* APP_VERSION = L"v3.32";
const wchar_t* LOG_FILENAME = L"debug.log";
const wchar_t* INI_FILE = L".\\config.ini";
const wchar_t* TASK_NAME = L"MysticFight";

// Sentinel Values for LED State
const DWORD RGB_LED_REFRESH = 999;  // Force hardware update
const DWORD RGB_LEDS_OFF = 1000;    // Hardware status is OFF

// Timing & Limits
const ULONGLONG MAIN_LOOP_OFF_DELAY_MS = 1000;      // Polling rate when LEDs are OFF
const ULONGLONG SENSOR_LOOP_OFF_DELAY_MS = 5000;    // Background polling rate
const ULONGLONG LHM_BOOT_TIMEOUT = 5000;            // SDK*LHM INIT TIMEOUT
const DWORD     MAX_HTTP_RESPONSE_SIZE = 4194304;   // 4MB Safety Limit
const ULONGLONG LHM_RETRY_DELAY_MS = 5000;          // Cooldown for searching LHM
const ULONGLONG KILL_LEDKEEPER_TASK_WAIT_MS = 2000; // Watchdog termination wait
const ULONGLONG RESET_LEDKEEPER_TASK_DELAY_MS = 5000; // Cooldown for task restart
const ULONGLONG MSI_SERVICE_RESTART_COOLDOWN_MS = 120000;
const DWORD     SDK_RENDER_TIMEOUT_MS = 20000;
const DWORD     SDK_HEARTBEAT_TIMEOUT_MS = 20000;
const DWORD     SDK_INIT_TIMEOUT_MS = 60000;         // Initialize + enumerate timeout
const DWORD     SDK_EXIT_IN_FLIGHT_GRACE_MS = 500;
const DWORD     SDK_SHUTDOWN_TIMEOUT_MS = 750;
const DWORD     WINDOWS_SHUTDOWN_RELEASE_WAIT_MS = 4000;
const ULONGLONG SDK_HEARTBEAT_ACTIVE_INTERVAL_MS = 60000;
const ULONGLONG SDK_HEARTBEAT_OFF_INTERVAL_MS = 300000;
const ULONGLONG SDK_HEARTBEAT_LOG_INTERVAL_MS = 600000;
const ULONGLONG HTTP_FAST_TIMEOUT = 1000;           // UI-blocking timeout
const ULONGLONG HTTP_NORMAL_TIMEOUT = 60000;        // Background network timeout
const int       HEX_COLOR_LEN = 7;                  // Format: #RRGGBB
const int       LOG_BUFFER_SIZE = 512;

// Default Factory Settings
const int   DEF_SENSOR_UPDATE_MS = 500;
const int   DEF_LED_REFRESH_FPS = 25;
const int   DEF_RAZER_REFRESH_FPS = 25;
const float DEF_SMOOTHING_FACTOR = 0.150f;

enum class ReleaseEffect : int { Off = 0, Animated = 1 };
const ReleaseEffect DEF_MSI_RELEASE_EFFECT = ReleaseEffect::Off;
const ReleaseEffect DEF_RAZER_RELEASE_EFFECT = ReleaseEffect::Off;

const int   DEF_TEMP_LOW = 50;
const int   DEF_TEMP_MED = 70;
const int   DEF_TEMP_HIGH = 90;

const int   DEFAULT_PROFILE_COUNT = 5;
const int   MAX_PROFILE_COUNT = 50;
const int   PROFILE_HOTKEY_VISIBLE_ROWS = 5;
const int   PROFILE_HOTKEY_ID_BASE = 101;
const int   HOTKEY_SETTINGS_VERSION = 2;

const wchar_t* DEF_COLOR_LOW = L"#00FF00"; // Green
const wchar_t* DEF_COLOR_MED = L"#FFFF00"; // Yellow
const wchar_t* DEF_COLOR_HIGH = L"#FF0000"; // Red

const wchar_t* DEF_SERVER_URL = L"http://localhost:8085";
const wchar_t* DEF_DEVICE_TYPE = L"MSI_MB";

const int   DEF_LANGUAGE = 0; // 0 = English (default), 1 = Spanish


// ============================================================================
// INTERNATIONALIZATION (i18n)
// ============================================================================

enum Lang { LANG_EN = 0, LANG_ES = 1, LANG_COUNT };

// Active UI language. Fast, lock-free source of truth for T() (mirrors the
// persisted [Global] Language value). Default English.
std::atomic<int> g_Language{ LANG_EN };

enum StrId {
    // Tab captions (profile tabs use user labels, not translated)
    STR_TAB_NEW_PROFILE, STR_TAB_SHORTCUTS, STR_TAB_ADVANCED,
    // Profile layer
    STR_LBL_PROFILE_NAME, STR_CHK_ACTIVE, STR_BTN_DELETE_PROFILE,
    STR_GRP_RGB_DEVICES,
    STR_GRP_MSI, STR_CHK_CONTROL_MSI,
    STR_LBL_DEVICE, STR_LBL_AREA, STR_GRP_RAZER,
    STR_GRP_SOURCE,
    STR_GRP_THRESHOLDS, STR_CHK_USE_GENERAL_THERMAL,
    STR_LBL_LOW, STR_LBL_MED, STR_LBL_HIGH, STR_LBL_COLOR_HEX,
    STR_BTN_RESET_SCHEME, STR_BTN_RESET_DEFAULTS,
    // Advanced layer
    STR_GRP_ADVANCED, STR_GRP_LIGHTING_CONTROLLERS,
    STR_LBL_ADV_SENSOR, STR_LBL_ADV_LED, STR_LBL_ADV_RAZER, STR_LBL_ADV_SMOOTH,
    STR_LBL_ADV_RELEASE, STR_RELEASE_OFF, STR_RELEASE_RAZER_SPECTRUM,
    STR_GRP_DATA_SOURCES, STR_LBL_LHM_SERVER,
    STR_GRP_LANGUAGE, STR_LBL_LANGUAGE,
    // Shortcuts layer
    STR_GRP_SHORTCUTS, STR_LBL_TOGGLE, STR_LBL_ACT_PROFILE, STR_BTN_RESET_HOTKEYS,
    STR_LBL_HOTKEY_CAPTURE,
    // Bottom bar
    STR_CHK_STARTUP, STR_CHK_NOTIFICATIONS, STR_BTN_SAVE, STR_BTN_CANCEL,
    // Smoothing combo
    STR_SMOOTH_DISABLED, STR_SMOOTH_SLOW, STR_SMOOTH_NORMAL, STR_SMOOTH_FAST,
    // Sensor / area combo
    STR_LHM_NOT_FOUND, STR_SENSOR_UNAVAILABLE, STR_UNKNOWN_AREA,
    // Tray menu
    STR_TRAY_LIGHTS, STR_TRAY_ACTIVE_PROFILE, STR_TRAY_SETTINGS, STR_TRAY_ABOUT, STR_TRAY_LOG, STR_TRAY_EXIT,
    // Notifications
    STR_NOTIF_LIGHTS_ON, STR_NOTIF_LIGHTS_OFF, STR_NOTIF_SWITCHED, STR_NOTIF_LETSDANCE,
    // Message boxes
    STR_MSG_DUP_HOTKEY, STR_MSG_ERROR_TITLE, STR_MSG_ALREADY_RUNNING, STR_MSG_INFO_TITLE,
    STR_MSG_DELETE_PROFILE, STR_MSG_LAST_PROFILE, STR_MSG_ACTIVE_PROFILE,
    STR_MSG_PROFILE_LIMIT,
    STR_MSG_UNKNOWN_ERROR, STR_MSG_CRASH_TITLE,
    // Tray tooltip status
    STR_STATUS_RESTARTING, STR_STATUS_CONNECTING, STR_STATUS_INITIALIZING, STR_STATUS_MSI_RETRYING,
    // About dialog
    STR_ABOUT_BY, STR_ABOUT_DESC, STR_ABOUT_GITHUB, STR_ABOUT_CLOSE,
    // Default (factory) profile label, e.g. "Profile 3" / "Perfil 3" (%d = number)
    STR_DEFAULT_PROFILE,
    STR_CHECK_UPDATE_STARTUP, STR_CHECK_UPDATE_NOW, STR_INSTALL_UPDATE,
    STR_UPDATE_IDLE, STR_UPDATE_CHECKING, STR_UPDATE_CURRENT, STR_UPDATE_AVAILABLE,
    STR_UPDATE_DOWNLOADING, STR_UPDATE_READY, STR_UPDATE_ERROR,
    STR_UPDATE_NOTICE, STR_UPDATE_RESTART,
    STR_COUNT
};

// Translation table. Row order MUST match the StrId enum above.
static constexpr const wchar_t* const TR[LANG_COUNT][STR_COUNT] = {
    // ---- English (LANG_EN) ----
    {
        L"+", L"Shortcuts", L"Advanced",
        L"Profile Label:", L"Set as Active Profile", L"Delete profile", L"RGB Devices",
        L"MSI Hardware Control", L"Control MSI motherboard",
        L"Device:", L"Area:", L"Razer devices",
        L"Data Source",
        L"Thermal scheme", L"Use the same scheme for all devices",
        L"LOW:", L"MEDIUM:", L"HIGH:", L"Color (hex):",
        L"Reset scheme", L"Reset Defaults",
        L"Shared Thermal Engine", L"Controllers", L"Sensor Update:", L"MSI device", L"FPS:", L"Smoothing:",
        L"On release:", L"Lights off", L"Spectrum Cycling",
        L"Data Sources", L"LibreHardwareMonitor",
        L"General", L"Language:",
        L"Global Hotkeys Configuration", L"Toggle ON/OFF:", L"Activate Profile %d:", L"Reset Hotkeys",
        L"CAPTURE MODE ACTIVE",
        L"Run on Windows startup", L"Show notifications", L"Save", L"Cancel",
        L"Disabled", L"Slow", L"Normal", L"Fast",
        L"LHM Not Found (Port 8085)", L"Configured sensor unavailable", L"Unknown Area",
        L"Lights Enabled", L"Active Profile", L"Settings", L"About MysticFight", L"View Debug Log", L"Exit MysticFight",
        L"Lights ON", L"Lights OUT", L"Switched to %ls", L"Let's dance baby",
        L"Duplicate hotkey detected.", L"Error", L"MysticFight is already running.", L"Information",
        L"Delete profile \"%ls\"? This action is immediate and cannot be undone.",
        L"At least one profile must remain.",
        L"The active profile cannot be deleted. Set another profile as active, save the changes, and try again.",
        L"The maximum of %d profiles has been reached.",
        L"An unknown critical error occurred.", L"MysticFight Crash",
        L"Restarting MSI Service...", L"Connecting to SDK...", L"Initializing...", L"MSI unavailable (retrying)",
        L"By tonikelope", L"Temperature-driven RGB for MSI and supported Razer devices", L"Visit GitHub Project", L"Close",
        L"Profile %d",
        L"Check for updates at startup", L"Check now", L"Update and restart",
        L"Not checked", L"Checking...", L"Up to date", L"Available: %ls",
        L"Downloading...", L"Ready to install", L"Update check failed",
        L"MysticFight %ls is available. Open Settings to update?",
        L"The update is verified and ready. Save settings, install and restart MysticFight now?",
    },
    // ---- Spanish (LANG_ES) ----
    {
        L"+", L"Atajos", L"Avanzado",
        L"Etiqueta del perfil:", L"Establecer como perfil activo", L"Borrar perfil", L"Dispositivos RGB",
        L"Control de hardware MSI", L"Controlar placa base MSI",
        L"Dispositivo:", L"Área:", L"Dispositivos Razer",
        L"Origen de datos",
        L"Esquema térmico", L"Usar el mismo esquema para todos los dispositivos",
        L"BAJA:", L"MEDIA:", L"ALTA:", L"Color (hex):",
        L"Restaurar esquema", L"Restaurar valores",
        L"Motor térmico compartido", L"Controladoras", L"Actualización sensor:", L"Dispositivo MSI", L"FPS:", L"Suavizado:",
        L"Al liberar:", L"Apagar luces", L"Spectrum Cycling",
        L"Orígenes de datos", L"LibreHardwareMonitor",
        L"General", L"Idioma:",
        L"Configuración de atajos globales", L"Activar/Desactivar:", L"Activar perfil %d:", L"Restaurar atajos",
        L"MODO CAPTURA ACTIVADO",
        L"Ejecutar al inicio de Windows", L"Mostrar notificaciones", L"Guardar", L"Cancelar",
        L"Desactivado", L"Lento", L"Normal", L"Rápido",
        L"LHM no encontrado (Puerto 8085)", L"Sensor configurado no disponible", L"Área desconocida",
        L"Luces activadas", L"Perfil activo", L"Ajustes", L"Acerca de MysticFight", L"Ver registro de depuración", L"Salir de MysticFight",
        L"Luces encendidas", L"Luces apagadas", L"Cambiado a %ls", L"A bailar, nena",
        L"Atajo duplicado detectado.", L"Error", L"MysticFight ya se está ejecutando.", L"Información",
        L"¿Borrar el perfil \"%ls\"? Esta acción es inmediata y no se puede deshacer.",
        L"Debe quedar al menos un perfil.",
        L"No se puede borrar el perfil activo. Establece otro perfil como activo, guarda los cambios y vuelve a intentarlo.",
        L"Se ha alcanzado el máximo de %d perfiles.",
        L"Se ha producido un error crítico desconocido.", L"Fallo de MysticFight",
        L"Reiniciando servicio MSI...", L"Conectando al SDK...", L"Inicializando...", L"MSI no disponible (reintentando)",
        L"Por tonikelope", L"RGB por temperatura para MSI y dispositivos Razer compatibles", L"Visitar proyecto en GitHub", L"Cerrar",
        L"Perfil %d",
        L"Comprobar actualizaciones al iniciar", L"Comprobar ahora", L"Actualizar y reiniciar",
        L"Sin comprobar", L"Comprobando...", L"Estás al día", L"Disponible: %ls",
        L"Descargando...", L"Lista para instalar", L"Error al comprobar",
        L"Hay una nueva versión de MysticFight, %ls. ¿Abrir Ajustes para actualizar?",
        L"La actualización está verificada y lista. ¿Guardar ajustes, instalar y reiniciar MysticFight ahora?",
    },
};
static_assert(TR[LANG_EN][STR_COUNT - 1] != nullptr &&
    TR[LANG_ES][STR_COUNT - 1] != nullptr,
    "Every translation row must initialize all StrId entries");

// Returns the translated string for the active language.
inline const wchar_t* T(StrId id) {
    int l = g_Language.load();
    if (l < 0 || l >= LANG_COUNT) l = LANG_EN;
    return TR[l][id];
}


// ============================================================================
// DATA STRUCTURES & ENUMS
// ============================================================================

// Helper structure to handle SAFEARRAY locking automatically (RAII)
/**
 * SafeArrayScopedLock - A RAII wrapper for SAFEARRAY data access.
 * Ensures SafeArrayUnaccessData is called when the object goes out of scope.
 */
template <typename T>
struct SafeArrayScopedLock {
    SAFEARRAY* psa;
    T* data;
    HRESULT hr;

    SafeArrayScopedLock(SAFEARRAY* psa) : psa(psa), data(nullptr), hr(E_FAIL) {
        if (psa) {
            hr = SafeArrayAccessData(psa, (void**)&data);
        }
    }

    ~SafeArrayScopedLock() {
        if (psa && SUCCEEDED(hr)) {
            SafeArrayUnaccessData(psa);
        }
    }

    bool isLocked() const { return SUCCEEDED(hr) && data != nullptr; }
};

enum class DataSource {
    Searching,
    HTTP
};

// Persisted per-scheme input selection. LibreHardwareMonitor is the only
// implemented provider today, but keeping the provider in the scheme prevents
// the UI/config model from becoming ambiguous when more sources are added.
enum class ThermalDataSource : int {
    LibreHardwareMonitor = 0
};

struct ThermalScheme {
    ThermalDataSource dataSource = ThermalDataSource::LibreHardwareMonitor;
    std::wstring sensorId;
    int tempLow = DEF_TEMP_LOW;
    int tempMed = DEF_TEMP_MED;
    int tempHigh = DEF_TEMP_HIGH;
    COLORREF colorLow = RGB(0, 255, 0);
    COLORREF colorMed = RGB(255, 255, 0);
    COLORREF colorHigh = RGB(255, 0, 0);
};

struct Config {
    wchar_t targetDevice[256] = {};
    int targetLedIndex = 0;
    wchar_t webServerUrl[256] = {};
    wchar_t label[64] = {};
    // Semicolon-separated physical device IDs selected in this profile.
    std::wstring razerDeviceIds;
    bool controlMsi = false;
    bool controlRazer = false;
    // Existing configurations keep their historical shared behavior until the
    // user explicitly enables per-device schemes.
    bool useGeneralThermal = true;
    ThermalScheme generalThermal;
    ThermalScheme msiThermal;
    std::map<std::wstring, ThermalScheme> razerThermals;
};

struct AppHotkeys {
    WORD toggleLEDs = 0;
    // Kept index-aligned with GlobalConfig::profiles. Missing/new entries are
    // deliberately unassigned (0), so creating a profile never claims a key.
    std::vector<WORD> profiles;
};

struct RazerDeviceSettings {
    int refreshFPS = DEF_RAZER_REFRESH_FPS;
    ReleaseEffect releaseEffect = DEF_RAZER_RELEASE_EFFECT;
};

struct GlobalConfig {
    bool checkForUpdates = true;
    std::vector<Config> profiles = std::vector<Config>(DEFAULT_PROFILE_COUNT);
    int activeProfileIndex = 0;
    AppHotkeys hotkeys = {};
    wchar_t lhmServerUrl[256] = {};
    // Global performance/advanced settings (shared by all profiles)
    int sensorUpdateMS = 0;
    int ledRefreshFPS = 0;
    float smoothingFactor = 0.0f;
    ReleaseEffect msiReleaseEffect = DEF_MSI_RELEASE_EFFECT;
    // Exact style name advertised by MLAPI_GetLedInfo. Empty preserves the
    // legacy automatic choice for configurations created before this setting.
    std::wstring msiReleaseStyle;
    // Razer timing and release behavior are independent for every physical
    // device. Unknown/new devices always start at 25 FPS with lights off.
    std::map<std::wstring, RazerDeviceSettings> razerDeviceSettings;
};


// ============================================================================
// MSI SDK TYPE DEFINITIONS
// ============================================================================
typedef int (*LPMLAPI_Initialize)();
typedef int (*LPMLAPI_GetDeviceInfo)(SAFEARRAY** pDevType, SAFEARRAY** pLedCount);
typedef int (*LPMLAPI_GetDeviceNameEx)(BSTR type, DWORD index, BSTR* pDevName);
typedef int (*LPMLAPI_GetLedInfo)(BSTR, DWORD, BSTR*, SAFEARRAY**);
typedef int (*LPMLAPI_SetLedColor)(BSTR type, DWORD index, DWORD R, DWORD G, DWORD B);
typedef int (*LPMLAPI_SetLedStyle)(BSTR type, DWORD index, BSTR style);
typedef int (*LPMLAPI_SetLedSpeed)(BSTR type, DWORD index, DWORD level);
typedef int (*LPMLAPI_Release)();

// SDK process-isolation protocol. MysticFight launches a hidden copy of itself
// with --sdk-host; only that child loads and calls the vendor DLL. Fixed-size
// packets keep the protocol simple and deterministic across anonymous pipes.
const DWORD SDK_IPC_MAGIC = 0x4D465344; // "MFSD"
const DWORD SDK_IPC_VERSION = 4;
const int SDK_IPC_TIMEOUT = -10001;
const int SDK_IPC_BROKEN = -10002;
const int SDK_HOST_LOAD_FAILED = -10003;
const int SDK_HOST_PROTOCOL_ERROR = -10004;
const int SDK_HOST_COM_FAILED = -10005;
const int SDK_IPC_CANCELLED = -10006;
const DWORD SDK_IPC_MAX_DEVICES = 16;
const DWORD SDK_IPC_MAX_AREAS = 32;

enum class SdkCommand : DWORD {
    Initialize = 1,
    SetStyle = 2,
    SetColor = 3,
    Heartbeat = 4,
    Shutdown = 5
};

struct SdkIpcRequest {
    DWORD magic;
    DWORD version;
    DWORD sequence;
    SdkCommand command;
    wchar_t device[256];
    DWORD ledIndex;
    DWORD r, g, b;
    wchar_t style[128];
};

struct SdkIpcArea {
    DWORD index;
    wchar_t name[128];
    wchar_t animatedReleaseStyle[128];
    // Unit-separator-delimited exact style names. A whole name is omitted if
    // the fixed diagnostic/inventory payload is full; names are never cut.
    wchar_t supportedStyles[512];
};

struct SdkIpcDevice {
    wchar_t type[256];
    wchar_t friendly[256];
    DWORD areaCount;
    SdkIpcArea areas[SDK_IPC_MAX_AREAS];
};

struct SdkIpcResponse {
    DWORD magic;
    DWORD version;
    DWORD sequence;
    DWORD hostProcessId;
    int result;
    int initializeResult;
    int deviceInfoResult;
    DWORD deviceCount;
    SdkIpcDevice devices[SDK_IPC_MAX_DEVICES];
};

const DWORD SDK_IPC_RESPONSE_HEADER_SIZE = static_cast<DWORD>(offsetof(SdkIpcResponse, devices));


// ============================================================================
// COM SMART POINTERS (Task Scheduler Wrapper)
// ============================================================================
_COM_SMARTPTR_TYPEDEF(ITaskService, __uuidof(ITaskService));
_COM_SMARTPTR_TYPEDEF(ITaskFolder, __uuidof(ITaskFolder));
_COM_SMARTPTR_TYPEDEF(IRegisteredTask, __uuidof(IRegisteredTask));
_COM_SMARTPTR_TYPEDEF(IRunningTask, __uuidof(IRunningTask));
_COM_SMARTPTR_TYPEDEF(ITaskDefinition, __uuidof(ITaskDefinition));
_COM_SMARTPTR_TYPEDEF(IActionCollection, __uuidof(IActionCollection));
_COM_SMARTPTR_TYPEDEF(IAction, __uuidof(IAction));
_COM_SMARTPTR_TYPEDEF(IExecAction, __uuidof(IExecAction));
_COM_SMARTPTR_TYPEDEF(ITaskSettings, __uuidof(ITaskSettings));
_COM_SMARTPTR_TYPEDEF(IPrincipal, __uuidof(IPrincipal));
_COM_SMARTPTR_TYPEDEF(ITriggerCollection, __uuidof(ITriggerCollection));
_COM_SMARTPTR_TYPEDEF(ITrigger, __uuidof(ITrigger));
_COM_SMARTPTR_TYPEDEF(ILogonTrigger, __uuidof(ILogonTrigger));


// ============================================================================
// GLOBAL STATE VARIABLES
// ============================================================================

// g_Global is the editable/persisted model used by Settings. Worker threads
// consume only g_RuntimeGlobal, which changes atomically on Save/profile switch.
// This prevents tab navigation from leaking uncommitted draft values to RGB.
GlobalConfig g_Global;
GlobalConfig g_RuntimeGlobal;
std::recursive_mutex g_cfgMutex;

// Atomic Logic Flags
std::atomic<DataSource> g_activeSource{ DataSource::Searching };
std::atomic<bool> g_Running{ true };
std::atomic<bool> g_windows_shutdown{ false };
std::atomic<bool> g_LedsEnabled{ true };
std::atomic<bool> g_NotificationsEnabled{ true };
std::atomic<int> g_httpConnectionDrops{ 0 };
std::atomic<bool> g_SettingsOpen{ false };
std::atomic<bool> g_AboutOpen{ false };
std::atomic<bool> g_pendingStyleChange{ true };
// Searching is also the initial discovery state. Only a confirmed loss after
// a working HTTP source may request MSI's white breathing fallback.
std::atomic<bool> g_msiSearchFallbackActive{ false };
std::atomic<int> g_ConfigVersion{ 0 };
// Desired LED state and its diagnostic generation are one logical value.
// Guard them together so the engine never acknowledges a mixed snapshot.
std::mutex g_ledRequestMutex;
ULONGLONG g_ledCommandGeneration = 0;

// One immutable logical sample is published for all configured sensors. The
// sensor thread replaces the complete map after a single HTTP fetch + JSON
// parse, so renderers can never combine values from different polling cycles.
using TemperatureSnapshot = std::map<std::wstring, float>;
std::mutex g_temperatureMutex;
TemperatureSnapshot g_asyncTemperatures;

// LED Real-time State Tracking
std::atomic<DWORD> lastR{ RGB_LED_REFRESH }, lastG{ RGB_LED_REFRESH }, lastB{ RGB_LED_REFRESH };
std::atomic<float> currR{ 0.0f }, currG{ 0.0f }, currB{ 0.0f };
std::atomic<float> lastTemp{ -1.0f };

// Thread Synchronization Handles
HANDLE g_hSensorEvent = NULL;
HANDLE g_hMutex = NULL;
HANDLE g_hEngineEvent = NULL;   // wakes the LED engine thread on state/config changes
HANDLE g_hHwReadyEvent = NULL;  // signaled once the engine has enumerated hardware
HANDLE g_hRazerEvent = NULL;    // wakes the independent Razer HID worker
HANDLE g_hMsiReleaseDoneEvent = NULL;   // MSI release attempt completed during worker shutdown
HANDLE g_hRazerReleaseDoneEvent = NULL; // Razer release attempts completed during worker shutdown
HWND   g_hSettingsDlg = NULL;   // the open settings dialog, or NULL (UI thread only)

// Hardware SDK State
HMODULE g_hLibrary = NULL;

// Hardware snapshot: the SDK-owning thread enumerates all devices and their LED
// areas here so the settings dialog can populate its combos WITHOUT calling the
// MSI SDK from the UI thread (which would race with the engine thread).
struct HwArea {
    DWORD index = 0;
    std::wstring name;
    // Exact SDK-advertised style used when releasing this area to an
    // autonomous animated effect. Empty means release must fall back to Off.
    std::wstring animatedReleaseStyle;
    // Exact styles captured during the existing enumeration. Reading this
    // cache from Settings never triggers an SDK call.
    std::vector<std::wstring> supportedStyles;
};
struct HwDevice { std::wstring type; std::wstring friendly; std::vector<HwArea> areas; };
std::vector<HwDevice> g_hwSnapshot;
std::mutex g_hwMutex;

// Razer detection is strictly read-only. The worker publishes this snapshot so
// Settings can show the keyboard panel without ever touching HID from the UI.
RazerOrnataController::DetectionResult g_razerDetection;
std::mutex g_razerDetectionMutex;
std::atomic<bool> g_razerDetected{ false };
std::atomic<bool> g_razerAnyDetected{ false };

std::atomic<ULONGLONG> g_lastDataSourceSearchRetry{ 0 };

// SDK AUTO RESET
enum class SdkRecoveryStage { ConnectHost, StopService, StartService };
std::atomic<bool> g_Resetting_sdk{ false };
SdkRecoveryStage g_ResetStage = SdkRecoveryStage::ConnectHost;
ULONGLONG g_ResetTimer = 0;
int g_sdkFailCount = 0;
int g_sdkSuccessStreak = 0;
const int MAX_SDK_FAILURES = 5;

// SDK helper process state. These handles are owned exclusively by EngineThread.
HANDLE g_hSdkHostProcess = NULL;
HANDLE g_hSdkJob = NULL;
HANDLE g_hSdkRequestWrite = NULL;
HANDLE g_hSdkResponseRead = NULL;
DWORD g_sdkHostProcessId = 0;
DWORD g_sdkSequence = 0;
ULONGLONG g_lastSdkProgress = 0;
ULONGLONG g_lastSdkHeartbeatLog = 0;
bool g_isSdkHost = false;

// SDK Function Pointers
LPMLAPI_Initialize      lpMLAPI_Initialize = nullptr;
LPMLAPI_GetDeviceInfo   lpMLAPI_GetDeviceInfo = nullptr;
LPMLAPI_SetLedColor     lpMLAPI_SetLedColor = nullptr;
LPMLAPI_SetLedStyle     lpMLAPI_SetLedStyle = nullptr;
LPMLAPI_SetLedSpeed     lpMLAPI_SetLedSpeed = nullptr;
LPMLAPI_Release         lpMLAPI_Release = nullptr;
LPMLAPI_GetDeviceNameEx lpMLAPI_GetDeviceNameEx = nullptr;
LPMLAPI_GetLedInfo      lpMLAPI_GetLedInfo = nullptr;

// Helper Accessor Macro for Thread Safety
inline Config& GetCfgSafe() { return g_Global.profiles[g_Global.activeProfileIndex]; }
#define g_cfg GetCfgSafe()
inline const Config& GetRuntimeCfgSafe() {
    return g_RuntimeGlobal.profiles[g_RuntimeGlobal.activeProfileIndex];
}

static int ProfileCount() {
    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
    return static_cast<int>(g_Global.profiles.size());
}

static bool IsProfileIndex(const int index) {
    return index >= 0 && index < ProfileCount();
}

static bool CanAddProfile() { return ProfileCount() < MAX_PROFILE_COUNT; }
static int AddProfileTabIndex() {
    return CanAddProfile() ? ProfileCount() : -1;
}
static int ShortcutsTabIndex() {
    return ProfileCount() + (CanAddProfile() ? 1 : 0);
}
static int AdvancedTabIndex() { return ShortcutsTabIndex() + 1; }

// The top navigation is rendered as two adjacent tab controls: the profile
// strip contains the profiles plus the add tab and can overflow, while the
// Shortcuts/Advanced action strip stays permanently visible. These helpers
// keep the rest of Settings working with one logical index.
static int SettingsActionTabCount() { return 2; }

static int LogicalTabFromActionTab(const int actionTab) {
    if (actionTab < 0 || actionTab >= SettingsActionTabCount()) return -1;
    return ShortcutsTabIndex() + actionTab;
}

static int ActionTabFromLogicalTab(const int logicalTab) {
    const int actionTab = logicalTab - ShortcutsTabIndex();
    return actionTab >= 0 && actionTab < SettingsActionTabCount()
        ? actionTab
        : -1;
}

HICON g_hIconColor = NULL;
HICON g_hIconGray = NULL;

// ============================================================================
// UTILITY FUNCTIONS (Logging, Strings, & Privileges)
// ============================================================================

/**
 * Updates the tray icon tooltip to show real-time status
 */
static void UpdateStatus(HWND hWnd, const wchar_t* status) {
    NOTIFYICONDATAW nid = { sizeof(nid), hWnd, 1, NIF_TIP | NIF_ICON };

    // Seleccionamos el icono según el estado
    nid.hIcon = g_LedsEnabled ? g_hIconColor : g_hIconGray;

    if (status != NULL) {
        swprintf_s(nid.szTip, L"MysticFight %ls (by tonikelope) - %ls", APP_VERSION, status);
    }
    else {
        swprintf_s(nid.szTip, L"MysticFight %ls (by tonikelope)", APP_VERSION);
    }

    Shell_NotifyIconW(NIM_MODIFY, &nid);
}

/**
 * Standard thread-safe logger to file
 */
static void Log(const char* text) {
    // The SDK host reports through IPC. Avoid two processes appending to the
    // same ofstream without an inter-process lock.
    if (g_isSdkHost) return;

    static std::mutex logMutex;
    std::lock_guard<std::mutex> lock(logMutex);

    time_t now = time(0);
    char dt[26];
    ctime_s(dt, sizeof(dt), &now);
    dt[24] = '\0';

    std::ofstream out(LOG_FILENAME, std::ios::app);
    if (out) {
        out << "[" << dt << "] " << text << "\n";
    }
}

/**
 * Log MSI SDK specific errors with human-readable descriptions
 */
static void LogSDKError(const char* functionName, int errorCode) {
    std::string errorDesc;
    switch (errorCode) {
    case MLAPI_ERROR:             errorDesc = "Generic error"; break;
    case MLAPI_TIMEOUT:           errorDesc = "Request timeout"; break;
    case MLAPI_NO_IMPLEMENTED:    errorDesc = "MSI application not found or version not supported"; break;
    case MLAPI_NOT_INITIALIZED:   errorDesc = "SDK not initialized"; break;
    case MLAPI_INVALID_ARGUMENT:  errorDesc = "Invalid parameter value"; break;
    case MLAPI_DEVICE_NOT_FOUND:  errorDesc = "Device not found"; break;
    case MLAPI_NOT_SUPPORTED:     errorDesc = "Feature not supported"; break;
    case SDK_IPC_TIMEOUT:         errorDesc = "Isolated SDK host did not answer before the watchdog deadline"; break;
    case SDK_IPC_BROKEN:          errorDesc = "Isolated SDK host stopped or its IPC channel broke"; break;
    case SDK_HOST_LOAD_FAILED:    errorDesc = "Isolated SDK host could not load or bind the MSI SDK"; break;
    case SDK_HOST_PROTOCOL_ERROR: errorDesc = "Isolated SDK host returned an invalid IPC packet"; break;
    case SDK_HOST_COM_FAILED:     errorDesc = "Isolated SDK host could not initialize COM"; break;
    default:                      errorDesc = "Unknown SDK error code: " + std::to_string(errorCode); break;
    }

    char buffer[LOG_BUFFER_SIZE];
    snprintf(buffer, LOG_BUFFER_SIZE, "[MysticFight] SDK Error in %s: %s", functionName, errorDesc.c_str());
    Log(buffer);
}

/**
 * Prevents log file from growing indefinitely
 */
static void TrimLogFile() {
    WIN32_FILE_ATTRIBUTE_DATA fad;
    if (!GetFileAttributesExW(LOG_FILENAME, GetFileExInfoStandard, &fad)) return;

    LARGE_INTEGER size;
    size.LowPart = fad.nFileSizeLow;
    size.HighPart = fad.nFileSizeHigh;
    if (size.QuadPart < 1024 * 1024) return; // 1MB Limit

    std::vector<std::string> lines;
    std::string line;
    {
        std::ifstream in(LOG_FILENAME);
        if (!in.is_open()) return;
        while (std::getline(in, line)) {
            lines.push_back(line);
        }
    }

    if (lines.size() > 500) {
        std::ofstream out(LOG_FILENAME, std::ios::trunc);
        if (out.is_open()) {
            for (size_t i = lines.size() - 500; i < lines.size(); ++i) {
                out << lines[i] << "\n";
            }
        }
    }
}

/**
 * Executes a process without administrative inheritance
 */
static void RunShellNonAdmin(const wchar_t* path) {
    ShellExecuteW(NULL, L"open", L"explorer.exe", path, NULL, SW_SHOWNORMAL);
}

/**
 * Requests SeDebugPrivilege to allow process termination
 */
static bool EnableDebugPrivilege() {
    HANDLE hToken;
    LUID luid;
    TOKEN_PRIVILEGES tp;

    if (!OpenProcessToken(GetCurrentProcess(), TOKEN_ADJUST_PRIVILEGES | TOKEN_QUERY, &hToken)) return false;
    if (!LookupPrivilegeValue(NULL, SE_DEBUG_NAME, &luid)) { CloseHandle(hToken); return false; }

    tp.PrivilegeCount = 1;
    tp.Privileges[0].Luid = luid;
    tp.Privileges[0].Attributes = SE_PRIVILEGE_ENABLED;

    bool result = AdjustTokenPrivileges(hToken, FALSE, &tp, sizeof(TOKEN_PRIVILEGES), NULL, NULL);
    CloseHandle(hToken);
    return result && (GetLastError() == ERROR_SUCCESS);
}

/**
 * Modern Windows Notification (Toast style via Tray)
 */
static void ShowNotification(HWND hWnd, const wchar_t* title, const wchar_t* info, DWORD iconType = NIIF_USER) {
    if (!g_NotificationsEnabled) return;
    NOTIFYICONDATAW nid = { sizeof(NOTIFYICONDATAW), hWnd, 1, NIF_INFO };
    wcsncpy_s(nid.szInfoTitle, title, _TRUNCATE);
    wcsncpy_s(nid.szInfo, info, _TRUNCATE);
    nid.dwInfoFlags = iconType | NIIF_LARGE_ICON;
    Shell_NotifyIconW(NIM_MODIFY, &nid);
}

/**
 * Toggles the LED state and updates UI/Hardware
 */
static void ToggleLights(HWND hWnd) {
    bool enabled;
    ULONGLONG generation;
    {
        std::lock_guard<std::mutex> lock(g_ledRequestMutex);
        enabled = !g_LedsEnabled.load();
        g_LedsEnabled = enabled;
        generation = ++g_ledCommandGeneration;
        lastR = RGB_LED_REFRESH;
        g_pendingStyleChange = true;
    }

    char trace[160];
    snprintf(trace, sizeof(trace), "[LED] REQUEST generation=%llu state=%s",
        generation, enabled ? "ON" : "OFF");
    Log(trace);

    SetEvent(g_hSensorEvent);
    SetEvent(g_hEngineEvent);
    if (g_hRazerEvent) SetEvent(g_hRazerEvent);

    // Both toggle entry points run on the UI thread. Persist just this state so
    // an open Settings draft cannot be saved as a side effect of the toggle.
    if (!WritePrivateProfileStringW(L"Global", L"LightsEnabled", enabled ? L"1" : L"0", INI_FILE)) {
        char message[192];
        snprintf(message, sizeof(message),
            "[Config] Could not persist lights state=%s (Win32 %lu)",
            enabled ? "ON" : "OFF", GetLastError());
        Log(message);
    }

    // UI Notification
    ShowNotification(hWnd, L"MysticFight", enabled ? T(STR_NOTIF_LIGHTS_ON) : T(STR_NOTIF_LIGHTS_OFF));

    UpdateStatus(hWnd, NULL);

    // Audio Feedback
    PlaySound(MAKEINTRESOURCE(enabled ? IDR_WAV_LIGHTS_ON : IDR_WAV_LIGHTS_OFF),
        GetModuleHandle(NULL), SND_RESOURCE | SND_ASYNC);
}

/**
 * Terminates an external process by filename
 */
static void KillProcessByName(const wchar_t* filename) {
    EnableDebugPrivilege();

    HANDLE hSnap = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0);
    if (hSnap == INVALID_HANDLE_VALUE) return;

    PROCESSENTRY32W pe;
    pe.dwSize = sizeof(PROCESSENTRY32W);

    if (Process32FirstW(hSnap, &pe)) {
        do {
            if (_wcsicmp(pe.szExeFile, filename) == 0) {
                HANDLE hProc = OpenProcess(PROCESS_TERMINATE, FALSE, pe.th32ProcessID);
                if (hProc) {
                    if (TerminateProcess(hProc, 1)) {
                        char buf[128];
                        snprintf(buf, sizeof(buf), "[Watchdog] Successfully terminated: %ls", filename);
                        Log(buf);
                    }
                    else {
                        Log("[Watchdog] Found process but TerminateProcess failed.");
                    }
                    CloseHandle(hProc);
                }
                else {
                    DWORD err = GetLastError();
                    char buf[128];
                    snprintf(buf, sizeof(buf), "[Watchdog] OpenProcess failed for %ls (Error: %lu)", filename, err);
                    Log(buf);
                }
            }
        } while (Process32NextW(hSnap, &pe));
    }
    CloseHandle(hSnap);
}

/**
 * String duplication on Process Heap
 */
static wchar_t* HeapDupString(const wchar_t* src) {
    if (!src) return nullptr;
    size_t size = (wcslen(src) + 1) * sizeof(wchar_t);
    wchar_t* dest = (wchar_t*)HeapAlloc(GetProcessHeap(), HEAP_ZERO_MEMORY, size);
    if (dest) wcscpy_s(dest, wcslen(src) + 1, src);
    return dest;
}

/**
 * Clears ComboBox items and frees associated heap data
 */
static void ClearComboHeapData(HWND hCombo) {
    int count = (int)SendMessage(hCombo, CB_GETCOUNT, 0, 0);
    for (int i = 0; i < count; i++) {
        wchar_t* ptr = (wchar_t*)SendMessage(hCombo, CB_GETITEMDATA, i, 0);
        if (ptr && ptr != (wchar_t*)CB_ERR) {
            HeapFree(GetProcessHeap(), 0, ptr);
        }
    }
    SendMessage(hCombo, CB_RESETCONTENT, 0, 0);
}


// ============================================================================
// COLOR CONVERSION HELPERS
// ============================================================================

static bool IsValidHex(const wchar_t* hex) {
    if (!hex || wcslen(hex) != HEX_COLOR_LEN || hex[0] != L'#') return false;
    for (int i = 1; i < HEX_COLOR_LEN; i++) {
        if (!iswxdigit(hex[i])) return false;
    }
    return true;
}

static COLORREF HexToColor(const wchar_t* hex) {
    if (hex[0] == L'#') hex++;
    unsigned int r = 0, g = 0, b = 0;
    if (swscanf_s(hex, L"%02x%02x%02x", &r, &g, &b) == 3) {
        return RGB(r, g, b);
    }
    return RGB(0, 0, 0);
}

static void ColorToHex(COLORREF color, wchar_t* out, size_t size) {
    swprintf_s(out, size, L"#%02X%02X%02X", GetRValue(color), GetGValue(color), GetBValue(color));
}

static bool IsColorDark(COLORREF col) {
    double brightness = (GetRValue(col) * 299 + GetGValue(col) * 587 + GetBValue(col) * 114) / 1000.0;
    return brightness < 128.0;
}

static int GetIntFromSafeArray(void* pRawData, VARTYPE vt, int index) {
    if (!pRawData) return 0;
    switch (vt) {
    case VT_BSTR: return _wtoi(((BSTR*)pRawData)[index]);
    case VT_I4: case VT_INT: return (int)((long*)pRawData)[index];
    case VT_UI4: case VT_UINT: return (int)((unsigned int*)pRawData)[index];
    case VT_I2: return (int)((short*)pRawData)[index];
    default: return 0;
    }
}


// ============================================================================
// HOTKEY MANAGEMENT
// ============================================================================

static UINT GetModifiersFromHotkey(WORD hotkey) {
    BYTE modifiers = HIBYTE(hotkey);
    UINT fsModifiers = 0;
    if (modifiers & HOTKEYF_SHIFT) fsModifiers |= MOD_SHIFT;
    if (modifiers & HOTKEYF_CONTROL) fsModifiers |= MOD_CONTROL;
    if (modifiers & HOTKEYF_ALT) fsModifiers |= MOD_ALT;
    return fsModifiers;
}

static WORD GetHotkeyForUI(UINT mod, UINT vk) {
    BYTE uiMod = 0;
    if (mod & MOD_SHIFT) uiMod |= HOTKEYF_SHIFT;
    if (mod & MOD_CONTROL) uiMod |= HOTKEYF_CONTROL;
    if (mod & MOD_ALT) uiMod |= HOTKEYF_ALT;
    return MAKEWORD(vk, uiMod);
}

static void SafeRegisterHotkey(HWND hWnd, int id, WORD hotkeyConfig) {
    if (!hWnd) return;
    UINT vk = LOBYTE(hotkeyConfig);
    if (vk == 0) return;
    UINT mod = GetModifiersFromHotkey(hotkeyConfig);
    if (!RegisterHotKey(hWnd, id, mod | MOD_NOREPEAT, vk)) {
        const DWORD error = GetLastError();
        char message[192];
        snprintf(message, sizeof(message),
            "[Hotkeys] RegisterHotKey failed id=%d vk=0x%02X modifiers=0x%X error=%lu",
            id, vk, mod, error);
        Log(message);
    }
}

static void RegisterAppHotkeys(HWND hWnd) {
    if (!hWnd) return;
    UnregisterHotKey(hWnd, 1);
    for (int i = 0; i < MAX_PROFILE_COUNT; ++i) {
        UnregisterHotKey(hWnd, PROFILE_HOTKEY_ID_BASE + i);
    }

    AppHotkeys hotkeys;
    int profileCount = 0;
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        hotkeys = g_Global.hotkeys;
        profileCount = static_cast<int>(g_Global.profiles.size());
    }
    SafeRegisterHotkey(hWnd, 1, hotkeys.toggleLEDs);
    const int registeredProfiles = (std::min)(profileCount,
        static_cast<int>(hotkeys.profiles.size()));
    for (int i = 0; i < registeredProfiles; ++i) {
        SafeRegisterHotkey(hWnd, PROFILE_HOTKEY_ID_BASE + i,
            hotkeys.profiles[i]);
    }
}


// ============================================================================
// NETWORK & JSON PARSING (LibreHardwareMonitor Integration)
// ============================================================================

/**
 * Thread-safe HTTP fetcher for LHM JSON data
 */
static std::string FetchLHMJson(const wchar_t* serverUrl, int timeout) {
    if (!g_Running || !serverUrl || !serverUrl[0]) return "";

    // Per-call WinHTTP handles: no shared global session/connection state, so
    // any number of threads (the sensor loop AND the settings dialog) can fetch
    // concurrently without racing on — or closing out from under each other —
    // shared handles. Handles are always released before returning.
    HINTERNET hSession = WinHttpOpen(L"MysticFight/2.0", WINHTTP_ACCESS_TYPE_DEFAULT_PROXY, NULL, NULL, 0);
    if (!hSession) return "";
    WinHttpSetTimeouts(hSession, timeout, timeout, timeout, timeout);

    std::string responseData;

    URL_COMPONENTS urlComp = { sizeof(urlComp) };
    urlComp.dwHostNameLength = (DWORD)-1;
    urlComp.dwUrlPathLength = (DWORD)-1;

    if (WinHttpCrackUrl(serverUrl, (DWORD)wcslen(serverUrl), 0, &urlComp) &&
        urlComp.lpszHostName && urlComp.dwHostNameLength > 0) {
        std::wstring host(urlComp.lpszHostName, urlComp.dwHostNameLength);
        HINTERNET hConnect = WinHttpConnect(hSession, host.c_str(), urlComp.nPort, 0);
        if (hConnect) {
            HINTERNET hRequest = WinHttpOpenRequest(hConnect, L"GET", L"/data.json", NULL, NULL, NULL, 0);
            if (hRequest) {
                if (WinHttpSendRequest(hRequest, NULL, 0, NULL, 0, 0, 0) && WinHttpReceiveResponse(hRequest, NULL)) {
                    DWORD dwSize = 0, dwDownloaded = 0;
                    // Check g_Running in the read loop in case the JSON is huge
                    while (g_Running && WinHttpQueryDataAvailable(hRequest, &dwSize) && dwSize > 0) {
                        if (responseData.size() + dwSize > MAX_HTTP_RESPONSE_SIZE) break;
                        char chunk[4096];
                        DWORD toRead = (dwSize > sizeof(chunk)) ? sizeof(chunk) : dwSize;
                        if (WinHttpReadData(hRequest, chunk, toRead, &dwDownloaded)) {
                            responseData.append(chunk, dwDownloaded);
                        }
                        else break;
                    }
                }
                WinHttpCloseHandle(hRequest);
            }
            WinHttpCloseHandle(hConnect);
        }
    }

    WinHttpCloseHandle(hSession);
    return responseData;
}

/**
 * Modern JSON Logic: Clean LHM Value Strings
 */
static float ParseLHMValue(const json& jVal) {
    try {
        if (jVal.is_number()) return jVal.get<float>();

        if (jVal.is_string()) {
            std::string valStr = jVal.get<std::string>();
            std::replace(valStr.begin(), valStr.end(), ',', '.'); // Coma a punto

            size_t spacePos = valStr.find(' ');
            if (spacePos != std::string::npos) valStr = valStr.substr(0, spacePos);

            return std::stof(valStr);
        }
    }
    catch (...) { return -1.0f; }
    return -1.0f;
}

/**
 * Modern JSON Logic: Recursive Search
 */
static float FindSensorValueRecursive(const json& jNode, const std::string& targetId) {
    if (jNode.is_object()) {
        // CORRECCIÓN: Usamos "SensorId" que es único y estable
        if (jNode.contains("SensorId")) {
            std::string currentSensorId = jNode["SensorId"].get<std::string>();

            if (currentSensorId == targetId) {
                if (jNode.contains("Value") && !jNode["Value"].is_null()) {
                    return ParseLHMValue(jNode["Value"]);
                }
            }
        }

        // Si no es el buscado, mirar en hijos
        if (jNode.contains("Children") && jNode["Children"].is_array()) {
            for (const auto& child : jNode["Children"]) {
                float val = FindSensorValueRecursive(child, targetId);
                if (val != -1.0f) return val;
            }
        }
    }
    else if (jNode.is_array()) {
        for (const auto& element : jNode) {
            float val = FindSensorValueRecursive(element, targetId);
            if (val != -1.0f) return val;
        }
    }
    return -1.0f;
}



static std::string WideToUtf8(const std::wstring& value) {
    if (value.empty()) return {};
    const int size = WideCharToMultiByte(CP_UTF8, 0, value.c_str(),
        static_cast<int>(value.size()), nullptr, 0, nullptr, nullptr);
    if (size <= 0) return {};
    std::string result(static_cast<size_t>(size), '\0');
    WideCharToMultiByte(CP_UTF8, 0, value.c_str(), static_cast<int>(value.size()),
        result.data(), size, nullptr, nullptr);
    return result;
}

// Extract every requested sensor from one parsed LHM tree. This deliberately
// walks the DOM once, regardless of how many MSI/Razer controllers use
// independent sensors.
static void CollectRequestedSensorValues(const json& node,
    const std::map<std::string, std::wstring>& requested,
    TemperatureSnapshot& values) {
    if (requested.empty() || values.size() >= requested.size()) return;
    if (node.is_object()) {
        if (node.contains("SensorId") && node["SensorId"].is_string()) {
            const auto id = node["SensorId"].get<std::string>();
            const auto requestedSensor = requested.find(id);
            if (requestedSensor != requested.end() && node.contains("Value") &&
                !node["Value"].is_null()) {
                const float value = ParseLHMValue(node["Value"]);
                if (value >= 0.0f) values[requestedSensor->second] = value;
            }
        }
        if (node.contains("Children") && node["Children"].is_array()) {
            for (const auto& child : node["Children"]) {
                CollectRequestedSensorValues(child, requested, values);
                if (values.size() >= requested.size()) break;
            }
        }
    }
    else if (node.is_array()) {
        for (const auto& element : node) {
            CollectRequestedSensorValues(element, requested, values);
            if (values.size() >= requested.size()) break;
        }
    }
}


// ============================================================================
// CONFIGURATION PERSISTENCE (INI)
// ============================================================================

static std::wstring ReadIniString(const wchar_t* section, const wchar_t* key) {
    std::vector<wchar_t> buffer(256);
    for (;;) {
        const DWORD copied = GetPrivateProfileStringW(section, key, L"", buffer.data(),
            static_cast<DWORD>(buffer.size()), INI_FILE);
        if (copied + 1 < buffer.size() || buffer.size() >= 32768) {
            return std::wstring(buffer.data(), copied);
        }
        buffer.resize(buffer.size() * 2);
    }
}

static std::vector<std::wstring> ReadIniSectionNames() {
    std::vector<wchar_t> buffer(4096);
    for (;;) {
        const DWORD copied = GetPrivateProfileSectionNamesW(buffer.data(),
            static_cast<DWORD>(buffer.size()), INI_FILE);
        if (copied < buffer.size() - 2 || buffer.size() >= 262144) {
            std::vector<std::wstring> sections;
            for (const wchar_t* name = buffer.data(); *name; name += wcslen(name) + 1) {
                sections.emplace_back(name);
            }
            return sections;
        }
        buffer.resize(buffer.size() * 2);
    }
}

static void CleanupObsoleteProfileSections(const int profileCount,
    const std::set<std::wstring>& liveThermalSections) {
    for (const std::wstring& section : ReadIniSectionNames()) {
        if (section.starts_with(L"ProfileThermal_") &&
            !liveThermalSections.contains(section)) {
            WritePrivateProfileStringW(section.c_str(), nullptr, nullptr, INI_FILE);
            continue;
        }
        constexpr const wchar_t* settingsPrefix = L"Settings_";
        if (!section.starts_with(settingsPrefix)) continue;
        const wchar_t* suffix = section.c_str() + wcslen(settingsPrefix);
        wchar_t* end = nullptr;
        const long index = wcstol(suffix, &end, 10);
        if (suffix != end && end && *end == L'\0' && index >= profileCount) {
            WritePrivateProfileStringW(section.c_str(), nullptr, nullptr, INI_FILE);
        }
    }
}

static std::set<std::wstring> ParseRazerDeviceIds(const wchar_t* value) {
    std::set<std::wstring> result;
    if (!value || !*value) return result;
    std::wstring input(value);
    std::size_t start = 0;
    while (start <= input.size()) {
        const std::size_t end = input.find(L';', start);
        const std::wstring key = input.substr(start,
            end == std::wstring::npos ? std::wstring::npos : end - start);
        if (!key.empty()) result.insert(key);
        if (end == std::wstring::npos) break;
        start = end + 1;
    }
    return result;
}

struct RuntimeConfigChanges {
    bool sensorInputs = false;
    bool sensorTiming = false;
    bool msi = false;
    bool razer = false;

    bool Any() const {
        return sensorInputs || sensorTiming || msi || razer;
    }
};

static bool SameThermalScheme(const ThermalScheme& left,
    const ThermalScheme& right) {
    return left.dataSource == right.dataSource &&
        left.sensorId == right.sensorId &&
        left.tempLow == right.tempLow &&
        left.tempMed == right.tempMed &&
        left.tempHigh == right.tempHigh &&
        left.colorLow == right.colorLow &&
        left.colorMed == right.colorMed &&
        left.colorHigh == right.colorHigh;
}

static bool SameThermalInput(const ThermalScheme& left,
    const ThermalScheme& right) {
    return left.dataSource == right.dataSource &&
        left.sensorId == right.sensorId;
}

static const Config* ActiveRuntimeProfile(const GlobalConfig& config) {
    if (config.activeProfileIndex < 0 ||
        config.activeProfileIndex >= static_cast<int>(config.profiles.size())) {
        return nullptr;
    }
    return &config.profiles[config.activeProfileIndex];
}

static const ThermalScheme& MsiRuntimeScheme(const Config& config) {
    return config.useGeneralThermal ? config.generalThermal : config.msiThermal;
}

static const ThermalScheme& RazerRuntimeScheme(const Config& config,
    const std::wstring& deviceKey) {
    if (config.useGeneralThermal) return config.generalThermal;
    const auto scheme = config.razerThermals.find(deviceKey);
    return scheme != config.razerThermals.end()
        ? scheme->second : config.generalThermal;
}

static RazerDeviceSettings RazerRuntimeSettings(const GlobalConfig& config,
    const std::wstring& deviceKey) {
    const auto settings = config.razerDeviceSettings.find(deviceKey);
    return settings != config.razerDeviceSettings.end()
        ? settings->second : RazerDeviceSettings{};
}

static bool SameRazerDeviceSettings(const RazerDeviceSettings& left,
    const RazerDeviceSettings& right) {
    return left.refreshFPS == right.refreshFPS &&
        left.releaseEffect == right.releaseEffect;
}

static bool SameRazerSettingsMaps(
    const std::map<std::wstring, RazerDeviceSettings>& left,
    const std::map<std::wstring, RazerDeviceSettings>& right) {
    if (left.size() != right.size()) return false;
    for (const auto& [deviceKey, settings] : left) {
        const auto other = right.find(deviceKey);
        if (other == right.end() ||
            !SameRazerDeviceSettings(settings, other->second)) {
            return false;
        }
    }
    return true;
}

static RuntimeConfigChanges CompareRuntimeConfig(const GlobalConfig& before,
    const GlobalConfig& after) {
    RuntimeConfigChanges changes;
    changes.sensorTiming = before.sensorUpdateMS != after.sensorUpdateMS;
    changes.sensorInputs = wcscmp(before.lhmServerUrl, after.lhmServerUrl) != 0;

    const Config* oldProfile = ActiveRuntimeProfile(before);
    const Config* newProfile = ActiveRuntimeProfile(after);
    if (!oldProfile || !newProfile) {
        changes.sensorInputs = true;
        changes.msi = true;
        changes.razer = true;
        return changes;
    }

    if (oldProfile->controlMsi != newProfile->controlMsi) {
        changes.msi = true;
        changes.sensorInputs = true;
    }
    if (oldProfile->controlMsi || newProfile->controlMsi) {
        const ThermalScheme& oldScheme = MsiRuntimeScheme(*oldProfile);
        const ThermalScheme& newScheme = MsiRuntimeScheme(*newProfile);
        changes.msi = changes.msi ||
            wcscmp(oldProfile->targetDevice, newProfile->targetDevice) != 0 ||
            oldProfile->targetLedIndex != newProfile->targetLedIndex ||
            !SameThermalScheme(oldScheme, newScheme) ||
            before.ledRefreshFPS != after.ledRefreshFPS ||
            before.smoothingFactor != after.smoothingFactor ||
            before.msiReleaseEffect != after.msiReleaseEffect ||
            before.msiReleaseStyle != after.msiReleaseStyle;
        changes.sensorInputs = changes.sensorInputs ||
            !SameThermalInput(oldScheme, newScheme);
    }

    const std::set<std::wstring> oldSelected = ParseRazerDeviceIds(
        oldProfile->razerDeviceIds.c_str());
    const std::set<std::wstring> newSelected = ParseRazerDeviceIds(
        newProfile->razerDeviceIds.c_str());
    if (oldProfile->controlRazer != newProfile->controlRazer ||
        ((oldProfile->controlRazer || newProfile->controlRazer) &&
            oldSelected != newSelected)) {
        changes.razer = true;
        changes.sensorInputs = true;
    }
    if (oldProfile->controlRazer || newProfile->controlRazer) {
        changes.razer = changes.razer ||
            before.smoothingFactor != after.smoothingFactor;
        std::set<std::wstring> comparedKeys = oldSelected;
        comparedKeys.insert(newSelected.begin(), newSelected.end());
        if (comparedKeys.empty()) {
            changes.razer = changes.razer ||
                !SameThermalScheme(oldProfile->generalThermal,
                    newProfile->generalThermal) ||
                !SameRazerSettingsMaps(before.razerDeviceSettings,
                    after.razerDeviceSettings);
            changes.sensorInputs = changes.sensorInputs ||
                !SameThermalInput(oldProfile->generalThermal,
                    newProfile->generalThermal);
        }
        for (const auto& deviceKey : comparedKeys) {
            const ThermalScheme& oldScheme = RazerRuntimeScheme(
                *oldProfile, deviceKey);
            const ThermalScheme& newScheme = RazerRuntimeScheme(
                *newProfile, deviceKey);
            changes.razer = changes.razer ||
                !SameThermalScheme(oldScheme, newScheme) ||
                !SameRazerDeviceSettings(
                    RazerRuntimeSettings(before, deviceKey),
                    RazerRuntimeSettings(after, deviceKey));
            changes.sensorInputs = changes.sensorInputs ||
                !SameThermalInput(oldScheme, newScheme);
        }
    }
    return changes;
}

static std::uint64_t StableUtf16Hash(const std::wstring& value,
    std::uint64_t hash = 14695981039346656037ULL) {
    for (const wchar_t codeUnit : value) {
        hash ^= static_cast<std::uint16_t>(codeUnit);
        hash *= 1099511628211ULL;
    }
    return hash;
}

static std::wstring RazerDeviceSettingsSection(const std::wstring& deviceKey) {
    // Stable FNV-1a over UTF-16 code units keeps arbitrary container IDs out of
    // INI section names. DeviceKey is also stored and verified against a hash
    // collision before any values are accepted.
    const std::uint64_t hash = StableUtf16Hash(deviceKey);
    wchar_t section[40] = {};
    swprintf_s(section, L"RazerDevice_%016llX",
        static_cast<unsigned long long>(hash));
    return section;
}

static std::wstring RazerThermalSection(const int profileIndex,
    const std::wstring& deviceKey) {
    std::uint64_t hash = 14695981039346656037ULL;
    hash ^= static_cast<std::uint8_t>(profileIndex);
    hash *= 1099511628211ULL;
    hash = StableUtf16Hash(deviceKey, hash);
    wchar_t section[48] = {};
    swprintf_s(section, L"ProfileThermal_%d_%016llX", profileIndex,
        static_cast<unsigned long long>(hash));
    return section;
}

static ThermalScheme ValidateThermalScheme(ThermalScheme scheme,
    const ThermalScheme& fallback, const char* context) {
    if (!(scheme.tempLow < scheme.tempMed && scheme.tempMed < scheme.tempHigh)) {
        char message[256] = {};
        snprintf(message, sizeof(message),
            "[Config] Invalid thermal thresholds for %s; using migrated defaults.", context);
        Log(message);
        return fallback;
    }
    return scheme;
}

static ThermalScheme ReadThermalScheme(const wchar_t* section,
    const wchar_t* prefix, const ThermalScheme& fallback, const char* context) {
    const std::wstring keyPrefix = prefix ? prefix : L"";
    ThermalScheme scheme = fallback;
    scheme.tempLow = GetPrivateProfileIntW(section,
        (keyPrefix + L"TempLow").c_str(), fallback.tempLow, INI_FILE);
    scheme.tempMed = GetPrivateProfileIntW(section,
        (keyPrefix + L"TempMed").c_str(), fallback.tempMed, INI_FILE);
    scheme.tempHigh = GetPrivateProfileIntW(section,
        (keyPrefix + L"TempHigh").c_str(), fallback.tempHigh, INI_FILE);

    wchar_t fallbackHex[10] = {};
    wchar_t value[10] = {};
    ColorToHex(fallback.colorLow, fallbackHex, 10);
    GetPrivateProfileStringW(section, (keyPrefix + L"ColorLow").c_str(),
        fallbackHex, value, 10, INI_FILE);
    scheme.colorLow = IsValidHex(value) ? HexToColor(value) : fallback.colorLow;
    ColorToHex(fallback.colorMed, fallbackHex, 10);
    GetPrivateProfileStringW(section, (keyPrefix + L"ColorMed").c_str(),
        fallbackHex, value, 10, INI_FILE);
    scheme.colorMed = IsValidHex(value) ? HexToColor(value) : fallback.colorMed;
    ColorToHex(fallback.colorHigh, fallbackHex, 10);
    GetPrivateProfileStringW(section, (keyPrefix + L"ColorHigh").c_str(),
        fallbackHex, value, 10, INI_FILE);
    scheme.colorHigh = IsValidHex(value) ? HexToColor(value) : fallback.colorHigh;
    scheme = ValidateThermalScheme(scheme, fallback, context);

    const int dataSource = GetPrivateProfileIntW(section,
        (keyPrefix + L"DataSource").c_str(),
        static_cast<int>(fallback.dataSource), INI_FILE);
    scheme.dataSource = dataSource == static_cast<int>(
        ThermalDataSource::LibreHardwareMonitor)
        ? ThermalDataSource::LibreHardwareMonitor : fallback.dataSource;
    scheme.sensorId = ReadIniString(section,
        (keyPrefix + L"SensorID").c_str());
    if (scheme.sensorId.empty()) scheme.sensorId = fallback.sensorId;
    return scheme;
}

static ThermalScheme ReadRazerThermalScheme(const int profileIndex,
    const std::wstring& deviceKey, const ThermalScheme& fallback) {
    const std::wstring section = RazerThermalSection(profileIndex, deviceKey);
    if (ReadIniString(section.c_str(), L"DeviceKey") != deviceKey ||
        GetPrivateProfileIntW(section.c_str(), L"ProfileIndex", -1, INI_FILE) != profileIndex) {
        return fallback;
    }
    return ReadThermalScheme(section.c_str(), L"", fallback, "Razer device");
}

static void LoadSavedRazerThermalSchemesLocked() {
    for (const std::wstring& section : ReadIniSectionNames()) {
        if (!section.starts_with(L"ProfileThermal_")) continue;
        const int profileIndex = GetPrivateProfileIntW(section.c_str(),
            L"ProfileIndex", -1, INI_FILE);
        if (profileIndex < 0 ||
            profileIndex >= static_cast<int>(g_Global.profiles.size())) {
            continue;
        }
        const std::wstring deviceKey = ReadIniString(section.c_str(), L"DeviceKey");
        if (deviceKey.empty() || RazerThermalSection(profileIndex, deviceKey) != section) {
            Log("[Config] Ignoring invalid or colliding saved Razer thermal section.");
            continue;
        }
        Config& profile = g_Global.profiles[profileIndex];
        if (!profile.razerThermals.contains(deviceKey)) {
            profile.razerThermals.emplace(deviceKey, ReadThermalScheme(
                section.c_str(), L"", profile.generalThermal, "Razer device"));
        }
    }
}

static void WriteThermalScheme(const wchar_t* section, const wchar_t* prefix,
    const ThermalScheme& scheme) {
    const std::wstring keyPrefix = prefix ? prefix : L"";
    WritePrivateProfileStringW(section, (keyPrefix + L"DataSource").c_str(),
        std::to_wstring(static_cast<int>(scheme.dataSource)).c_str(), INI_FILE);
    WritePrivateProfileStringW(section, (keyPrefix + L"SensorID").c_str(),
        scheme.sensorId.c_str(), INI_FILE);
    WritePrivateProfileStringW(section, (keyPrefix + L"TempLow").c_str(),
        std::to_wstring(scheme.tempLow).c_str(), INI_FILE);
    WritePrivateProfileStringW(section, (keyPrefix + L"TempMed").c_str(),
        std::to_wstring(scheme.tempMed).c_str(), INI_FILE);
    WritePrivateProfileStringW(section, (keyPrefix + L"TempHigh").c_str(),
        std::to_wstring(scheme.tempHigh).c_str(), INI_FILE);
    wchar_t value[10] = {};
    ColorToHex(scheme.colorLow, value, 10);
    WritePrivateProfileStringW(section, (keyPrefix + L"ColorLow").c_str(), value, INI_FILE);
    ColorToHex(scheme.colorMed, value, 10);
    WritePrivateProfileStringW(section, (keyPrefix + L"ColorMed").c_str(), value, INI_FILE);
    ColorToHex(scheme.colorHigh, value, 10);
    WritePrivateProfileStringW(section, (keyPrefix + L"ColorHigh").c_str(), value, INI_FILE);
}

static ThermalScheme& EnsureRazerThermalSchemeLocked(Config& profile,
    const int profileIndex, const std::wstring& deviceKey) {
    const auto [it, inserted] = profile.razerThermals.try_emplace(deviceKey,
        profile.generalThermal);
    if (inserted) {
        it->second = ReadRazerThermalScheme(profileIndex, deviceKey,
            profile.generalThermal);
    }
    return it->second;
}

static RazerDeviceSettings ReadRazerDeviceSettings(const std::wstring& deviceKey) {
    RazerDeviceSettings settings;
    const std::wstring section = RazerDeviceSettingsSection(deviceKey);
    if (ReadIniString(section.c_str(), L"DeviceKey") != deviceKey) return settings;

    const int refreshFPS = GetPrivateProfileIntW(section.c_str(), L"RefreshFPS",
        DEF_RAZER_REFRESH_FPS, INI_FILE);
    if (refreshFPS == 15 || refreshFPS == 20 || refreshFPS == 25) {
        settings.refreshFPS = refreshFPS;
    }
    const int releaseEffect = GetPrivateProfileIntW(section.c_str(), L"ReleaseEffect",
        static_cast<int>(DEF_RAZER_RELEASE_EFFECT), INI_FILE);
    settings.releaseEffect = releaseEffect == static_cast<int>(ReleaseEffect::Animated)
        ? ReleaseEffect::Animated : ReleaseEffect::Off;
    return settings;
}

static bool EnsureRazerDeviceSettings(
    const std::vector<RazerOrnataController::DetectedDevice>& devices) {
    bool added = false;
    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
    for (const auto& device : devices) {
        if (!device.controllable || device.deviceKey.empty() ||
            g_Global.razerDeviceSettings.contains(device.deviceKey)) {
            continue;
        }
        g_Global.razerDeviceSettings.emplace(device.deviceKey,
            ReadRazerDeviceSettings(device.deviceKey));
        added = true;
    }
    return added;
}

// Persists only the profile collection and its active index. Settings uses
// this narrower path for immediate add/delete operations so unrelated edits in
// the still-open dialog remain cancellable.
static void SaveProfiles(const GlobalConfig& config) {
    std::set<std::wstring> liveThermalSections;
    for (int i = 0; i < static_cast<int>(config.profiles.size()); ++i) {
        std::wstring section = L"Settings";
        if (i > 0) section += L"_" + std::to_wstring(i);

        const Config& p = config.profiles[i];
        WritePrivateProfileStringW(section.c_str(), L"Label", p.label, INI_FILE);
        WritePrivateProfileStringW(section.c_str(), L"TargetDevice", p.targetDevice, INI_FILE);
        WritePrivateProfileStringW(section.c_str(), L"TargetLedIndex",
            std::to_wstring(p.targetLedIndex).c_str(), INI_FILE);
        WritePrivateProfileStringW(section.c_str(), L"ControlMSI", p.controlMsi ? L"1" : L"0", INI_FILE);
        WritePrivateProfileStringW(section.c_str(), L"ControlRazer", p.controlRazer ? L"1" : L"0", INI_FILE);
        WritePrivateProfileStringW(section.c_str(), L"UseGeneralThermal",
            p.useGeneralThermal ? L"1" : L"0", INI_FILE);
        WritePrivateProfileStringW(section.c_str(), L"RazerDeviceIds", p.razerDeviceIds.c_str(), INI_FILE);
        WritePrivateProfileStringW(section.c_str(), L"ThermalSchemesVersion", L"2", INI_FILE);
        WriteThermalScheme(section.c_str(), L"Msi", p.msiThermal);
        WriteThermalScheme(section.c_str(), L"", p.generalThermal);

        for (const auto& [deviceKey, scheme] : p.razerThermals) {
            const std::wstring thermalSection = RazerThermalSection(i, deviceKey);
            liveThermalSections.insert(thermalSection);
            WritePrivateProfileStringW(thermalSection.c_str(), L"ProfileIndex",
                std::to_wstring(i).c_str(), INI_FILE);
            WritePrivateProfileStringW(thermalSection.c_str(), L"DeviceKey",
                deviceKey.c_str(), INI_FILE);
            WriteThermalScheme(thermalSection.c_str(), L"", scheme);
        }

        // Keep the legacy profile key synchronized for backward compatibility.
        WritePrivateProfileStringW(section.c_str(), L"WebServerUrl",
            config.lhmServerUrl, INI_FILE);
    }

    CleanupObsoleteProfileSections(static_cast<int>(config.profiles.size()),
        liveThermalSections);

    // Publish the new collection shape last. If the process is interrupted
    // mid-write, startup will not expose a newly added slot before its complete
    // section exists.
    WritePrivateProfileStringW(L"Global", L"ActiveProfile",
        std::to_wstring(config.activeProfileIndex).c_str(), INI_FILE);
    WritePrivateProfileStringW(L"Global", L"ProfileCount",
        std::to_wstring(config.profiles.size()).c_str(), INI_FILE);
}

static void SaveHotkeys(const AppHotkeys& hotkeys, const int profileCount) {
    WritePrivateProfileStringW(L"Hotkeys", L"Version",
        std::to_wstring(HOTKEY_SETTINGS_VERSION).c_str(), INI_FILE);
    WritePrivateProfileStringW(L"Hotkeys", L"Toggle",
        std::to_wstring(hotkeys.toggleLEDs).c_str(), INI_FILE);

    const int savedProfiles = (std::clamp)(profileCount, 0, MAX_PROFILE_COUNT);
    for (int i = 0; i < savedProfiles; ++i) {
        wchar_t key[32] = {};
        swprintf_s(key, L"Profile%d", i + 1);
        const WORD value = i < static_cast<int>(hotkeys.profiles.size())
            ? hotkeys.profiles[i]
            : 0;
        WritePrivateProfileStringW(L"Hotkeys", key,
            std::to_wstring(value).c_str(), INI_FILE);
    }
    // Profile deletion reindexes shortcuts immediately. Remove keys beyond the
    // live profile count so a later addition cannot inherit a deleted binding.
    for (int i = savedProfiles; i < MAX_PROFILE_COUNT; ++i) {
        wchar_t key[32] = {};
        swprintf_s(key, L"Profile%d", i + 1);
        WritePrivateProfileStringW(L"Hotkeys", key, nullptr, INI_FILE);
    }
}

static void SaveSettings() {
    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);

    SaveProfiles(g_Global);
    WritePrivateProfileStringW(L"Global", L"CheckForUpdates", g_Global.checkForUpdates ? L"1" : L"0", INI_FILE);
    WritePrivateProfileStringW(L"Global", L"Notifications", g_NotificationsEnabled ? L"1" : L"0", INI_FILE);
    WritePrivateProfileStringW(L"Global", L"Language", std::to_wstring(g_Language.load()).c_str(), INI_FILE);
    WritePrivateProfileStringW(L"Global", L"LibreHardwareMonitorUrl", g_Global.lhmServerUrl, INI_FILE);

    // Advanced settings are now global (shared by all profiles)
    WritePrivateProfileStringW(L"Global", L"SensorUpdateMS", std::to_wstring(g_Global.sensorUpdateMS).c_str(), INI_FILE);
    WritePrivateProfileStringW(L"Global", L"LedRefreshFPS", std::to_wstring(g_Global.ledRefreshFPS).c_str(), INI_FILE);
    WritePrivateProfileStringW(L"Global", L"MsiReleaseEffect",
        std::to_wstring(static_cast<int>(g_Global.msiReleaseEffect)).c_str(), INI_FILE);
    WritePrivateProfileStringW(L"Global", L"MsiReleaseStyle",
        g_Global.msiReleaseStyle.c_str(), INI_FILE);
    WritePrivateProfileStringW(L"Global", L"RazerSettingsVersion", L"2", INI_FILE);
    WritePrivateProfileStringW(L"Global", L"RazerRefreshFPS", nullptr, INI_FILE);
    WritePrivateProfileStringW(L"Global", L"RazerReleaseEffect", nullptr, INI_FILE);
    // Remove obsolete safety-gate state left by pre-inventory builds.
    WritePrivateProfileStringW(L"Global", L"RazerStaticTestPassed", nullptr, INI_FILE);
    WritePrivateProfileStringW(L"Global", L"RazerWriteConsent", nullptr, INI_FILE);
    {
        wchar_t sfBuf[32]; swprintf_s(sfBuf, L"%.3f", g_Global.smoothingFactor);
        WritePrivateProfileStringW(L"Global", L"SmoothingFactor", sfBuf, INI_FILE);
    }

    for (const auto& [deviceKey, settings] : g_Global.razerDeviceSettings) {
        const std::wstring section = RazerDeviceSettingsSection(deviceKey);
        WritePrivateProfileStringW(section.c_str(), L"DeviceKey", deviceKey.c_str(), INI_FILE);
        WritePrivateProfileStringW(section.c_str(), L"RefreshFPS",
            std::to_wstring(settings.refreshFPS).c_str(), INI_FILE);
        WritePrivateProfileStringW(section.c_str(), L"ReleaseEffect",
            std::to_wstring(static_cast<int>(settings.releaseEffect)).c_str(), INI_FILE);
    }

    SaveHotkeys(g_Global.hotkeys, static_cast<int>(g_Global.profiles.size()));
}

/**
 * Helper: Recursively find the first available temperature sensor ID
 */
static std::string FindFirstTemperatureSensorRecursive(const json& jNode) {
    if (jNode.is_object()) {
        // 1. Check if current node is a Temperature sensor
        if (jNode.contains("Type") && jNode["Type"] == "Temperature") {
            if (jNode.contains("SensorId") && jNode["SensorId"].is_string()) {
                return jNode["SensorId"].get<std::string>();
            }
        }

        // 2. Check Children (LHM structure is hierarchical)
        if (jNode.contains("Children") && jNode["Children"].is_array()) {
            for (const auto& child : jNode["Children"]) {
                std::string foundId = FindFirstTemperatureSensorRecursive(child);
                if (!foundId.empty()) return foundId; // Found one! Bubble it up.
            }
        }
    }
    else if (jNode.is_array()) {
        // 3. Check array elements (Root is often an array or object wrapping arrays)
        for (const auto& element : jNode) {
            std::string foundId = FindFirstTemperatureSensorRecursive(element);
            if (!foundId.empty()) return foundId;
        }
    }

    return ""; // Not found in this branch
}

static bool AutoSelectFirstSensor() {
    wchar_t localURL[256];
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        memcpy(localURL, g_cfg.webServerUrl, sizeof(g_cfg.webServerUrl));
    }

    // 1. Fetch JSON
    std::string jsonStr = FetchLHMJson(localURL, HTTP_FAST_TIMEOUT);
    if (jsonStr.empty()) return false;

    try {
        // 2. Parse JSON safely
        auto j = json::parse(jsonStr);

        // 3. Find ID using the recursive helper
        std::string foundId = FindFirstTemperatureSensorRecursive(j);

        if (!foundId.empty()) {
            // 4. Convert std::string (UTF-8) to wchar_t (Windows Unicode)
            int len = MultiByteToWideChar(CP_UTF8, 0, foundId.c_str(), -1, NULL, 0);
            if (len > 0) {
                std::vector<wchar_t> wId(len);
                MultiByteToWideChar(CP_UTF8, 0, foundId.c_str(), -1, &wId[0], len);

                // 5. Apply to empty schemes. Existing profiles keep their
                // selected sensor; fresh independent schemes inherit the
                // same safe first sensor until the user customizes them.
                {
                    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                    bool updated = false;
                    for (Config& profile : g_Global.profiles) {
                        if (profile.generalThermal.sensorId.empty()) {
                            profile.generalThermal.sensorId = &wId[0];
                            updated = true;
                        }
                        if (profile.msiThermal.sensorId.empty()) {
                            profile.msiThermal.sensorId = &wId[0];
                            updated = true;
                        }
                        for (auto& entry : profile.razerThermals) {
                            ThermalScheme& scheme = entry.second;
                            if (scheme.sensorId.empty()) {
                                scheme.sensorId = &wId[0];
                                updated = true;
                            }
                        }
                    }
                    if (updated) {
                        Log("[MysticFight] Auto-assigned sensor via JSON parsing.");
                        return true;
                    }
                }
            }
        }
    }
    catch (const json::parse_error& e) {
        char buf[256];
        snprintf(buf, sizeof(buf), "[AutoSelect] JSON Parse Error: %s", e.what());
        Log(buf);
    }
    catch (...) {
        Log("[AutoSelect] Unknown error searching for sensor.");
    }

    return false;
}

static void LoadSettings() {
    bool needAutoSelect;
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);

        int profileCount = GetPrivateProfileIntW(L"Global", L"ProfileCount",
            DEFAULT_PROFILE_COUNT, INI_FILE);
        if (profileCount < 1) {
            Log("[Config] Invalid ProfileCount; using factory default.");
            profileCount = DEFAULT_PROFILE_COUNT;
        }
        else if (profileCount > MAX_PROFILE_COUNT) {
            Log("[Config] ProfileCount exceeds the supported maximum; clamping it.");
            profileCount = MAX_PROFILE_COUNT;
        }
        g_Global.profiles.assign(static_cast<std::size_t>(profileCount), Config{});

        g_Global.activeProfileIndex = GetPrivateProfileIntW(L"Global", L"ActiveProfile", 0, INI_FILE);
    if (g_Global.activeProfileIndex < 0 ||
        g_Global.activeProfileIndex >= static_cast<int>(g_Global.profiles.size())) {
        g_Global.activeProfileIndex = 0;
    }

    g_NotificationsEnabled = GetPrivateProfileIntW(L"Global", L"Notifications", 1, INI_FILE) != 0;
    g_Global.checkForUpdates = GetPrivateProfileIntW(L"Global", L"CheckForUpdates", 1, INI_FILE) != 0;

    int lang = GetPrivateProfileIntW(L"Global", L"Language", DEF_LANGUAGE, INI_FILE);
    if (lang < 0 || lang >= LANG_COUNT) lang = DEF_LANGUAGE;
    g_Language = lang;

    // Migrate the active profile's legacy URL when the new global key is absent.
    std::wstring legacySection = L"Settings";
    if (g_Global.activeProfileIndex > 0) legacySection += L"_" + std::to_wstring(g_Global.activeProfileIndex);
    wchar_t legacyServerUrl[256];
    GetPrivateProfileStringW(legacySection.c_str(), L"WebServerUrl", DEF_SERVER_URL,
        legacyServerUrl, 256, INI_FILE);
    if (legacyServerUrl[0] == L'\0') wcscpy_s(legacyServerUrl, DEF_SERVER_URL);
    GetPrivateProfileStringW(L"Global", L"LibreHardwareMonitorUrl", legacyServerUrl,
        g_Global.lhmServerUrl, 256, INI_FILE);
    if (g_Global.lhmServerUrl[0] == L'\0') wcscpy_s(g_Global.lhmServerUrl, DEF_SERVER_URL);

    // Advanced settings are now global. For backward compatibility, fall back to
    // the old per-profile values (profile 0) when the global keys are absent.
    g_Global.sensorUpdateMS = GetPrivateProfileIntW(L"Global", L"SensorUpdateMS",
        GetPrivateProfileIntW(L"Settings", L"SensorUpdateMS", DEF_SENSOR_UPDATE_MS, INI_FILE), INI_FILE);
    g_Global.ledRefreshFPS = GetPrivateProfileIntW(L"Global", L"LedRefreshFPS",
        GetPrivateProfileIntW(L"Settings", L"LedRefreshFPS", DEF_LED_REFRESH_FPS, INI_FILE), INI_FILE);
    const int msiReleaseEffect = GetPrivateProfileIntW(L"Global", L"MsiReleaseEffect",
        static_cast<int>(DEF_MSI_RELEASE_EFFECT), INI_FILE);
    g_Global.msiReleaseEffect = msiReleaseEffect == static_cast<int>(ReleaseEffect::Animated)
        ? ReleaseEffect::Animated : ReleaseEffect::Off;
    g_Global.msiReleaseStyle = ReadIniString(L"Global", L"MsiReleaseStyle");
    if (g_Global.msiReleaseStyle.size() >= 128) {
        Log("[Config] Invalid MsiReleaseStyle; using automatic selection.");
        g_Global.msiReleaseStyle.clear();
    }
    {
        wchar_t sfOld[32]; GetPrivateProfileStringW(L"Settings", L"SmoothingFactor", L"", sfOld, 32, INI_FILE);
        float defSmooth = (wcslen(sfOld) > 0) ? (float)_wtof(sfOld) : DEF_SMOOTHING_FACTOR;
        wchar_t defStr[32]; swprintf_s(defStr, L"%.3f", defSmooth);
        wchar_t sfBuf[32]; GetPrivateProfileStringW(L"Global", L"SmoothingFactor", defStr, sfBuf, 32, INI_FILE);
        g_Global.smoothingFactor = (float)_wtof(sfBuf);
    }

    // Treat the INI file as untrusted input. These values are later used in
    // timing divisions and interpolation, so invalid manual edits must not
    // stall or destabilize the engine.
    if (g_Global.sensorUpdateMS != 250 && g_Global.sensorUpdateMS != 500 &&
        g_Global.sensorUpdateMS != 1000) {
        Log("[Config] Invalid SensorUpdateMS; using factory default.");
        g_Global.sensorUpdateMS = DEF_SENSOR_UPDATE_MS;
    }
    if (g_Global.ledRefreshFPS != 15 && g_Global.ledRefreshFPS != 20 &&
        g_Global.ledRefreshFPS != 25) {
        Log("[Config] Invalid LedRefreshFPS; using factory default.");
        g_Global.ledRefreshFPS = DEF_LED_REFRESH_FPS;
    }
    if (!(g_Global.smoothingFactor > 0.0f && g_Global.smoothingFactor <= 1.0f)) {
        Log("[Config] Invalid SmoothingFactor; using factory default.");
        g_Global.smoothingFactor = DEF_SMOOTHING_FACTOR;
    }

    for (int i = 0; i < static_cast<int>(g_Global.profiles.size()); i++) {
        std::wstring section = L"Settings";
        if (i > 0) section += L"_" + std::to_wstring(i);
        Config& p = g_Global.profiles[i];

        const ThermalScheme factoryScheme;
        p.generalThermal = ReadThermalScheme(section.c_str(), L"",
            factoryScheme, "legacy profile");
        p.msiThermal = ReadThermalScheme(section.c_str(), L"Msi",
            p.generalThermal, "MSI controller");

        GetPrivateProfileStringW(section.c_str(), L"TargetDevice", DEF_DEVICE_TYPE, p.targetDevice, 256, INI_FILE);
        if (p.targetDevice[0] == L'\0') wcscpy_s(p.targetDevice, DEF_DEVICE_TYPE);
        p.targetLedIndex = GetPrivateProfileIntW(section.c_str(), L"TargetLedIndex", 0, INI_FILE);
        if (p.targetLedIndex < 0) p.targetLedIndex = 0;
        // Existing explicit Razer selections are migrated when the profile UI
        // is next saved. New profiles always start with no selected device.
        p.controlMsi = GetPrivateProfileIntW(section.c_str(), L"ControlMSI", 1, INI_FILE) != 0;
        p.controlRazer = GetPrivateProfileIntW(section.c_str(), L"ControlRazer", 0, INI_FILE) != 0;
        p.useGeneralThermal = GetPrivateProfileIntW(section.c_str(),
            L"UseGeneralThermal", 1, INI_FILE) != 0;
        p.razerDeviceIds = ReadIniString(section.c_str(), L"RazerDeviceIds");
        p.razerThermals.clear();
        for (const auto& deviceKey : ParseRazerDeviceIds(p.razerDeviceIds.c_str())) {
            p.razerThermals.emplace(deviceKey,
                ReadRazerThermalScheme(i, deviceKey, p.generalThermal));
        }

        wcscpy_s(p.webServerUrl, g_Global.lhmServerUrl);

        wchar_t defLabel[64]; swprintf_s(defLabel, T(STR_DEFAULT_PROFILE), i + 1);
        GetPrivateProfileStringW(section.c_str(), L"Label", defLabel, p.label, 64, INI_FILE);

        // A stored label that equals a factory default in ANY supported language
        // is treated as "unnamed": re-localize it to the active language. This
        // migrates old configs that persisted the English "Profile N" default and
        // keeps unnamed profiles in sync when the UI language changes.
        for (int l = 0; l < LANG_COUNT; l++) {
            wchar_t langDef[64]; swprintf_s(langDef, TR[l][STR_DEFAULT_PROFILE], i + 1);
            if (wcscmp(p.label, langDef) == 0) { wcscpy_s(p.label, defLabel); break; }
        }
    }

        // Preserve schemes for currently unselected Razer devices. Their tabs
        // disappear when deselected, but selecting the same physical device
        // again must restore its previous thresholds, sensor and colours.
        LoadSavedRazerThermalSchemesLocked();

        needAutoSelect = g_cfg.generalThermal.sensorId.empty();

        // Every shortcut is opt-in. Existing Profile1..ProfileN values migrate
        // unchanged; absent entries and newly created profiles remain blank.
        g_Global.hotkeys.toggleLEDs = static_cast<WORD>(
            GetPrivateProfileIntW(L"Hotkeys", L"Toggle", 0, INI_FILE));
        g_Global.hotkeys.profiles.assign(g_Global.profiles.size(), 0);
        for (int i = 0; i < static_cast<int>(g_Global.profiles.size()); ++i) {
            wchar_t key[32] = {};
            swprintf_s(key, L"Profile%d", i + 1);
            g_Global.hotkeys.profiles[i] = static_cast<WORD>(
                GetPrivateProfileIntW(L"Hotkeys", key, 0, INI_FILE));
        }
        // v3.12 and earlier wrote built-in Ctrl+Alt+Shift defaults to disk.
        // Migrate only those exact legacy values to the new opt-in blank state;
        // any shortcut the user customized remains untouched.
        const int hotkeyVersion = GetPrivateProfileIntW(
            L"Hotkeys", L"Version", 0, INI_FILE);
        if (hotkeyVersion < HOTKEY_SETTINGS_VERSION) {
            const BYTE legacyModifiers = HOTKEYF_CONTROL |
                HOTKEYF_SHIFT | HOTKEYF_ALT;
            if (g_Global.hotkeys.toggleLEDs ==
                MAKEWORD(0x4C, legacyModifiers)) {
                g_Global.hotkeys.toggleLEDs = 0;
            }
            const int legacyProfiles = (std::min)(5,
                static_cast<int>(g_Global.hotkeys.profiles.size()));
            for (int i = 0; i < legacyProfiles; ++i) {
                if (g_Global.hotkeys.profiles[i] ==
                    MAKEWORD('1' + i, legacyModifiers)) {
                    g_Global.hotkeys.profiles[i] = 0;
                }
            }
        }
    }

    // HTTP must NOT run while g_cfgMutex is held (it would block the sensor thread).
    if (needAutoSelect) { AutoSelectFirstSensor(); SaveSettings(); }
}


// ============================================================================
// TASK SCHEDULER HELPERS (Startup Management)
// ============================================================================

static HRESULT ControlScheduledTask(const wchar_t* taskName, bool start) {
    try {
        ITaskServicePtr pService;
        HRESULT hr = pService.CreateInstance(__uuidof(TaskScheduler), NULL, CLSCTX_INPROC_SERVER);
        if (FAILED(hr)) return hr;

        pService->Connect(_variant_t(), _variant_t(), _variant_t(), _variant_t());

        ITaskFolderPtr pRootFolder;
        pService->GetFolder(_bstr_t(L"\\"), &pRootFolder);

        IRegisteredTaskPtr pTask;
        hr = pRootFolder->GetTask(_bstr_t(taskName), &pTask);
        if (FAILED(hr)) return hr;

        if (start) {
            IRunningTaskPtr pRunningTask;
            return pTask->Run(_variant_t(), &pRunningTask);
        }
        else {
            return pTask->Stop(0);
        }
    }
    catch (const _com_error& e) {
        return e.Error();
    }
}

static bool ValidStartupTaskExists() {
    wchar_t szCurrentPath[MAX_PATH];
    if (GetModuleFileNameW(NULL, szCurrentPath, MAX_PATH) == 0) return false;

    try {
        ITaskServicePtr pService;
        if (FAILED(pService.CreateInstance(__uuidof(TaskScheduler), NULL, CLSCTX_INPROC_SERVER))) return false;

        pService->Connect(_variant_t(), _variant_t(), _variant_t(), _variant_t());
        ITaskFolderPtr pRootFolder;
        pService->GetFolder(_bstr_t(L"\\"), &pRootFolder);

        IRegisteredTaskPtr pRegisteredTask;
        if (FAILED(pRootFolder->GetTask(_bstr_t(TASK_NAME), &pRegisteredTask))) return false;

        ITaskDefinitionPtr pDefinition;
        pRegisteredTask->get_Definition(&pDefinition);
        IActionCollectionPtr pActions;
        pDefinition->get_Actions(&pActions);

        IActionPtr pAction;
        if (FAILED(pActions->get_Item(1, &pAction))) return false;

        IExecActionPtr pExecAction = pAction;
        if (pExecAction == nullptr) return false;

        BSTR bstrPath = NULL;
        if (SUCCEEDED(pExecAction->get_Path(&bstrPath))) {
            _bstr_t pathWrapper(bstrPath, false);
            return (_wcsicmp(szCurrentPath, (const wchar_t*)pathWrapper) == 0);
        }
    }
    catch (...) {
        return false;
    }
    return false;
}

/**
 * Creates or removes a Task Scheduler entry with Highest Privileges
 */
static void SetStartupTask(bool run) {
    wchar_t szPath[MAX_PATH];
    DWORD pathLength = GetModuleFileNameW(NULL, szPath, MAX_PATH);
    if (pathLength == 0 || pathLength >= MAX_PATH) return;
    szPath[pathLength] = L'\0';
    if (run && ValidStartupTaskExists()) return;

    std::wstring workingDirectory(szPath, pathLength);
    size_t lastSlash = workingDirectory.find_last_of(L'\\');
    if (lastSlash != std::wstring::npos) workingDirectory.resize(lastSlash);

    try {
        ITaskServicePtr pService;
        if (FAILED(pService.CreateInstance(__uuidof(TaskScheduler), NULL, CLSCTX_INPROC_SERVER))) return;

        pService->Connect(_variant_t(), _variant_t(), _variant_t(), _variant_t());
        ITaskFolderPtr pRootFolder;
        pService->GetFolder(_bstr_t(L"\\"), &pRootFolder);

        pRootFolder->DeleteTask(_bstr_t(TASK_NAME), 0);
        if (!run) return;

        ITaskDefinitionPtr pTask;
        pService->NewTask(0, &pTask);

        IPrincipalPtr pPrincipal;
        if (SUCCEEDED(pTask->get_Principal(&pPrincipal)) && pPrincipal != nullptr) {
            pPrincipal->put_RunLevel(TASK_RUNLEVEL_HIGHEST);
            pPrincipal->put_LogonType(TASK_LOGON_INTERACTIVE_TOKEN);
        }

        ITaskSettingsPtr pSettings;
        if (SUCCEEDED(pTask->get_Settings(&pSettings)) && pSettings != nullptr) {
            pSettings->put_StartWhenAvailable(VARIANT_TRUE);
            pSettings->put_ExecutionTimeLimit(_bstr_t(L"PT0S"));
            pSettings->put_AllowHardTerminate(VARIANT_TRUE);
        }

        ITriggerCollectionPtr pTriggers;
        pTask->get_Triggers(&pTriggers);
        ITriggerPtr pTrigger;
        pTriggers->Create(TASK_TRIGGER_LOGON, &pTrigger);

        ILogonTriggerPtr pLogonTrigger = pTrigger;
        if (pLogonTrigger != nullptr) {
            pLogonTrigger->put_Delay(_bstr_t(L"PT30S"));
        }

        IActionCollectionPtr pActions;
        pTask->get_Actions(&pActions);
        IActionPtr pAction;
        pActions->Create(TASK_ACTION_EXEC, &pAction);

        IExecActionPtr pExecAction = pAction;
        if (pExecAction != nullptr) {
            pExecAction->put_Path(_bstr_t(szPath));
            pExecAction->put_WorkingDirectory(_bstr_t(workingDirectory.c_str()));
        }

        IRegisteredTaskPtr pRegisteredTask;
        pRootFolder->RegisterTaskDefinition(
            _bstr_t(TASK_NAME), pTask, TASK_CREATE_OR_UPDATE, _variant_t(),
            _variant_t(), TASK_LOGON_INTERACTIVE_TOKEN, _variant_t(L""),
            &pRegisteredTask);

        Log("[MysticFight] Startup task created.");
    }
    catch (...) {
        Log("[MysticFight] Failed to create startup task.");
    }
}


// ============================================================================
// UI DATA POPULATION HELPERS (Modernized)
// ============================================================================

/**
 * Recursive JSON Collector for UI - Now with Parent Naming context
 * format: "Hardware Name > Sensor Name"
 */
static void CollectSensorsRecursive(const json& jNode, std::vector<std::pair<std::string, std::string>>& sensors, std::string parentName = "") {
    if (jNode.is_object()) {
        std::string currentName = jNode.contains("Text") ? jNode["Text"].get<std::string>() : "";
        bool isTemp = false;

        // Detect if it's a temperature sensor by Icon or Type
        if (jNode.contains("ImageURL") && jNode["ImageURL"].get<std::string>() == "images_icon/temperature.png") isTemp = true;
        if (jNode.contains("Type") && jNode["Type"] == "Temperature") isTemp = true;

        // If it's a temperature sensor, we store the full path name and the SensorId
        if (isTemp && !currentName.empty() && jNode.contains("SensorId")) {
            std::string fullName = parentName.empty() ? currentName : parentName + " > " + currentName;
            std::string path = jNode["SensorId"].get<std::string>();
            sensors.push_back({ fullName, path });
        }

        // Recursion for children
        if (jNode.contains("Children") && jNode["Children"].is_array()) {
            // We pass the current node name as the parent for the next level, 
            // but only if it's "meaningful" hardware (has a HardwareId or is a root device)
            std::string nextParent = parentName;
            if (jNode.contains("HardwareId") || parentName.empty()) {
                nextParent = currentName;
            }

            for (const auto& child : jNode["Children"]) {
                CollectSensorsRecursive(child, sensors, nextParent);
            }
        }
    }
    else if (jNode.is_array()) {
        for (const auto& element : jNode) {
            CollectSensorsRecursive(element, sensors, parentName);
        }
    }
}

struct SensorUiEntry {
    std::wstring label;
    std::wstring id;
};
std::vector<SensorUiEntry> g_sensorUiCatalog;
std::wstring g_sensorUiCatalogUrl;
bool g_sensorUiCatalogValid = false;

static std::wstring Utf8ToWide(const std::string& value) {
    if (value.empty()) return {};
    const int size = MultiByteToWideChar(CP_UTF8, 0, value.c_str(),
        static_cast<int>(value.size()), nullptr, 0);
    if (size <= 0) return {};
    std::wstring result(static_cast<size_t>(size), L'\0');
    MultiByteToWideChar(CP_UTF8, 0, value.c_str(), static_cast<int>(value.size()),
        result.data(), size);
    return result;
}

static void PopulateSensorList(HWND hDlg, const wchar_t* webServerUrl, const wchar_t* currentTargetID) {
    HWND hCombo = GetDlgItem(hDlg, IDC_SENSOR_ID);
    ClearComboHeapData(hCombo);

    const std::wstring requestedUrl = webServerUrl ? webServerUrl : L"";
    if (!g_sensorUiCatalogValid || g_sensorUiCatalogUrl != requestedUrl) {
        g_sensorUiCatalog.clear();
        g_sensorUiCatalogUrl = requestedUrl;
        const std::string jsonStr = FetchLHMJson(webServerUrl, (int)HTTP_FAST_TIMEOUT);
        if (!jsonStr.empty()) {
            try {
                const auto root = json::parse(jsonStr);
                std::vector<std::pair<std::string, std::string>> sensors;
                CollectSensorsRecursive(root, sensors);
                for (const auto& [label, id] : sensors) {
                    SensorUiEntry entry{ Utf8ToWide(label), Utf8ToWide(id) };
                    if (!entry.label.empty() && !entry.id.empty()) {
                        g_sensorUiCatalog.push_back(std::move(entry));
                    }
                }
                g_sensorUiCatalogValid = true;
            }
            catch (const std::exception&) {
                Log("[UI Error] Error parsing JSON for sensor list");
            }
        }
    }

    if (!g_sensorUiCatalogValid) {
        SendMessageW(hCombo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(T(STR_LHM_NOT_FOUND)));
        EnableWindow(hCombo, FALSE);
        return;
    }

    bool idSelected = false;
    for (const auto& sensor : g_sensorUiCatalog) {
        wchar_t* safeId = HeapDupString(sensor.id.c_str());
        const int index = static_cast<int>(SendMessageW(hCombo, CB_ADDSTRING, 0,
            reinterpret_cast<LPARAM>(sensor.label.c_str())));
        if (index != CB_ERR) {
            SendMessageW(hCombo, CB_SETITEMDATA, index,
                reinterpret_cast<LPARAM>(safeId));
            if (currentTargetID && sensor.id == currentTargetID) {
                SendMessageW(hCombo, CB_SETCURSEL, index, 0);
                idSelected = true;
            }
        }
        else if (safeId) {
            HeapFree(GetProcessHeap(), 0, safeId);
        }
    }

    if (!idSelected && currentTargetID && currentTargetID[0]) {
        std::wstring unavailable = T(STR_SENSOR_UNAVAILABLE);
        unavailable += L": ";
        unavailable += currentTargetID;
        wchar_t* safeId = HeapDupString(currentTargetID);
        const int index = static_cast<int>(SendMessageW(hCombo, CB_ADDSTRING, 0,
            reinterpret_cast<LPARAM>(unavailable.c_str())));
        if (index != CB_ERR) {
            SendMessageW(hCombo, CB_SETITEMDATA, index,
                reinterpret_cast<LPARAM>(safeId));
            SendMessageW(hCombo, CB_SETCURSEL, index, 0);
            idSelected = true;
        }
        else if (safeId) {
            HeapFree(GetProcessHeap(), 0, safeId);
        }
    }

    LRESULT count = SendMessageW(hCombo, CB_GETCOUNT, 0, 0);
    if (!idSelected && count > 0) SendMessageW(hCombo, CB_SETCURSEL, 0, 0);
    EnableWindow(hCombo, count > 1);
    if (count == 0) {
        SendMessageW(hCombo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(T(STR_LHM_NOT_FOUND)));
        EnableWindow(hCombo, FALSE);
    }
}

// Forward declarations for UI synchronization
static void PopulateAreaList(HWND hDlg, const wchar_t* deviceType, int targetLedIndex);
static void PopulateMsiReleaseCombo(HWND hDlg);

struct RazerUiDevice {
    RazerOrnataController::DetectedDevice device;
};
std::vector<RazerUiDevice> g_razerUiDevices;
bool g_razerListUpdating = false;
std::wstring g_advancedRazerDeviceKey;

enum class ThermalUiTargetKind { General, Msi, Razer };
struct ThermalUiTarget {
    ThermalUiTargetKind kind = ThermalUiTargetKind::General;
    std::wstring deviceKey;
    std::wstring label;
};
std::vector<ThermalUiTarget> g_thermalUiTargets;
int g_thermalUiProfileIndex = -1;
bool g_thermalTabsUpdating = false;

static void LoadRazerSelectionsToUI(HWND hDlg, const Config& profile) {
    HWND list = GetDlgItem(hDlg, IDC_LIST_RAZER_DEVICES);
    if (!list) return;
    const auto selected = ParseRazerDeviceIds(profile.razerDeviceIds.c_str());
    bool migratedLegacySelection = false;
    g_razerListUpdating = true;
    for (int i = 0; i < static_cast<int>(g_razerUiDevices.size()); ++i) {
        const auto& device = g_razerUiDevices[i].device;
        bool checked = device.controllable && selected.contains(device.deviceKey);
        // Earlier versions stored one explicit Razer toggle. Preserve that
        // user's choice for only the first compatible device; a new profile has
        // controlRazer=false and therefore starts with every row unchecked.
        if (selected.empty() && profile.controlRazer && device.controllable &&
            !migratedLegacySelection) {
            checked = true;
            migratedLegacySelection = true;
        }
        ListView_SetCheckState(list, i, checked ? TRUE : FALSE);
    }
    g_razerListUpdating = false;
}

static void SaveRazerSelectionsFromUI(HWND hDlg, Config& profile) {
    HWND list = GetDlgItem(hDlg, IDC_LIST_RAZER_DEVICES);
    if (!list || g_razerUiDevices.empty()) return;

    auto selected = ParseRazerDeviceIds(profile.razerDeviceIds.c_str());
    for (int i = 0; i < static_cast<int>(g_razerUiDevices.size()); ++i) {
        const auto& device = g_razerUiDevices[i].device;
        if (!device.controllable) continue;
        selected.erase(device.deviceKey);
        if (ListView_GetCheckState(list, i)) selected.insert(device.deviceKey);
    }

    std::wstring serialized;
    for (const auto& key : selected) {
        if (!serialized.empty()) serialized.push_back(L';');
        serialized += key;
    }
    profile.controlRazer = !serialized.empty();
    profile.razerDeviceIds = std::move(serialized);
}

static void SaveAdvancedRazerDeviceSettings(HWND hDlg) {
    if (g_advancedRazerDeviceKey.empty()) return;

    const int fpsSelection = static_cast<int>(SendMessage(
        GetDlgItem(hDlg, IDC_COMBO_RAZER_FPS), CB_GETCURSEL, 0, 0));
    const int releaseSelection = static_cast<int>(SendMessage(
        GetDlgItem(hDlg, IDC_COMBO_RAZER_RELEASE), CB_GETCURSEL, 0, 0));
    if (fpsSelection == CB_ERR || releaseSelection == CB_ERR) return;

    RazerDeviceSettings settings;
    if (fpsSelection == 1) settings.refreshFPS = 20;
    else if (fpsSelection == 2) settings.refreshFPS = 15;
    else settings.refreshFPS = 25;
    settings.releaseEffect = releaseSelection == 1
        ? ReleaseEffect::Animated : ReleaseEffect::Off;

    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
    g_Global.razerDeviceSettings[g_advancedRazerDeviceKey] = settings;
}

static void LoadAdvancedRazerDeviceSettings(HWND hDlg, const std::wstring& deviceKey) {
    RazerDeviceSettings settings;
    const bool available = !deviceKey.empty();
    if (available) {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        const auto [it, inserted] = g_Global.razerDeviceSettings.try_emplace(deviceKey);
        settings = it->second;
    }

    int fpsSelection = 0;
    if (settings.refreshFPS == 20) fpsSelection = 1;
    else if (settings.refreshFPS == 15) fpsSelection = 2;
    SendMessage(GetDlgItem(hDlg, IDC_COMBO_RAZER_FPS), CB_SETCURSEL,
        available ? fpsSelection : static_cast<WPARAM>(-1), 0);
    SendMessage(GetDlgItem(hDlg, IDC_COMBO_RAZER_RELEASE), CB_SETCURSEL,
        available && settings.releaseEffect == ReleaseEffect::Animated ? 1 :
        available ? 0 : static_cast<WPARAM>(-1), 0);

    EnableWindow(GetDlgItem(hDlg, IDC_COMBO_RAZER_FPS), available);
    EnableWindow(GetDlgItem(hDlg, IDC_COMBO_RAZER_RELEASE), available);
    EnableWindow(GetDlgItem(hDlg, IDC_LBL_ADV_RAZER), available);
    EnableWindow(GetDlgItem(hDlg, IDC_LBL_ADV_RAZER_RELEASE), available);
}

static void PopulateAdvancedRazerDevices(HWND hDlg) {
    SaveAdvancedRazerDeviceSettings(hDlg);

    std::vector<RazerOrnataController::DetectedDevice> devices;
    {
        std::lock_guard<std::mutex> lock(g_razerDetectionMutex);
        devices = g_razerDetection.devices;
    }
    EnsureRazerDeviceSettings(devices);

    HWND combo = GetDlgItem(hDlg, IDC_COMBO_RAZER_DEVICE);
    if (!combo) return;
    const std::wstring previousKey = g_advancedRazerDeviceKey;
    ClearComboHeapData(combo);
    g_advancedRazerDeviceKey.clear();

    int selectedIndex = CB_ERR;
    for (const auto& device : devices) {
        if (!device.controllable || device.deviceKey.empty()) continue;

        wchar_t pid[32] = {};
        swprintf_s(pid, L" (PID 0x%04X)", device.productId);
        std::wstring label = device.productName;
        label += pid;

        wchar_t* storedKey = HeapDupString(device.deviceKey.c_str());
        if (!storedKey) continue;
        const int index = static_cast<int>(SendMessageW(combo, CB_ADDSTRING, 0,
            reinterpret_cast<LPARAM>(label.c_str())));
        if (index == CB_ERR || index == CB_ERRSPACE) {
            HeapFree(GetProcessHeap(), 0, storedKey);
            continue;
        }
        if (SendMessage(combo, CB_SETITEMDATA, index,
            reinterpret_cast<LPARAM>(storedKey)) == CB_ERR) {
            HeapFree(GetProcessHeap(), 0, storedKey);
            SendMessage(combo, CB_DELETESTRING, index, 0);
            continue;
        }
        if (device.deviceKey == previousKey) selectedIndex = index;
    }

    const int count = static_cast<int>(SendMessage(combo, CB_GETCOUNT, 0, 0));
    if (selectedIndex == CB_ERR && count > 0) selectedIndex = 0;
    if (selectedIndex != CB_ERR) {
        SendMessage(combo, CB_SETCURSEL, selectedIndex, 0);
        const auto selectedKey = reinterpret_cast<const wchar_t*>(SendMessage(
            combo, CB_GETITEMDATA, selectedIndex, 0));
        if (selectedKey && selectedKey != reinterpret_cast<const wchar_t*>(CB_ERR)) {
            g_advancedRazerDeviceKey = selectedKey;
        }
    }

    EnableWindow(combo, count > 0);
    LoadAdvancedRazerDeviceSettings(hDlg, g_advancedRazerDeviceKey);
}

static void UpdateAdvancedMsiDeviceLabel(HWND hDlg) {
    std::wstring targetDevice;
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        targetDevice = g_cfg.targetDevice;
    }

    std::wstring label = T(STR_LBL_ADV_LED);
    {
        std::lock_guard<std::mutex> lock(g_hwMutex);
        const auto device = std::find_if(g_hwSnapshot.begin(), g_hwSnapshot.end(),
            [&](const HwDevice& candidate) { return candidate.type == targetDevice; });
        if (device != g_hwSnapshot.end()) {
            label = device->friendly.empty() ? device->type : device->friendly;
            if (!device->type.empty() && label != device->type) {
                label += L" [";
                label += device->type;
                label += L"]";
            }
        }
    }
    SetDlgItemTextW(hDlg, IDC_LBL_ADV_LED, label.c_str());
}

static std::wstring ThermalTargetIdentity(const ThermalUiTarget& target) {
    if (target.kind == ThermalUiTargetKind::General) return L"GENERAL";
    if (target.kind == ThermalUiTargetKind::Msi) return L"MSI";
    return L"RAZER:" + target.deviceKey;
}

static void EnableThermalSchemeControls(HWND hDlg, const bool enabled) {
    for (const int id : { IDC_COMBO_DATA_SOURCE, IDC_SENSOR_ID,
        IDC_TEMP_LOW, IDC_TEMP_MED, IDC_TEMP_HIGH,
        IDC_HEX_LOW, IDC_HEX_MED, IDC_HEX_HIGH, IDC_BTN_RESET,
        IDC_LBL_LOW, IDC_LBL_MED, IDC_LBL_HIGH, IDC_LBL_C1, IDC_LBL_C2,
        IDC_LBL_C3, IDC_LBL_HEX1, IDC_LBL_HEX2, IDC_LBL_HEX3 }) {
        EnableWindow(GetDlgItem(hDlg, id), enabled ? TRUE : FALSE);
    }
}

static void UpdateThermalSchemeLayout(HWND hDlg, const bool useSharedScheme) {
    // The resource positions below are the per-device layout. When the shared
    // scheme is active, the hidden tab row is reclaimed so no empty strip is
    // left between the checkbox and the scheme controls.
    struct ControlPosition {
        int id;
        int topDlu;
    };
    static constexpr ControlPosition controls[] = {
        { IDC_GRP_SOURCE, 214 },
        { IDC_COMBO_DATA_SOURCE, 225 },
        { IDC_SENSOR_ID, 242 },
        { IDC_FRAME_THERMAL_CONTENT, 262 },
        { IDC_LBL_LOW, 272 }, { IDC_TEMP_LOW, 270 },
        { IDC_LBL_C1, 272 }, { IDC_LBL_HEX1, 272 }, { IDC_HEX_LOW, 270 },
        { IDC_LBL_MED, 289 }, { IDC_TEMP_MED, 287 },
        { IDC_LBL_C2, 289 }, { IDC_LBL_HEX2, 289 }, { IDC_HEX_MED, 287 },
        { IDC_LBL_HIGH, 306 }, { IDC_TEMP_HIGH, 304 },
        { IDC_LBL_C3, 306 }, { IDC_LBL_HEX3, 306 }, { IDC_HEX_HIGH, 304 },
    };
    constexpr int reclaimedTabRowDlu = 18;
    const int verticalOffset = useSharedScheme ? reclaimedTabRowDlu : 0;
    for (const ControlPosition& position : controls) {
        HWND control = GetDlgItem(hDlg, position.id);
        if (!control) continue;

        RECT current = {};
        GetWindowRect(control, &current);
        MapWindowPoints(HWND_DESKTOP, hDlg,
            reinterpret_cast<POINT*>(&current), 2);
        RECT desired = { 0, position.topDlu - verticalOffset, 0, 0 };
        MapDialogRect(hDlg, &desired);
        SetWindowPos(control, nullptr, current.left, desired.top, 0, 0,
            SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
    }

    HWND tab = GetDlgItem(hDlg, IDC_TAB_THERMAL_DEVICES);
    if (useSharedScheme) {
        ShowWindow(tab, SW_HIDE);
    }
    else {
        // Restoring visibility alone is not sufficient for this themed tab
        // control after it has been hidden. Bring it back to the top of the
        // sibling Z order so the surrounding group boxes cannot paint over it.
        SetWindowPos(tab, HWND_TOP, 0, 0, 0, 0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW);
    }
}

static ThermalScheme ThermalSchemeForUiTargetLocked(Config& profile,
    const int profileIndex, const ThermalUiTarget& target) {
    if (target.kind == ThermalUiTargetKind::General) return profile.generalThermal;
    if (target.kind == ThermalUiTargetKind::Msi) return profile.msiThermal;
    return EnsureRazerThermalSchemeLocked(profile, profileIndex, target.deviceKey);
}

static void LoadThermalSchemeControls(HWND hDlg, const int profileIndex) {
    const int selection = static_cast<int>(SendDlgItemMessage(
        hDlg, IDC_TAB_THERMAL_DEVICES, TCM_GETCURSEL, 0, 0));
    if (!IsProfileIndex(profileIndex) || selection < 0 ||
        selection >= static_cast<int>(g_thermalUiTargets.size())) {
        EnableThermalSchemeControls(hDlg, false);
        return;
    }

    ThermalScheme scheme;
    wchar_t serverUrl[256] = {};
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        scheme = ThermalSchemeForUiTargetLocked(g_Global.profiles[profileIndex],
            profileIndex, g_thermalUiTargets[selection]);
        wcscpy_s(serverUrl, g_Global.lhmServerUrl);
    }
    EnableThermalSchemeControls(hDlg, true);
    SendDlgItemMessage(hDlg, IDC_COMBO_DATA_SOURCE, CB_SETCURSEL,
        static_cast<int>(scheme.dataSource), 0);
    PopulateSensorList(hDlg, serverUrl, scheme.sensorId.c_str());
    SetDlgItemInt(hDlg, IDC_TEMP_LOW, scheme.tempLow, TRUE);
    SetDlgItemInt(hDlg, IDC_TEMP_MED, scheme.tempMed, TRUE);
    SetDlgItemInt(hDlg, IDC_TEMP_HIGH, scheme.tempHigh, TRUE);
    wchar_t value[10] = {};
    ColorToHex(scheme.colorLow, value, 10);
    SetDlgItemTextW(hDlg, IDC_HEX_LOW, value);
    ColorToHex(scheme.colorMed, value, 10);
    SetDlgItemTextW(hDlg, IDC_HEX_MED, value);
    ColorToHex(scheme.colorHigh, value, 10);
    SetDlgItemTextW(hDlg, IDC_HEX_HIGH, value);
}

static void SaveThermalSchemeControls(HWND hDlg, const int profileIndex) {
    const int selection = static_cast<int>(SendDlgItemMessage(
        hDlg, IDC_TAB_THERMAL_DEVICES, TCM_GETCURSEL, 0, 0));
    if (!IsProfileIndex(profileIndex) || selection < 0 ||
        selection >= static_cast<int>(g_thermalUiTargets.size())) return;

    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
    Config& profile = g_Global.profiles[profileIndex];
    ThermalScheme scheme = ThermalSchemeForUiTargetLocked(profile, profileIndex,
        g_thermalUiTargets[selection]);
    const int dataSource = static_cast<int>(SendDlgItemMessage(hDlg,
        IDC_COMBO_DATA_SOURCE, CB_GETCURSEL, 0, 0));
    switch (dataSource) {
    case static_cast<int>(ThermalDataSource::LibreHardwareMonitor):
    default:
        scheme.dataSource = ThermalDataSource::LibreHardwareMonitor;
        break;
    }
    const int sensorSelection = static_cast<int>(SendDlgItemMessage(hDlg,
        IDC_SENSOR_ID, CB_GETCURSEL, 0, 0));
    if (sensorSelection != CB_ERR) {
        const auto sensorId = reinterpret_cast<const wchar_t*>(SendDlgItemMessage(
            hDlg, IDC_SENSOR_ID, CB_GETITEMDATA, sensorSelection, 0));
        if (sensorId && sensorId != reinterpret_cast<const wchar_t*>(CB_ERR)) {
            scheme.sensorId = sensorId;
        }
    }
    BOOL translated = FALSE;
    const int low = static_cast<int>(GetDlgItemInt(hDlg, IDC_TEMP_LOW, &translated, TRUE));
    if (translated) scheme.tempLow = low;
    const int medium = static_cast<int>(GetDlgItemInt(hDlg, IDC_TEMP_MED, &translated, TRUE));
    if (translated) scheme.tempMed = medium;
    const int high = static_cast<int>(GetDlgItemInt(hDlg, IDC_TEMP_HIGH, &translated, TRUE));
    if (translated) scheme.tempHigh = high;
    wchar_t value[10] = {};
    GetDlgItemTextW(hDlg, IDC_HEX_LOW, value, 10);
    if (IsValidHex(value)) scheme.colorLow = HexToColor(value);
    GetDlgItemTextW(hDlg, IDC_HEX_MED, value, 10);
    if (IsValidHex(value)) scheme.colorMed = HexToColor(value);
    GetDlgItemTextW(hDlg, IDC_HEX_HIGH, value, 10);
    if (IsValidHex(value)) scheme.colorHigh = HexToColor(value);

    const ThermalUiTarget& target = g_thermalUiTargets[selection];
    if (target.kind == ThermalUiTargetKind::General) profile.generalThermal = scheme;
    else if (target.kind == ThermalUiTargetKind::Msi) profile.msiThermal = scheme;
    else EnsureRazerThermalSchemeLocked(profile, profileIndex, target.deviceKey) = scheme;
}

static void RebuildThermalDeviceTabs(HWND hDlg, const int profileIndex,
    const bool saveCurrent) {
    HWND tab = GetDlgItem(hDlg, IDC_TAB_THERMAL_DEVICES);
    if (!tab || !IsProfileIndex(profileIndex)) return;

    std::wstring previousIdentity;
    const int previousSelection = TabCtrl_GetCurSel(tab);
    if (previousSelection >= 0 &&
        previousSelection < static_cast<int>(g_thermalUiTargets.size())) {
        previousIdentity = ThermalTargetIdentity(g_thermalUiTargets[previousSelection]);
    }
    if (saveCurrent && g_thermalUiProfileIndex == profileIndex) {
        SaveThermalSchemeControls(hDlg, profileIndex);
    }

    const bool useGeneral = IsDlgButtonChecked(hDlg,
        IDC_CHK_USE_GENERAL_THERMAL) == BST_CHECKED;
    std::vector<ThermalUiTarget> targets;
    if (useGeneral) {
        targets.push_back({ ThermalUiTargetKind::General, L"", L"General" });
    }
    else {
        if (IsDlgButtonChecked(hDlg, IDC_CHK_CONTROL_MSI) == BST_CHECKED) {
            targets.push_back({ ThermalUiTargetKind::Msi, L"", L"MSI" });
        }

        std::map<std::pair<std::wstring, std::uint16_t>, int> totals;
        std::map<std::pair<std::wstring, std::uint16_t>, int> ordinals;
        for (const auto& item : g_razerUiDevices) {
            ++totals[{ item.device.productName, item.device.productId }];
        }
        HWND list = GetDlgItem(hDlg, IDC_LIST_RAZER_DEVICES);
        for (int i = 0; list && i < static_cast<int>(g_razerUiDevices.size()); ++i) {
            const auto& device = g_razerUiDevices[i].device;
            const auto identity = std::make_pair(device.productName, device.productId);
            const int ordinal = ++ordinals[identity];
            if (!device.controllable || !ListView_GetCheckState(list, i)) continue;
            std::wstring label = device.productName;
            if (totals[identity] > 1) label += L" #" + std::to_wstring(ordinal);
            targets.push_back({ ThermalUiTargetKind::Razer, device.deviceKey,
                std::move(label) });
        }
    }

    g_thermalTabsUpdating = true;
    SendMessageW(tab, WM_SETREDRAW, FALSE, 0);
    TabCtrl_DeleteAllItems(tab);
    g_thermalUiTargets = std::move(targets);
    int selectedIndex = -1;
    bool insertionFailed = false;
    for (int i = 0; i < static_cast<int>(g_thermalUiTargets.size()); ++i) {
        TCITEMW item = {};
        item.mask = TCIF_TEXT;
        item.pszText = g_thermalUiTargets[i].label.data();
        const LRESULT inserted = SendMessageW(tab, TCM_INSERTITEMW, i,
            reinterpret_cast<LPARAM>(&item));
        if (inserted == -1) insertionFailed = true;
        if (!previousIdentity.empty() &&
            ThermalTargetIdentity(g_thermalUiTargets[i]) == previousIdentity) {
            selectedIndex = i;
        }
    }
    if (useGeneral) {
        selectedIndex = 0;
    }
    else if (selectedIndex < 0 && !g_thermalUiTargets.empty()) selectedIndex = 0;
    if (selectedIndex >= 0) TabCtrl_SetCurSel(tab, selectedIndex);
    EnableWindow(tab, TRUE);
    UpdateThermalSchemeLayout(hDlg, useGeneral);
    SendMessageW(tab, WM_SETREDRAW, TRUE, 0);
    if (!useGeneral) {
        RedrawWindow(tab, nullptr, nullptr,
            RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_UPDATENOW |
            RDW_ALLCHILDREN);
    }
    InvalidateRect(GetDlgItem(hDlg, IDC_GRP_THRESHOLDS), nullptr, TRUE);
    const int insertedCount = TabCtrl_GetItemCount(tab);
    if (insertionFailed || insertedCount != static_cast<int>(g_thermalUiTargets.size())) {
        char message[192] = {};
        snprintf(message, sizeof(message),
            "[Settings] Thermal tab rebuild failed: expected=%zu actual=%d",
            g_thermalUiTargets.size(), insertedCount);
        Log(message);
    }
    g_thermalUiProfileIndex = profileIndex;
    g_thermalTabsUpdating = false;
    LoadThermalSchemeControls(hDlg, profileIndex);
}

/**
 * Transfers Profile Data into the Settings Dialog controls
 */
static void LoadProfileToUI(HWND hDlg, int profileIndex, int tempActiveIndex) {
    if (!IsProfileIndex(profileIndex)) return;
    Config& p = g_Global.profiles[profileIndex];
    SetDlgItemTextW(hDlg, IDC_EDIT_LABEL, p.label);

    HWND hComboDev = GetDlgItem(hDlg, IDC_COMBO_DEVICE);
    int devCount = (int)SendMessage(hComboDev, CB_GETCOUNT, 0, 0);
    for (int i = 0; i < devCount; i++) {
        wchar_t* devName = (wchar_t*)SendMessage(hComboDev, CB_GETITEMDATA, i, 0);
        if (devName && wcscmp(devName, p.targetDevice) == 0) {
            SendMessage(hComboDev, CB_SETCURSEL, i, 0);
            break;
        }
    }

    PopulateAreaList(hDlg, p.targetDevice, p.targetLedIndex);
    CheckDlgButton(hDlg, IDC_CHK_CONTROL_MSI, p.controlMsi ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(hDlg, IDC_CHK_USE_GENERAL_THERMAL,
        p.useGeneralThermal ? BST_CHECKED : BST_UNCHECKED);
    LoadRazerSelectionsToUI(hDlg, p);
    g_thermalUiProfileIndex = -1;
    RebuildThermalDeviceTabs(hDlg, profileIndex, false);
    CheckDlgButton(hDlg, IDC_CHK_ACTIVE_PROFILE, (profileIndex == tempActiveIndex) ? BST_CHECKED : BST_UNCHECKED);
    InvalidateRect(hDlg, NULL, TRUE);
}

/**
 * Loads the global advanced settings + language into the Advanced tab controls
 */
enum class UpdatePhase { Idle, Checking, Current, Available, Downloading, Ready, Error };
struct UpdateState {
    UpdatePhase phase = UpdatePhase::Idle;
    AppUpdater::CheckResult check;
    AppUpdater::PreparedUpdate prepared;
    std::wstring error;
};
static std::mutex g_updateMutex;
static UpdateState g_updateState;
static std::thread g_updateThread;
static bool g_showUpdateSettings = false;
static bool g_updateRestartOnSave = false;
static bool g_updateHelperLaunched = false;

static UpdateState CurrentUpdateState() {
    std::lock_guard<std::mutex> lock(g_updateMutex);
    return g_updateState;
}

static void RefreshUpdateControls(HWND hDlg) {
    const UpdateState state = CurrentUpdateState();
    const bool busy = state.phase == UpdatePhase::Checking || state.phase == UpdatePhase::Downloading;
    EnableWindow(GetDlgItem(hDlg, IDC_BTN_CHECK_UPDATE), !busy);
    EnableWindow(GetDlgItem(hDlg, IDC_BTN_INSTALL_UPDATE),
        state.phase == UpdatePhase::Available || state.phase == UpdatePhase::Ready);
    const StrId status[] = { STR_UPDATE_IDLE, STR_UPDATE_CHECKING, STR_UPDATE_CURRENT,
        STR_UPDATE_AVAILABLE, STR_UPDATE_DOWNLOADING, STR_UPDATE_READY, STR_UPDATE_ERROR };
    wchar_t text[160]{};
    swprintf_s(text, T(status[static_cast<int>(state.phase)]), state.check.release.version.c_str());
    SetDlgItemTextW(hDlg, IDC_LBL_UPDATE_STATUS, text);
}

static void StartUpdateCheck(HWND hWnd, bool automatic) {
    const UpdateState previous = CurrentUpdateState();
    if (previous.phase == UpdatePhase::Checking || previous.phase == UpdatePhase::Downloading) return;
    if (g_updateThread.joinable()) g_updateThread.join();
    AppUpdater::Discard(previous.prepared);
    {
        std::lock_guard<std::mutex> lock(g_updateMutex);
        g_updateState = {};
        g_updateState.phase = UpdatePhase::Checking;
    }
    if (g_hSettingsDlg) RefreshUpdateControls(g_hSettingsDlg);
    try { g_updateThread = std::thread([hWnd, automatic]() {
        AppUpdater::CheckResult check = AppUpdater::CheckLatest(APP_VERSION, g_Running);
        {
            std::lock_guard<std::mutex> lock(g_updateMutex);
            g_updateState.check = std::move(check);
            g_updateState.phase = !g_updateState.check.error.empty() ? UpdatePhase::Error
                : g_updateState.check.newer ? UpdatePhase::Available : UpdatePhase::Current;
        }
        if (g_Running) PostMessageW(hWnd, WM_APP_UPDATE_RESULT, automatic, 0);
    }); }
    catch (const std::exception&) {
        std::lock_guard<std::mutex> lock(g_updateMutex);
        g_updateState.phase = UpdatePhase::Error;
        g_updateState.error = L"Could not start the update check.";
        PostMessageW(hWnd, WM_APP_UPDATE_RESULT, automatic, 0);
    }
}

static void StartUpdateDownload(HWND hWnd) {
    const UpdateState state = CurrentUpdateState();
    if (state.phase != UpdatePhase::Available) return;
    if (g_updateThread.joinable()) g_updateThread.join();
    wchar_t executable[MAX_PATH]{}, directory[MAX_PATH]{};
    const DWORD exeLength = GetModuleFileNameW(nullptr, executable, MAX_PATH);
    const DWORD directoryLength = GetCurrentDirectoryW(MAX_PATH, directory);
    if (!exeLength || exeLength >= MAX_PATH || !directoryLength || directoryLength >= MAX_PATH) {
        MessageBoxW(g_hSettingsDlg, T(STR_UPDATE_ERROR), L"MysticFight", MB_OK | MB_ICONERROR);
        return;
    }
    {
        std::lock_guard<std::mutex> lock(g_updateMutex);
        g_updateState.phase = UpdatePhase::Downloading;
    }
    if (g_hSettingsDlg) RefreshUpdateControls(g_hSettingsDlg);
    try { g_updateThread = std::thread([hWnd, release = state.check.release,
        target = std::wstring(executable), working = std::wstring(directory)]() {
        std::wstring error;
        AppUpdater::PreparedUpdate prepared = AppUpdater::Prepare(release, target, working, g_Running, error);
        {
            std::lock_guard<std::mutex> lock(g_updateMutex);
            g_updateState.prepared = std::move(prepared);
            g_updateState.error = std::move(error);
            g_updateState.phase = g_updateState.prepared.directory.empty() ? UpdatePhase::Error : UpdatePhase::Ready;
        }
        if (g_Running) PostMessageW(hWnd, WM_APP_UPDATE_RESULT, FALSE, 0);
    }); }
    catch (const std::exception&) {
        std::lock_guard<std::mutex> lock(g_updateMutex);
        g_updateState.phase = UpdatePhase::Error;
        g_updateState.error = L"Could not start the update download.";
        PostMessageW(hWnd, WM_APP_UPDATE_RESULT, FALSE, 0);
    }
}

static void RequestUpdateRestart(HWND hWnd) {
    if (CurrentUpdateState().phase != UpdatePhase::Ready) return;
    if (MessageBoxW(g_hSettingsDlg ? g_hSettingsDlg : hWnd, T(STR_UPDATE_RESTART), L"MysticFight",
        MB_YESNO | MB_ICONQUESTION | MB_DEFBUTTON2) != IDYES) return;
    if (g_hSettingsDlg) {
        g_updateRestartOnSave = true;
        SendMessageW(g_hSettingsDlg, WM_COMMAND, IDOK, 0);
        g_updateRestartOnSave = false;
    }
    else PostMessageW(hWnd, WM_APP_INSTALL_UPDATE, 0, 0);
}

static void LoadGlobalAdvancedToUI(HWND hDlg) {
    auto SetComboByVal = [&](int id, int val, std::vector<int> mapping) {
        HWND hC = GetDlgItem(hDlg, id);
        for (size_t i = 0; i < mapping.size(); ++i) {
            if (mapping[i] == val) { SendMessage(hC, CB_SETCURSEL, (WPARAM)i, 0); return; }
        }
        SendMessage(hC, CB_SETCURSEL, 0, 0);
        };

    SetComboByVal(IDC_COMBO_SENSOR_UPDATE, g_Global.sensorUpdateMS, { 250, 500, 1000 });
    SetComboByVal(IDC_COMBO_LED_FPS, g_Global.ledRefreshFPS, { 25, 20, 15 });

    HWND hSmooth = GetDlgItem(hDlg, IDC_COMBO_SMOOTHING);
    if (g_Global.smoothingFactor > 0.9f) SendMessage(hSmooth, CB_SETCURSEL, 0, 0);
    else if (g_Global.smoothingFactor < 0.1f) SendMessage(hSmooth, CB_SETCURSEL, 1, 0);
    else if (g_Global.smoothingFactor > 0.2f) SendMessage(hSmooth, CB_SETCURSEL, 3, 0);
    else SendMessage(hSmooth, CB_SETCURSEL, 2, 0);

    SetDlgItemTextW(hDlg, IDC_EDIT_LHM_SERVER, g_Global.lhmServerUrl);
    CheckDlgButton(hDlg, IDC_CHK_UPDATE_STARTUP, g_Global.checkForUpdates ? BST_CHECKED : BST_UNCHECKED);
    RefreshUpdateControls(hDlg);
    SendMessage(GetDlgItem(hDlg, IDC_COMBO_LANGUAGE), CB_SETCURSEL, g_Language.load(), 0);
    PopulateAdvancedRazerDevices(hDlg);
    UpdateAdvancedMsiDeviceLabel(hDlg);
}

/**
 * Reads the Advanced tab controls back into the global advanced settings + language.
 * Also mirrors the chosen language into g_Language for immediate effect.
 */
static void SaveGlobalAdvancedFromUI(HWND hDlg) {
    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
    g_Global.checkForUpdates = IsDlgButtonChecked(hDlg, IDC_CHK_UPDATE_STARTUP) == BST_CHECKED;

    SaveAdvancedRazerDeviceSettings(hDlg);

    int idxSensor = (int)SendMessage(GetDlgItem(hDlg, IDC_COMBO_SENSOR_UPDATE), CB_GETCURSEL, 0, 0);
    if (idxSensor == 0) g_Global.sensorUpdateMS = 250;
    else if (idxSensor == 2) g_Global.sensorUpdateMS = 1000;
    else g_Global.sensorUpdateMS = 500;

    int idxFPS = (int)SendMessage(GetDlgItem(hDlg, IDC_COMBO_LED_FPS), CB_GETCURSEL, 0, 0);
    if (idxFPS == 1) g_Global.ledRefreshFPS = 20;
    else if (idxFPS == 2) g_Global.ledRefreshFPS = 15;
    else g_Global.ledRefreshFPS = 25;

    HWND msiReleaseCombo = GetDlgItem(hDlg, IDC_COMBO_MSI_RELEASE);
    const int msiReleaseSelection = static_cast<int>(SendMessage(
        msiReleaseCombo, CB_GETCURSEL, 0, 0));
    if (msiReleaseSelection != CB_ERR) {
        const auto style = reinterpret_cast<const wchar_t*>(SendMessage(
            msiReleaseCombo, CB_GETITEMDATA, msiReleaseSelection, 0));
        if (style && style != reinterpret_cast<const wchar_t*>(CB_ERR)) {
            g_Global.msiReleaseEffect = ReleaseEffect::Animated;
            g_Global.msiReleaseStyle = style;
        }
        else {
            g_Global.msiReleaseEffect = ReleaseEffect::Off;
            g_Global.msiReleaseStyle.clear();
        }
    }
    int idxSmooth = (int)SendMessage(GetDlgItem(hDlg, IDC_COMBO_SMOOTHING), CB_GETCURSEL, 0, 0);
    if (idxSmooth == 0) g_Global.smoothingFactor = 1.0f;
    else if (idxSmooth == 1) g_Global.smoothingFactor = 0.05f;
    else if (idxSmooth == 3) g_Global.smoothingFactor = 0.4f;
    else g_Global.smoothingFactor = 0.15f;

    GetDlgItemTextW(hDlg, IDC_EDIT_LHM_SERVER, g_Global.lhmServerUrl, 256);
    if (g_Global.lhmServerUrl[0] == L'\0') wcscpy_s(g_Global.lhmServerUrl, DEF_SERVER_URL);
    for (Config& profile : g_Global.profiles) {
        wcscpy_s(profile.webServerUrl, g_Global.lhmServerUrl);
    }

    int idxLang = (int)SendMessage(GetDlgItem(hDlg, IDC_COMBO_LANGUAGE), CB_GETCURSEL, 0, 0);
    if (idxLang < 0 || idxLang >= LANG_COUNT) idxLang = LANG_EN;
    g_Language = idxLang;
}

/**
 * Transfers Dialog data back to global config profiles
 */
static void SaveUIToProfile(HWND hDlg, int profileIndex) {
    if (!IsProfileIndex(profileIndex)) return;
    SaveThermalSchemeControls(hDlg, profileIndex);
    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);

    Config& p = g_Global.profiles[profileIndex];

    p.controlMsi = IsDlgButtonChecked(hDlg, IDC_CHK_CONTROL_MSI) == BST_CHECKED;
    p.useGeneralThermal = IsDlgButtonChecked(hDlg,
        IDC_CHK_USE_GENERAL_THERMAL) == BST_CHECKED;
    SaveRazerSelectionsFromUI(hDlg, p);

    int idxDev = (int)SendMessage(GetDlgItem(hDlg, IDC_COMBO_DEVICE), CB_GETCURSEL, 0, 0);
    if (idxDev != CB_ERR) {
        wchar_t* devName = (wchar_t*)SendMessage(GetDlgItem(hDlg, IDC_COMBO_DEVICE), CB_GETITEMDATA, idxDev, 0);
        if (devName) wcscpy_s(p.targetDevice, devName);
    }

    int idxArea = (int)SendMessage(GetDlgItem(hDlg, IDC_COMBO_AREA), CB_GETCURSEL, 0, 0);
    if (idxArea != CB_ERR) {
        p.targetLedIndex = (int)SendMessage(GetDlgItem(hDlg, IDC_COMBO_AREA), CB_GETITEMDATA, idxArea, 0);
    }

    GetDlgItemTextW(hDlg, IDC_EDIT_LABEL, p.label, 64);
}


// ============================================================================
// MSI SDK HARDWARE DETECTION & MANAGEMENT
// ============================================================================

static std::wstring NormalizeMsiStyleName(const std::wstring& value) {
    std::wstring normalized;
    normalized.reserve(value.size());
    for (const wchar_t ch : value) {
        if (std::iswalnum(ch)) {
            normalized.push_back(static_cast<wchar_t>(std::towlower(ch)));
        }
    }
    return normalized;
}

static int AnimatedMsiStyleScore(const std::wstring& style) {
    const std::wstring normalized = NormalizeMsiStyleName(style);
    const auto score = [&](const wchar_t* name, const int exact, const int partial) {
        if (normalized == name) return exact;
        return normalized.find(name) != std::wstring::npos ? partial : 0;
    };

    // Prefer the closest autonomous spectrum effect advertised by this exact
    // LED area. MSI uses different English labels across boards/generations.
    // Always retain and send the original SDK spelling, never these aliases.
    int value = score(L"rainbow", 1000, 950);
    if (value != 0) return value;
    value = score(L"spectrum", 900, 850);
    if (value != 0) return value;
    value = score(L"colorcycle", 800, 750);
    if (value != 0) return value;
    value = score(L"colorring", 700, 650);
    if (value != 0) return value;
    value = score(L"colorstep", 600, 550);
    if (value != 0) return value;
    value = score(L"colorswitch", 500, 450);
    if (value != 0) return value;
    value = score(L"colorshift", 400, 350);
    if (value != 0) return value;
    value = score(L"wave", 300, 250);
    if (value != 0) return value;
    return 0;
}

static std::wstring SelectAnimatedMsiStyle(SAFEARRAY* styles,
    std::vector<std::wstring>* supportedStyles) {
    if (supportedStyles) supportedStyles->clear();
    if (!styles || SafeArrayGetDim(styles) != 1) return {};

    LONG lowerBound = 0;
    LONG upperBound = -1;
    if (FAILED(SafeArrayGetLBound(styles, 1, &lowerBound)) ||
        FAILED(SafeArrayGetUBound(styles, 1, &upperBound)) || upperBound < lowerBound) {
        return {};
    }

    VARTYPE type = VT_EMPTY;
    if (FAILED(SafeArrayGetVartype(styles, &type))) type = VT_EMPTY;
    type = static_cast<VARTYPE>(type & VT_TYPEMASK);
    // Some COM producers omit the explicit vartype while still tagging the
    // SAFEARRAY as BSTR. Accept that standard descriptor form as well.
    if (type == VT_EMPTY && (styles->fFeatures & FADF_BSTR) != 0) type = VT_BSTR;
    if (type == VT_EMPTY && (styles->fFeatures & FADF_VARIANT) != 0) type = VT_VARIANT;
    // MLAPI_GetLedInfo documents a SAFEARRAY of strings. A few SDK builds omit
    // both vartype flags, so use the element width as the final safe fallback.
    if (type == VT_EMPTY && styles->cbElements == sizeof(BSTR)) type = VT_BSTR;
    if (type == VT_EMPTY && styles->cbElements == sizeof(VARIANT)) type = VT_VARIANT;

    std::wstring selected;
    int selectedScore = 0;
    const LONG count = upperBound - lowerBound + 1;
    auto consider = [&](const BSTR value) {
        if (!value) return;
        const std::wstring candidate(value, SysStringLen(value));
        if (supportedStyles && !candidate.empty()) supportedStyles->push_back(candidate);
        const int score = AnimatedMsiStyleScore(candidate);
        if (score > selectedScore) {
            selected = candidate;
            selectedScore = score;
        }
    };

    if (type == VT_BSTR) {
        SafeArrayScopedLock<BSTR> lock(styles);
        if (!lock.isLocked()) return {};
        for (LONG i = 0; i < count; ++i) consider(lock.data[i]);
    }
    else if (type == VT_VARIANT) {
        SafeArrayScopedLock<VARIANT> lock(styles);
        if (!lock.isLocked()) return {};
        for (LONG i = 0; i < count; ++i) {
            const VARIANT& value = lock.data[i];
            if (V_VT(&value) == VT_BSTR) consider(V_BSTR(&value));
        }
    }

    return selected;
}

/**
 * Enumerates every MSI device and its LED areas into g_hwSnapshot.
 * MUST be called only from the SDK-owning thread. The settings dialog reads the
 * published snapshot (under g_hwMutex) instead of calling the SDK itself.
 */
static int BuildHardwareSnapshot() {
    std::vector<HwDevice> snap;

    SAFEARRAY* pDevType = nullptr;
    SAFEARRAY* pLedCount = nullptr;

    int hrInfo = MLAPI_ERROR;
    if (lpMLAPI_GetDeviceInfo) hrInfo = lpMLAPI_GetDeviceInfo(&pDevType, &pLedCount);

    if (hrInfo == MLAPI_OK && pDevType && pLedCount) {
        {
            SafeArrayScopedLock<BSTR> typeLock(pDevType);
            SafeArrayScopedLock<void> countLock(pLedCount);

            if (typeLock.isLocked() && countLock.isLocked()) {
                VARTYPE vtCount;
                SafeArrayGetVartype(pLedCount, &vtCount);

                long lBound = 0, uBound = 0;
                SafeArrayGetLBound(pDevType, 1, &lBound);
                SafeArrayGetUBound(pDevType, 1, &uBound);
                long count = uBound - lBound + 1;

                for (long i = 0; i < count; i++) {
                    if (!typeLock.data[i]) continue;

                    HwDevice dev;
                    dev.type = typeLock.data[i];

                    _bstr_t bstrType(typeLock.data[i]);
                    BSTR friendlyBSTR = nullptr;
                    if (lpMLAPI_GetDeviceNameEx) {
                        int hrName = lpMLAPI_GetDeviceNameEx(bstrType, i, &friendlyBSTR);
                        if (hrName != MLAPI_OK) LogSDKError("MLAPI_GetDeviceNameEx (Snapshot)", hrName);
                    }
                    if (friendlyBSTR) { dev.friendly = friendlyBSTR; SysFreeString(friendlyBSTR); }
                    if (dev.friendly.empty()) dev.friendly = dev.type;

                    int ledCount = GetIntFromSafeArray(countLock.data, vtCount, (int)i);
                    if (ledCount > 0 && lpMLAPI_GetLedInfo) {
                        for (DWORD j = 0; j < (DWORD)ledCount; j++) {
                            BSTR ledName = nullptr;
                            SAFEARRAY* pStyles = nullptr;
                            int hrLed = lpMLAPI_GetLedInfo(bstrType, j, &ledName, &pStyles);
                            if (hrLed == MLAPI_OK) {
                                HwArea area;
                                area.index = j;
                                area.name = ledName
                                    ? std::wstring(ledName, SysStringLen(ledName))
                                    : std::wstring();
                                area.animatedReleaseStyle = SelectAnimatedMsiStyle(
                                    pStyles, &area.supportedStyles);
                                dev.areas.push_back(std::move(area));
                                if (pStyles) SafeArrayDestroy(pStyles);
                                if (ledName) SysFreeString(ledName);
                            }
                            else {
                                LogSDKError("MLAPI_GetLedInfo (Snapshot)", hrLed);
                            }
                        }
                    }

                    snap.push_back(std::move(dev));
                }
            }
        } // Locks released here

    }
    else if (hrInfo != MLAPI_OK) {
        LogSDKError("MLAPI_GetDeviceInfo (Snapshot)", hrInfo);
    }

    if (pDevType) SafeArrayDestroy(pDevType);
    if (pLedCount) SafeArrayDestroy(pLedCount);

    {
        std::lock_guard<std::mutex> lock(g_hwMutex);
        g_hwSnapshot = std::move(snap);
    }

    if (hrInfo != MLAPI_OK) return hrInfo;
    {
        std::lock_guard<std::mutex> lock(g_hwMutex);
        return g_hwSnapshot.empty() ? MLAPI_DEVICE_NOT_FOUND : MLAPI_OK;
    }
}

static void PopulateAreaList(HWND hDlg, const wchar_t* deviceType, int targetLedIndex) {
    HWND hComboArea = GetDlgItem(hDlg, IDC_COMBO_AREA);
    SendMessage(hComboArea, CB_RESETCONTENT, 0, 0);

    if (!deviceType) { EnableWindow(hComboArea, FALSE); return; }

    // Read from the cached snapshot — no SDK calls on the UI thread.
    std::vector<HwArea> areas;
    {
        std::lock_guard<std::mutex> lock(g_hwMutex);
        for (const auto& d : g_hwSnapshot) {
            if (d.type == deviceType) { areas = d.areas; break; }
        }
    }

    for (const auto& area : areas) {
        const wchar_t* name = area.name.empty() ? T(STR_UNKNOWN_AREA) : area.name.c_str();
        int idx = (int)SendMessageW(hComboArea, CB_ADDSTRING, 0, (LPARAM)name);
        if (idx != CB_ERR) {
            SendMessage(hComboArea, CB_SETITEMDATA, idx, (LPARAM)area.index);
            if ((int)area.index == targetLedIndex) SendMessage(hComboArea, CB_SETCURSEL, idx, 0);
        }
    }

    if (SendMessage(hComboArea, CB_GETCURSEL, 0, 0) == CB_ERR && SendMessage(hComboArea, CB_GETCOUNT, 0, 0) > 0) {
        SendMessage(hComboArea, CB_SETCURSEL, 0, 0);
    }

    int finalCount = (int)SendMessage(hComboArea, CB_GETCOUNT, 0, 0);
    EnableWindow(hComboArea, finalCount > 1);
}

static void PopulateDeviceList(HWND hDlg) {
    HWND hComboDev = GetDlgItem(hDlg, IDC_COMBO_DEVICE);
    ClearComboHeapData(hComboDev);

    // Read from the cached snapshot — no SDK calls on the UI thread.
    std::vector<HwDevice> devices;
    {
        std::lock_guard<std::mutex> lock(g_hwMutex);
        devices = g_hwSnapshot;
    }

    wchar_t targetDevice[256] = {};
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        wcscpy_s(targetDevice, g_cfg.targetDevice);
    }

    for (const auto& d : devices) {
        const wchar_t* displayName = d.friendly.empty() ? d.type.c_str() : d.friendly.c_str();
        wchar_t* pSafeStr = HeapDupString(d.type.c_str());
        int idx = (int)SendMessageW(hComboDev, CB_ADDSTRING, 0, (LPARAM)displayName);
        if (idx != CB_ERR) {
            SendMessage(hComboDev, CB_SETITEMDATA, idx, (LPARAM)pSafeStr);
            if (d.type == targetDevice) SendMessage(hComboDev, CB_SETCURSEL, idx, 0);
        }
        else {
            HeapFree(GetProcessHeap(), 0, pSafeStr);
        }
    }

    int finalCount = (int)SendMessage(hComboDev, CB_GETCOUNT, 0, 0);
    EnableWindow(hComboDev, finalCount > 1);
}

static void PopulateMsiReleaseCombo(HWND hDlg) {
    HWND combo = GetDlgItem(hDlg, IDC_COMBO_MSI_RELEASE);
    if (!combo) return;

    bool selectOff = false;
    std::wstring selectedStyle;
    const int previousSelection = static_cast<int>(SendMessage(combo, CB_GETCURSEL, 0, 0));
    if (previousSelection != CB_ERR) {
        const auto previousStyle = reinterpret_cast<const wchar_t*>(SendMessage(
            combo, CB_GETITEMDATA, previousSelection, 0));
        if (previousStyle && previousStyle != reinterpret_cast<const wchar_t*>(CB_ERR)) {
            selectedStyle = previousStyle;
        }
        else {
            selectOff = true;
        }
    }
    else {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        selectOff = g_Global.msiReleaseEffect == ReleaseEffect::Off;
        selectedStyle = g_Global.msiReleaseStyle;
    }

    std::vector<std::wstring> availableStyles;
    std::wstring automaticStyle;
    std::set<std::wstring> seen;
    {
        std::lock_guard<std::mutex> lock(g_hwMutex);
        for (const auto& device : g_hwSnapshot) {
            for (const auto& area : device.areas) {
                if (automaticStyle.empty() && !area.animatedReleaseStyle.empty()) {
                    automaticStyle = area.animatedReleaseStyle;
                }
                for (const auto& style : area.supportedStyles) {
                    const std::wstring normalized = NormalizeMsiStyleName(style);
                    if (normalized.empty() || normalized == L"off" ||
                        normalized == L"flame" || !seen.insert(normalized).second) {
                        continue;
                    }
                    availableStyles.push_back(style);
                }
            }
        }
    }

    if (!selectOff && selectedStyle.empty()) selectedStyle = automaticStyle;

    ClearComboHeapData(combo);
    const int offIndex = static_cast<int>(SendMessage(combo, CB_ADDSTRING, 0,
        reinterpret_cast<LPARAM>(T(STR_RELEASE_OFF))));
    if (offIndex != CB_ERR) SendMessage(combo, CB_SETITEMDATA, offIndex, 0);

    int selectedIndex = selectOff ? offIndex : CB_ERR;
    const std::wstring normalizedSelected = NormalizeMsiStyleName(selectedStyle);
    for (const auto& style : availableStyles) {
        wchar_t* storedStyle = HeapDupString(style.c_str());
        if (!storedStyle) continue;
        const int index = static_cast<int>(SendMessage(combo, CB_ADDSTRING, 0,
            reinterpret_cast<LPARAM>(style.c_str())));
        if (index == CB_ERR || index == CB_ERRSPACE) {
            if (storedStyle) HeapFree(GetProcessHeap(), 0, storedStyle);
            continue;
        }
        if (SendMessage(combo, CB_SETITEMDATA, index,
            reinterpret_cast<LPARAM>(storedStyle)) == CB_ERR) {
            HeapFree(GetProcessHeap(), 0, storedStyle);
            SendMessage(combo, CB_DELETESTRING, index, 0);
            continue;
        }
        if (!normalizedSelected.empty() &&
            NormalizeMsiStyleName(style) == normalizedSelected) {
            selectedIndex = index;
        }
    }

    if (selectedIndex == CB_ERR) selectedIndex = offIndex;
    if (selectedIndex != CB_ERR) SendMessage(combo, CB_SETCURSEL, selectedIndex, 0);
    EnableWindow(combo, !availableStyles.empty());
}

// The settings dialog remains usable during SDK recovery, but hardware target
// selection must wait until the engine has published a valid snapshot again.
// All other controls (including Run on Windows startup) are independent of the
// MSI SDK and deliberately remain available.
static void SetMsiHardwareControlsEnabled(HWND hDlg, bool sdkReady) {
    const bool controlEnabled = IsDlgButtonChecked(hDlg, IDC_CHK_CONTROL_MSI) == BST_CHECKED;
    HWND hGroup = GetDlgItem(hDlg, IDC_GRP_MSI);
    HWND hCheckbox = GetDlgItem(hDlg, IDC_CHK_CONTROL_MSI);
    if (hGroup) EnableWindow(hGroup, TRUE);
    if (hCheckbox) EnableWindow(hCheckbox, TRUE);
    for (int id : { IDC_LBL_DEVICE, IDC_LBL_AREA }) {
        HWND hCtrl = GetDlgItem(hDlg, id);
        if (hCtrl) EnableWindow(hCtrl, sdkReady && controlEnabled);
    }

    HWND hDevice = GetDlgItem(hDlg, IDC_COMBO_DEVICE);
    HWND hArea = GetDlgItem(hDlg, IDC_COMBO_AREA);
    if (hDevice) EnableWindow(hDevice, sdkReady && controlEnabled && SendMessage(hDevice, CB_GETCOUNT, 0, 0) > 1);
    if (hArea) EnableWindow(hArea, sdkReady && controlEnabled && SendMessage(hArea, CB_GETCOUNT, 0, 0) > 1);
}


// ============================================================================
// CORE MONITORING LOGIC
// ============================================================================

/**
 * Debug utility to dump all available LHM sensors to the log file
 */
static void LogAllLHMTemperatureSensors(const json& root) {
    Log("[MysticFight] --- DUMPING ALL LHM TEMPERATURE SENSORS ---");
    try {
        std::vector<std::pair<std::string, std::string>> sensors;
        CollectSensorsRecursive(root, sensors);

        if (sensors.empty()) {
            Log("[MysticFight] JSON parsed, but NO temperature sensors found.");
        }
        else {
            for (const auto& s : sensors) {
                const float val = FindSensorValueRecursive(root, s.second);
                const std::wstring name = Utf8ToWide(s.first);
                const std::wstring id = Utf8ToWide(s.second);

                wchar_t wBuf[LOG_BUFFER_SIZE];
                swprintf_s(wBuf, L"[HTTP] ID: %ls | Name: %ls | Value: %.1f",
                    id.c_str(), name.c_str(), val);

                _bstr_t logConverter(wBuf);
                Log(logConverter);
            }
        }
    }
    catch (const std::exception& e) {
        char buf[256];
        snprintf(buf, sizeof(buf), "[STD EXCEPTION] %s", e.what());
        Log(buf);
    }
    catch (...) {
        Log("[UNKNOWN CRITICAL ERROR] Something crashed inside the JSON parser.");
    }

    Log("[MysticFight] --- END OF HTTP DUMP ---");
}

static std::set<std::wstring> ConfiguredSensorIds(const Config& config) {
    std::set<std::wstring> ids;
    const auto add = [&](const ThermalScheme& scheme) {
        if (scheme.dataSource == ThermalDataSource::LibreHardwareMonitor &&
            !scheme.sensorId.empty()) ids.insert(scheme.sensorId);
    };

    if (config.useGeneralThermal) {
        add(config.generalThermal);
    }
    else {
        if (config.controlMsi) add(config.msiThermal);
        if (config.controlRazer) {
            const auto selected = ParseRazerDeviceIds(config.razerDeviceIds.c_str());
            if (selected.empty()) {
                // Legacy single-Razer profiles use General until their explicit
                // device key is migrated by the detection worker.
                add(config.generalThermal);
            }
            for (const auto& deviceKey : selected) {
                const auto scheme = config.razerThermals.find(deviceKey);
                add(scheme != config.razerThermals.end()
                    ? scheme->second : config.generalThermal);
            }
        }
    }
    // Preserve source-health monitoring even if the profile currently controls
    // no RGB target.
    if (ids.empty()) add(config.generalThermal);
    return ids;
}

static float TemperatureForSensor(const std::wstring& sensorId) {
    if (sensorId.empty()) return -1.0f;
    std::lock_guard<std::mutex> lock(g_temperatureMutex);
    const auto value = g_asyncTemperatures.find(sensorId);
    return value != g_asyncTemperatures.end() ? value->second : -1.0f;
}

static TemperatureSnapshot CaptureTemperatureSnapshot() {
    std::lock_guard<std::mutex> lock(g_temperatureMutex);
    return g_asyncTemperatures;
}

static void ClearTemperatureSnapshot() {
    std::lock_guard<std::mutex> lock(g_temperatureMutex);
    g_asyncTemperatures.clear();
}

static void NotifyRuntimeConfigChanges(const RuntimeConfigChanges& changes,
    const char* context, const int configVersion) {
    if (!changes.Any()) return;

    char message[224] = {};
    snprintf(message, sizeof(message),
        "[Config] %s version=%d sensor=%s MSI=%s Razer=%s",
        context, configVersion,
        (changes.sensorInputs || changes.sensorTiming) ? "changed" : "unchanged",
        changes.msi ? "changed" : "unchanged",
        changes.razer ? "changed" : "unchanged");
    Log(message);

    if ((changes.sensorInputs || changes.sensorTiming) && g_hSensorEvent) {
        SetEvent(g_hSensorEvent);
    }
    if (changes.msi && g_hEngineEvent) SetEvent(g_hEngineEvent);
    if (changes.razer && g_hRazerEvent) SetEvent(g_hRazerEvent);
}

static float TemperatureFromSnapshot(const TemperatureSnapshot& snapshot,
    const std::wstring& sensorId) {
    const auto value = snapshot.find(sensorId);
    return value != snapshot.end() ? value->second : -1.0f;
}

static bool SensorTemperatureChanged(const TemperatureSnapshot& before,
    const TemperatureSnapshot& after, const ThermalScheme& scheme) {
    return TemperatureFromSnapshot(before, scheme.sensorId) !=
        TemperatureFromSnapshot(after, scheme.sensorId);
}

/**
 * Primary sensor polling function with state management
 */
static TemperatureSnapshot GetTemperaturesFast(int& sampledConfigVersion) {
    wchar_t localURL[256];
    std::set<std::wstring> sensorIds;
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        sampledConfigVersion = g_ConfigVersion.load();
        wcscpy_s(localURL, GetRuntimeCfgSafe().webServerUrl);
        sensorIds = ConfiguredSensorIds(GetRuntimeCfgSafe());
    }

    ULONGLONG currentTime = GetTickCount64();
    if (g_activeSource == DataSource::Searching) {
        if (currentTime - g_lastDataSourceSearchRetry <= LHM_RETRY_DELAY_MS) return {};
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        if (sampledConfigVersion != g_ConfigVersion.load()) return {};
        g_lastDataSourceSearchRetry = currentTime;
    }

    std::string jsonStr = FetchLHMJson(localURL, HTTP_NORMAL_TIMEOUT);

    if (jsonStr.empty()) {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        if (sampledConfigVersion != g_ConfigVersion.load()) return {};
        if (g_activeSource == DataSource::HTTP) {
            g_httpConnectionDrops++;
            if (g_httpConnectionDrops >= 2) {
                Log("[MysticFight] Connection lost. Triggering SEARCH mode.");
                g_activeSource = DataSource::Searching;
                g_msiSearchFallbackActive = true;
                g_pendingStyleChange = true;
                g_httpConnectionDrops = 0;
                SetEvent(g_hSensorEvent);
            }
        }
        return {};
    }

    json root;
    TemperatureSnapshot temperatures;
    try {
        root = json::parse(jsonStr);
        std::map<std::string, std::wstring> requested;
        for (const auto& sensorId : sensorIds) {
            const std::string utf8Id = WideToUtf8(sensorId);
            if (!utf8Id.empty()) requested.emplace(utf8Id, sensorId);
        }
        CollectRequestedSensorValues(root, requested, temperatures);
    }
    catch (const json::parse_error& e) {
        char message[256] = {};
        snprintf(message, sizeof(message), "[JSON Error] %s", e.what());
        Log(message);
        return {};
    }
    catch (const std::exception& e) {
        char message[256] = {};
        snprintf(message, sizeof(message), "[Sensor Error] %s", e.what());
        Log(message);
        return {};
    }

    bool sourceDetected = false;
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        if (sampledConfigVersion != g_ConfigVersion.load()) return {};
        if (g_activeSource == DataSource::Searching) {
            g_activeSource = DataSource::HTTP;
            g_msiSearchFallbackActive = false;
            g_pendingStyleChange = true;
            sourceDetected = true;
        }
        g_httpConnectionDrops = 0;
    }
    if (sourceDetected) {
        Log("[MysticFight] LHM HTTP Data Source detected");
        // Reuse the already downloaded and parsed document: detection logging
        // must not create a second HTTP request.
        LogAllLHMTemperatureSensors(root);
    }
    return temperatures;
}

/**
 * Secondary thread dedicated to network/sensor polling
 */
static void SensorThread() {
    while (g_Running) {
        const DataSource sourceBeforeSample = g_activeSource.load();
        int sampledConfigVersion = -1;
        TemperatureSnapshot sampledTemperatures = GetTemperaturesFast(sampledConfigVersion);
        Config activeConfig;
        bool publishSample = false;
        TemperatureSnapshot previousTemperatures;
        {
            // Config writers use the same mutex while advancing the version.
            // Keep validation and publication in one critical section: otherwise
            // a writer could advance the version after this check but before the
            // temperature map is replaced, allowing a stale HTTP result back in.
            std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
            if (sampledConfigVersion == g_ConfigVersion.load()) {
                activeConfig = GetRuntimeCfgSafe();
                std::lock_guard<std::mutex> temperatureLock(g_temperatureMutex);
                previousTemperatures = std::move(g_asyncTemperatures);
                g_asyncTemperatures = sampledTemperatures;
                publishSample = true;
            }
        }
        const bool sourceChanged = sourceBeforeSample != g_activeSource.load();
        if (publishSample && g_LedsEnabled.load()) {
            const ThermalScheme& msiScheme = activeConfig.useGeneralThermal
                ? activeConfig.generalThermal : activeConfig.msiThermal;
            const bool msiChanged = activeConfig.controlMsi &&
                SensorTemperatureChanged(previousTemperatures,
                    sampledTemperatures, msiScheme);
            bool razerChanged = false;
            if (activeConfig.controlRazer) {
                const auto selected = ParseRazerDeviceIds(
                    activeConfig.razerDeviceIds.c_str());
                if (selected.empty()) {
                    razerChanged = SensorTemperatureChanged(previousTemperatures,
                        sampledTemperatures, activeConfig.generalThermal);
                }
                for (const auto& deviceKey : selected) {
                    const auto scheme = activeConfig.razerThermals.find(deviceKey);
                    const ThermalScheme& thermal = scheme != activeConfig.razerThermals.end()
                        ? scheme->second : activeConfig.generalThermal;
                    razerChanged = razerChanged || SensorTemperatureChanged(
                        previousTemperatures, sampledTemperatures, thermal);
                }
            }
            // Workers are event-driven while stable; wake only the consumer
            // whose selected sensor changed. Event coalescing is intentional.
            if ((msiChanged || sourceChanged) && activeConfig.controlMsi &&
                g_hEngineEvent) SetEvent(g_hEngineEvent);
            if ((razerChanged || sourceChanged) && activeConfig.controlRazer &&
                g_hRazerEvent) SetEvent(g_hRazerEvent);
        }

        DWORD waitMs = (DWORD)SENSOR_LOOP_OFF_DELAY_MS;

        if (g_LedsEnabled) {
            std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
            waitMs = (DWORD)g_RuntimeGlobal.sensorUpdateMS;
        }

        WaitForSingleObject(g_hSensorEvent, waitMs);
    }
}

static void forceLEDRefresh() {
    lastTemp = -1.0f;
    currR = 0.0f; currG = 0.0f; currB = 0.0f;
    lastR = RGB_LED_REFRESH; lastG = RGB_LED_REFRESH; lastB = RGB_LED_REFRESH;
}

/**
 * Extracts MSI SDK DLL from resources if not present locally
 */
static bool ExtractMSIDLL() {
    wchar_t szPath[MAX_PATH];
    GetModuleFileNameW(NULL, szPath, MAX_PATH);
    wchar_t* lastSlash = wcsrchr(szPath, L'\\');
    if (lastSlash) *(lastSlash + 1) = L'\0';

    std::wstring dllPath = std::wstring(szPath) + L"MysticLight_SDK.dll";
    if (GetFileAttributesW(dllPath.c_str()) != INVALID_FILE_ATTRIBUTES) return true;

    HMODULE hModule = GetModuleHandle(NULL);
    HRSRC hRes = FindResourceW(hModule, (LPCWSTR)MAKEINTRESOURCE(IDR_MSI_DLL), L"BINARY");
    if (!hRes) return false;

    HGLOBAL hData = LoadResource(hModule, hRes);
    DWORD size = SizeofResource(hModule, hRes);
    if (!hData || size == 0) return false;
    void* pData = LockResource(hData);
    if (!pData) return false;

    HANDLE hFile = CreateFileW(dllPath.c_str(), GENERIC_WRITE, 0, NULL, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
    if (hFile == INVALID_HANDLE_VALUE) return false;

    DWORD written = 0;
    bool success = WriteFile(hFile, pData, size, &written, NULL) && written == size;
    CloseHandle(hFile);

    // Do not leave a partial DLL that a later run would mistake for a valid one.
    if (!success) DeleteFileW(dllPath.c_str());

    return success;
}

static void SwitchActiveProfile(HWND hWnd, int index) {
    wchar_t profileLabel[64] = {};
    RuntimeConfigChanges runtimeChanges;
    int runtimeVersion = g_ConfigVersion.load();
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        if (index < 0 || index >= static_cast<int>(g_Global.profiles.size())) return;
        if (index == g_Global.activeProfileIndex) return;
        g_Global.activeProfileIndex = index;
        wcscpy_s(profileLabel, g_Global.profiles[index].label);
        runtimeChanges = CompareRuntimeConfig(g_RuntimeGlobal, g_Global);
        g_RuntimeGlobal = g_Global;
        if (runtimeChanges.Any()) {
            if (runtimeChanges.sensorInputs) ClearTemperatureSnapshot();
            runtimeVersion = ++g_ConfigVersion;
        }
        // A profile change is not a data-source failure. Preserve the latest
        // immutable sample so a shared sensor can render immediately; if the
        // new sensor is different, the workers hold the current output until
        // SensorThread publishes its version-checked sample.
        if (runtimeChanges.sensorInputs &&
            g_activeSource.load() == DataSource::Searching) {
            g_lastDataSourceSearchRetry = 0;
        }
    }

    SaveSettings();
    NotifyRuntimeConfigChanges(runtimeChanges,
        "active profile switched", runtimeVersion);

    wchar_t msg[128];
    swprintf_s(msg, T(STR_NOTIF_SWITCHED), profileLabel);
    ShowNotification(hWnd, L"MysticFight", msg);
}

HICON CreateGrayscaleIcon(HICON hIcon) {
    ICONINFO iconInfo;
    if (!GetIconInfo(hIcon, &iconInfo)) return NULL;

    BITMAP bmp;
    GetObject(iconInfo.hbmColor, sizeof(BITMAP), &bmp);

    // Forzamos a que sea 32 bits para no perder la transparencia
    BITMAPINFO bmi = { 0 };
    bmi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bmi.bmiHeader.biWidth = bmp.bmWidth;
    bmi.bmiHeader.biHeight = bmp.bmHeight;
    bmi.bmiHeader.biPlanes = 1;
    bmi.bmiHeader.biBitCount = 32;
    bmi.bmiHeader.biCompression = BI_RGB;

    std::vector<DWORD> pixels(bmp.bmWidth * bmp.bmHeight);
    HDC hdc = GetDC(NULL);

    // Extraer píxeles
    GetDIBits(hdc, iconInfo.hbmColor, 0, bmp.bmHeight, pixels.data(), &bmi, DIB_RGB_COLORS);

    for (auto& pixel : pixels) {
        BYTE a = (pixel >> 24) & 0xFF; // Preservar transparencia
        BYTE r = (pixel >> 16) & 0xFF;
        BYTE g = (pixel >> 8) & 0xFF;
        BYTE b = pixel & 0xFF;

        // Fórmula de luminancia para un gris natural
        BYTE gray = (BYTE)(0.299f * r + 0.587f * g + 0.114f * b);

        // Recomponer el pixel: A R G B
        pixel = (a << 24) | (gray << 16) | (gray << 8) | gray;
    }

    // Devolver los píxeles al bitmap de color de la estructura iconInfo
    SetDIBits(hdc, iconInfo.hbmColor, 0, bmp.bmHeight, pixels.data(), &bmi, DIB_RGB_COLORS);
    ReleaseDC(NULL, hdc);

    // Crear el nuevo icono a partir de la info modificada
    HICON hGrayIcon = CreateIconIndirect(&iconInfo);

    // Limpieza de recursos temporales de GetIconInfo
    DeleteObject(iconInfo.hbmColor);
    DeleteObject(iconInfo.hbmMask);

    return hGrayIcon;
}


// ============================================================================
// WINDOW PROCEDURES & UI SUBCLASSING
// ============================================================================

WNDPROC oldEditProc;
static COLORREF g_CustomColors[16] = { 0 };
static HFONT g_selectedTabFont = nullptr;
static HFONT g_addProfileTabFont = nullptr;

static void CreateSettingsTabFonts(HWND hDlg) {
    if (g_selectedTabFont) {
        DeleteObject(g_selectedTabFont);
        g_selectedTabFont = nullptr;
    }
    if (g_addProfileTabFont) {
        DeleteObject(g_addProfileTabFont);
        g_addProfileTabFont = nullptr;
    }
    const HFONT dialogFont = reinterpret_cast<HFONT>(
        SendMessageW(hDlg, WM_GETFONT, 0, 0));
    LOGFONTW font = {};
    if (dialogFont && GetObjectW(dialogFont, sizeof(font), &font) == sizeof(font)) {
        LOGFONTW selectedFont = font;
        selectedFont.lfWeight = FW_BOLD;
        g_selectedTabFont = CreateFontIndirectW(&selectedFont);

        // Firefox-style compact add tab: keep the native tab visuals and hit
        // testing while making the language-neutral plus clearly prominent.
        // Windows still owns the text layout, so the glyph remains centred.
        LOGFONTW addProfileFont = font;
        addProfileFont.lfHeight = MulDiv(addProfileFont.lfHeight, 3, 2);
        addProfileFont.lfWeight = FW_SEMIBOLD;
        g_addProfileTabFont = CreateFontIndirectW(&addProfileFont);
    }
}

/**
 * Subclass for Color Edit boxes to trigger standard Color Picker
 */
LRESULT CALLBACK ColorEditSubclassProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam) {
    if (uMsg == WM_LBUTTONUP) {
        CHOOSECOLOR cc = { 0 };
        cc.lStructSize = sizeof(cc);
        cc.hwndOwner = GetParent(hWnd);
        cc.lpCustColors = g_CustomColors;
        cc.Flags = CC_RGBINIT | CC_FULLOPEN | CC_ANYCOLOR;

        wchar_t buf[10];
        GetWindowTextW(hWnd, buf, 10);
        if (IsValidHex(buf)) {
            cc.rgbResult = HexToColor(buf);
        }

        if (ChooseColor(&cc)) {
            wchar_t newHex[10];
            ColorToHex(cc.rgbResult, newHex, 10);
            SetWindowTextW(hWnd, newHex);
            SendMessage(GetParent(hWnd), WM_COMMAND, MAKEWPARAM(GetDlgCtrlID(hWnd), EN_CHANGE), (LPARAM)hWnd);
        }
    }
    return CallWindowProc(oldEditProc, hWnd, uMsg, wParam, lParam);
}

// Settings dialog layers, selected by the active tab.
enum DlgLayer { LAYER_PROFILE = 0, LAYER_SHORTCUTS = 1, LAYER_ADVANCED = 2 };

// Profile tabs are followed by '+', Shortcuts and Advanced.
static DlgLayer LayerForTab(int tab) {
    if (tab == ShortcutsTabIndex()) return LAYER_SHORTCUTS;
    if (tab == AdvancedTabIndex()) return LAYER_ADVANCED;
    return LAYER_PROFILE;
}

static bool HasFactoryProfileLabel(const Config& profile, const int index) {
    for (int language = 0; language < LANG_COUNT; ++language) {
        wchar_t defaultLabel[64] = {};
        swprintf_s(defaultLabel, TR[language][STR_DEFAULT_PROFILE], index + 1);
        if (wcscmp(profile.label, defaultLabel) == 0) return true;
    }
    return false;
}

static Config CreateBlankProfile(const GlobalConfig& source, const int index,
    const int language) {
    Config profile;
    wcscpy_s(profile.targetDevice, DEF_DEVICE_TYPE);
    wcscpy_s(profile.webServerUrl, source.lhmServerUrl);
    if (!source.profiles.empty()) {
        const int sourceIndex = (std::clamp)(source.activeProfileIndex, 0,
            static_cast<int>(source.profiles.size()) - 1);
        profile.generalThermal.sensorId =
            source.profiles[sourceIndex].generalThermal.sensorId;
        profile.msiThermal.sensorId = profile.generalThermal.sensorId;
    }
    const int safeLanguage = language >= 0 && language < LANG_COUNT ? language : LANG_EN;
    swprintf_s(profile.label, TR[safeLanguage][STR_DEFAULT_PROFILE], index + 1);
    // New profiles are intentionally opt-in: no MSI or Razer controller is
    // selected until the user explicitly enables it.
    profile.controlMsi = false;
    profile.controlRazer = false;
    return profile;
}

static bool DeleteProfileAt(GlobalConfig& config, const int index,
    const int language) {
    if (config.profiles.size() <= 1 || index < 0 ||
        index >= static_cast<int>(config.profiles.size())) {
        return false;
    }

    std::vector<bool> factoryLabels;
    factoryLabels.reserve(config.profiles.size());
    for (int i = 0; i < static_cast<int>(config.profiles.size()); ++i) {
        factoryLabels.push_back(HasFactoryProfileLabel(config.profiles[i], i));
    }
    const bool deletedActive = config.activeProfileIndex == index;
    config.profiles.erase(config.profiles.begin() + index);
    if (index < static_cast<int>(config.hotkeys.profiles.size())) {
        config.hotkeys.profiles.erase(config.hotkeys.profiles.begin() + index);
    }
    config.hotkeys.profiles.resize(config.profiles.size(), 0);
    if (config.activeProfileIndex > index) --config.activeProfileIndex;
    else if (deletedActive) {
        config.activeProfileIndex = (std::min)(index,
            static_cast<int>(config.profiles.size()) - 1);
    }

    // Keep automatically named profiles aligned with their new positions;
    // custom labels are never modified.
    const int safeLanguage = language >= 0 && language < LANG_COUNT ? language : LANG_EN;
    for (int i = index; i < static_cast<int>(config.profiles.size()); ++i) {
        if (factoryLabels[i + 1]) {
            swprintf_s(config.profiles[i].label,
                TR[safeLanguage][STR_DEFAULT_PROFILE], i + 1);
        }
    }
    return true;
}

static void SelectSettingsTab(HWND hDlg, const int selectedTab,
    const bool resetProfileViewport = false) {
    HWND profileTabs = GetDlgItem(hDlg, IDC_TAB_PROFILES);
    HWND actionTabs = GetDlgItem(hDlg, IDC_TAB_SETTINGS_ACTIONS);
    if (!profileTabs || !actionTabs) return;

    const bool isAddProfileTab = selectedTab >= 0 &&
        selectedTab == AddProfileTabIndex();
    if (IsProfileIndex(selectedTab) || isAddProfileTab) {
        // Starting at the first tab and then selecting the target makes the
        // native control reveal the target at the right-hand edge instead of
        // leaving it alone at the left after a complete rebuild.
        if (resetProfileViewport && selectedTab > 0) {
            TabCtrl_SetCurSel(profileTabs, -1);
            TabCtrl_SetCurSel(profileTabs, 0);
        }
        TabCtrl_SetCurSel(profileTabs, selectedTab);
        TabCtrl_SetCurSel(actionTabs, -1);
    }
    else {
        TabCtrl_SetCurSel(profileTabs, -1);
        TabCtrl_SetCurSel(actionTabs, ActionTabFromLogicalTab(selectedTab));
    }

    InvalidateRect(profileTabs, nullptr, TRUE);
    InvalidateRect(actionTabs, nullptr, TRUE);
}

static int SelectedSettingsTab(HWND hDlg) {
    HWND profileTabs = GetDlgItem(hDlg, IDC_TAB_PROFILES);
    const int profileTab = profileTabs ? TabCtrl_GetCurSel(profileTabs) : -1;
    const bool isAddProfileTab = profileTab >= 0 &&
        profileTab == AddProfileTabIndex();
    if (IsProfileIndex(profileTab) || isAddProfileTab) {
        return profileTab;
    }

    HWND actionTabs = GetDlgItem(hDlg, IDC_TAB_SETTINGS_ACTIONS);
    return actionTabs
        ? LogicalTabFromActionTab(TabCtrl_GetCurSel(actionTabs))
        : -1;
}

// Keep the fixed Shortcuts/Advanced strip flush with the dialog's right
// margin and give every remaining pixel to the independently scrolling
// profile strip. Measuring the native tab items after insertion keeps the
// layout correct for both languages and for the dialog's current DPI.
static void LayoutSettingsTopTabs(HWND hDlg) {
    HWND profileTabs = GetDlgItem(hDlg, IDC_TAB_PROFILES);
    HWND actionTabs = GetDlgItem(hDlg, IDC_TAB_SETTINGS_ACTIONS);
    if (!profileTabs || !actionTabs) return;

    RECT dialogClient = {};
    RECT profileRect = {};
    RECT actionRect = {};
    if (!GetClientRect(hDlg, &dialogClient) ||
        !GetWindowRect(profileTabs, &profileRect) ||
        !GetWindowRect(actionTabs, &actionRect)) {
        return;
    }
    MapWindowPoints(HWND_DESKTOP, hDlg,
        reinterpret_cast<POINT*>(&profileRect), 2);
    MapWindowPoints(HWND_DESKTOP, hDlg,
        reinterpret_cast<POINT*>(&actionRect), 2);

    const int actionCount = TabCtrl_GetItemCount(actionTabs);
    RECT lastActionItem = {};
    if (actionCount <= 0 ||
        !TabCtrl_GetItemRect(actionTabs, actionCount - 1, &lastActionItem)) {
        return;
    }

    const int rightMargin = static_cast<int>(
        (std::max)(0L, dialogClient.right - actionRect.right));
    const int gap = static_cast<int>(
        (std::max)(0L, actionRect.left - profileRect.right));
    const int borderPadding = (std::max)(2, GetSystemMetrics(SM_CXEDGE) * 2);
    const int actionWidth = lastActionItem.right + borderPadding;
    const int actionLeft = dialogClient.right - rightMargin - actionWidth;
    const int profileWidth = actionLeft - gap - profileRect.left;
    if (profileWidth <= 0 || actionWidth <= 0) return;

    const UINT flags = SWP_NOACTIVATE | SWP_NOZORDER;
    SetWindowPos(profileTabs, nullptr, profileRect.left, profileRect.top,
        profileWidth, profileRect.bottom - profileRect.top, flags);
    SetWindowPos(actionTabs, nullptr, actionLeft, actionRect.top,
        actionWidth, actionRect.bottom - actionRect.top, flags);
}

static void RebuildProfileTabs(HWND hDlg, int selectedTab) {
    HWND profileTabs = GetDlgItem(hDlg, IDC_TAB_PROFILES);
    HWND actionTabs = GetDlgItem(hDlg, IDC_TAB_SETTINGS_ACTIONS);
    if (!profileTabs || !actionTabs) return;

    std::vector<std::wstring> labels;
    int activeIndex = 0;
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        labels.reserve(g_Global.profiles.size());
        for (const Config& profile : g_Global.profiles) labels.emplace_back(profile.label);
        activeIndex = g_Global.activeProfileIndex;
    }

    SendMessageW(profileTabs, WM_SETREDRAW, FALSE, 0);
    SendMessageW(actionTabs, WM_SETREDRAW, FALSE, 0);
    TabCtrl_DeleteAllItems(profileTabs);
    TabCtrl_DeleteAllItems(actionTabs);
    TCITEMW item = {};
    item.mask = TCIF_TEXT;
    for (int i = 0; i < static_cast<int>(labels.size()); ++i) {
        item.pszText = labels[i].data();
        TabCtrl_InsertItem(profileTabs, i, &item);
    }
    const bool canAddProfile = static_cast<int>(labels.size()) < MAX_PROFILE_COUNT;
    if (canAddProfile) {
        item.pszText = const_cast<wchar_t*>(T(STR_TAB_NEW_PROFILE));
        TabCtrl_InsertItem(profileTabs, static_cast<int>(labels.size()), &item);
    }
    item.pszText = const_cast<wchar_t*>(T(STR_TAB_SHORTCUTS));
    TabCtrl_InsertItem(actionTabs, 0, &item);
    item.pszText = const_cast<wchar_t*>(T(STR_TAB_ADVANCED));
    TabCtrl_InsertItem(actionTabs, 1, &item);
    LayoutSettingsTopTabs(hDlg);

    const int tabCount = static_cast<int>(labels.size()) +
        (canAddProfile ? 3 : 2);
    if (selectedTab < 0 || selectedTab >= tabCount ||
        (canAddProfile && selectedTab == static_cast<int>(labels.size()))) {
        selectedTab = (std::clamp)(activeIndex, 0,
            static_cast<int>(labels.size()) - 1);
    }
    SelectSettingsTab(hDlg, selectedTab, true);
    SendMessageW(profileTabs, WM_SETREDRAW, TRUE, 0);
    SendMessageW(actionTabs, WM_SETREDRAW, TRUE, 0);
    RedrawWindow(profileTabs, nullptr, nullptr,
        RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_UPDATENOW);
    RedrawWindow(actionTabs, nullptr, nullptr,
        RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_UPDATENOW);
}

static void UpdateDeleteProfileButton(HWND hDlg, const int currentTab) {
    EnableWindow(GetDlgItem(hDlg, IDC_BTN_DELETE_PROFILE),
        IsProfileIndex(currentTab));
}

// The dialog resource contains a fixed-height Razer subpanel. The ListView owns
// its vertical scrollbar, so detecting many devices never grows Settings. The
// dialog itself also remains fixed-size while switching tabs or detection state.
static void UpdateRazerPanelLayout(HWND hDlg) {
    const bool anyDetected = g_razerAnyDetected.load();
    const int selectedTab = SelectedSettingsTab(hDlg);
    const bool profileLayer = IsProfileIndex(selectedTab);

    const bool initializeSelectionsFromProfile = g_razerUiDevices.empty() &&
        profileLayer && IsProfileIndex(selectedTab);
    std::set<std::wstring> pendingSelections;
    HWND list = GetDlgItem(hDlg, IDC_LIST_RAZER_DEVICES);
    if (list) {
        for (int i = 0; i < static_cast<int>(g_razerUiDevices.size()); ++i) {
            if (ListView_GetCheckState(list, i)) {
                pendingSelections.insert(g_razerUiDevices[i].device.deviceKey);
            }
        }
    }

    std::vector<RazerOrnataController::DetectedDevice> devices;
    {
        std::lock_guard<std::mutex> lock(g_razerDetectionMutex);
        devices = g_razerDetection.devices;
    }

    if (list) {
        g_razerListUpdating = true;
        ListView_DeleteAllItems(list);
        while (ListView_DeleteColumn(list, 0)) {}
        LVCOLUMNW column = {};
        column.mask = LVCF_WIDTH;
        RECT client = {};
        GetClientRect(list, &client);
        column.cx = (std::max)(80L,
            client.right - client.left - GetSystemMetrics(SM_CXVSCROLL) - 4);
        ListView_InsertColumn(list, 0, &column);
        constexpr DWORD listStyles = LVS_EX_CHECKBOXES | LVS_EX_FULLROWSELECT |
            LVS_EX_DOUBLEBUFFER | LVS_EX_INFOTIP | LVS_EX_LABELTIP;
        ListView_SetExtendedListViewStyleEx(list, listStyles, listStyles);

        g_razerUiDevices.clear();
        std::map<std::pair<std::wstring, std::uint16_t>, int> totals;
        for (const auto& device : devices) ++totals[{device.productName, device.productId}];
        std::map<std::pair<std::wstring, std::uint16_t>, int> ordinals;
        for (const auto& device : devices) {
            const auto identity = std::make_pair(device.productName, device.productId);
            const int ordinal = ++ordinals[identity];
            wchar_t label[512] = {};
            if (totals[identity] > 1) {
                swprintf_s(label, L"%ls #%d (PID 0x%04X)", device.productName.c_str(),
                    ordinal, device.productId);
            }
            else {
                swprintf_s(label, L"%ls (PID 0x%04X)", device.productName.c_str(),
                    device.productId);
            }

            const int itemIndex = static_cast<int>(g_razerUiDevices.size());
            g_razerUiDevices.push_back({ device });
            LVITEMW item = {};
            item.mask = LVIF_TEXT | LVIF_PARAM;
            item.iItem = itemIndex;
            item.pszText = label;
            item.lParam = itemIndex;
            ListView_InsertItem(list, &item);
            const bool checked = pendingSelections.contains(device.deviceKey);
            ListView_SetCheckState(list, itemIndex, checked ? TRUE : FALSE);
        }
        g_razerListUpdating = false;
        if (initializeSelectionsFromProfile) {
            std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
            LoadRazerSelectionsToUI(hDlg, g_Global.profiles[selectedTab]);
        }
    }

    const int razerControls[] = { IDC_GRP_RAZER, IDC_LIST_RAZER_DEVICES };
    for (int id : razerControls) {
        HWND control = GetDlgItem(hDlg, id);
        if (control) ShowWindow(control, anyDetected && profileLayer ? SW_SHOW : SW_HIDE);
    }
    const bool advancedRazerAvailable = !g_advancedRazerDeviceKey.empty();
    EnableWindow(GetDlgItem(hDlg, IDC_COMBO_RAZER_DEVICE),
        SendDlgItemMessage(hDlg, IDC_COMBO_RAZER_DEVICE, CB_GETCOUNT, 0, 0) > 0);
    for (int id : { IDC_LBL_ADV_RAZER, IDC_COMBO_RAZER_FPS,
        IDC_LBL_ADV_RAZER_RELEASE, IDC_COMBO_RAZER_RELEASE }) {
        HWND control = GetDlgItem(hDlg, id);
        if (control) EnableWindow(control, advancedRazerAvailable);
    }
}

static constexpr int PROFILE_HOTKEY_LABEL_IDS[PROFILE_HOTKEY_VISIBLE_ROWS] = {
    IDC_LBL_P1, IDC_LBL_P2, IDC_LBL_P3, IDC_LBL_P4, IDC_LBL_P5
};
static constexpr int PROFILE_HOTKEY_CONTROL_IDS[PROFILE_HOTKEY_VISIBLE_ROWS] = {
    IDC_HK_P1, IDC_HK_P2, IDC_HK_P3, IDC_HK_P4, IDC_HK_P5
};
static std::vector<WORD> g_settingsProfileHotkeys;
static int g_settingsHotkeyOffset = 0;
static HWND g_settingsHotkeyCaptureEditor = nullptr; // UI thread only

static bool IsSettingsHotkeyEditor(HWND hDlg, HWND hWnd) {
    if (!hWnd) return false;
    if (hWnd == GetDlgItem(hDlg, IDC_HK_TOGGLE)) return true;
    for (const int id : PROFILE_HOTKEY_CONTROL_IDS) {
        if (hWnd == GetDlgItem(hDlg, id)) return true;
    }
    return false;
}

static void SetSettingsHotkeyCaptureIndicator(HWND hDlg, HWND editor) {
    g_settingsHotkeyCaptureEditor = editor;
    HWND indicator = GetDlgItem(hDlg, IDC_LBL_HOTKEY_CAPTURE);
    if (indicator) ShowWindow(indicator, editor ? SW_SHOW : SW_HIDE);
}

static LRESULT CALLBACK SettingsHotkeySubclassProc(HWND hWnd, UINT message,
    WPARAM wParam, LPARAM lParam, UINT_PTR subclassId, DWORD_PTR referenceData) {
    HWND hDlg = reinterpret_cast<HWND>(referenceData);
    switch (message) {
    case WM_SETFOCUS:
        SetSettingsHotkeyCaptureIndicator(hDlg, hWnd);
        break;
    case WM_KILLFOCUS:
        if (g_settingsHotkeyCaptureEditor == hWnd) {
            SetSettingsHotkeyCaptureIndicator(hDlg, nullptr);
        }
        break;
    case WM_NCDESTROY:
        if (g_settingsHotkeyCaptureEditor == hWnd) {
            SetSettingsHotkeyCaptureIndicator(hDlg, nullptr);
        }
        RemoveWindowSubclass(hWnd, SettingsHotkeySubclassProc, subclassId);
        break;
    }
    return DefSubclassProc(hWnd, message, wParam, lParam);
}

static void InstallSettingsHotkeySubclasses(HWND hDlg) {
    SetWindowSubclass(GetDlgItem(hDlg, IDC_HK_TOGGLE),
        SettingsHotkeySubclassProc, 1, reinterpret_cast<DWORD_PTR>(hDlg));
    for (const int id : PROFILE_HOTKEY_CONTROL_IDS) {
        SetWindowSubclass(GetDlgItem(hDlg, id), SettingsHotkeySubclassProc,
            1, reinterpret_cast<DWORD_PTR>(hDlg));
    }
}

static void RemoveSettingsHotkeySubclasses(HWND hDlg) {
    RemoveWindowSubclass(GetDlgItem(hDlg, IDC_HK_TOGGLE),
        SettingsHotkeySubclassProc, 1);
    for (const int id : PROFILE_HOTKEY_CONTROL_IDS) {
        RemoveWindowSubclass(GetDlgItem(hDlg, id),
            SettingsHotkeySubclassProc, 1);
    }
    SetSettingsHotkeyCaptureIndicator(hDlg, nullptr);
}

static void CaptureVisibleProfileHotkeys(HWND hDlg) {
    for (int slot = 0; slot < PROFILE_HOTKEY_VISIBLE_ROWS; ++slot) {
        const int profileIndex = g_settingsHotkeyOffset + slot;
        if (profileIndex >= static_cast<int>(g_settingsProfileHotkeys.size())) break;
        g_settingsProfileHotkeys[profileIndex] = static_cast<WORD>(
            SendDlgItemMessageW(hDlg, PROFILE_HOTKEY_CONTROL_IDS[slot],
                HKM_GETHOTKEY, 0, 0));
    }
}

static void RefreshProfileHotkeyControls(HWND hDlg, const bool captureVisible) {
    if (captureVisible) CaptureVisibleProfileHotkeys(hDlg);

    // Use the same user-defined labels shown by the profile tabs.  Take a
    // snapshot under the config lock so a concurrent config refresh cannot
    // invalidate profile storage while the controls are being rebuilt.
    std::vector<std::wstring> profileLabels;
    {
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        profileLabels.reserve(g_Global.profiles.size());
        for (const Config& profile : g_Global.profiles) {
            profileLabels.emplace_back(profile.label);
        }
    }
    const int profileCount = static_cast<int>(profileLabels.size());
    g_settingsProfileHotkeys.resize(profileCount, 0);
    const int maxOffset = (std::max)(0,
        profileCount - PROFILE_HOTKEY_VISIBLE_ROWS);
    g_settingsHotkeyOffset = (std::clamp)(g_settingsHotkeyOffset, 0, maxOffset);

    SCROLLINFO scrollInfo = { sizeof(scrollInfo) };
    scrollInfo.fMask = SIF_RANGE | SIF_PAGE | SIF_POS;
    scrollInfo.nMin = 0;
    scrollInfo.nMax = (std::max)(0, profileCount - 1);
    scrollInfo.nPage = PROFILE_HOTKEY_VISIBLE_ROWS;
    scrollInfo.nPos = g_settingsHotkeyOffset;
    SetScrollInfo(GetDlgItem(hDlg, IDC_SCROLL_HOTKEY_PROFILES),
        SB_CTL, &scrollInfo, TRUE);

    for (int slot = 0; slot < PROFILE_HOTKEY_VISIBLE_ROWS; ++slot) {
        const int profileIndex = g_settingsHotkeyOffset + slot;
        const WORD hotkey = profileIndex < profileCount
            ? g_settingsProfileHotkeys[profileIndex]
            : 0;
        std::wstring label;
        if (profileIndex < profileCount) {
            label = profileLabels[profileIndex];
            label += L":";
        }
        SetDlgItemTextW(hDlg, PROFILE_HOTKEY_LABEL_IDS[slot], label.c_str());
        SendDlgItemMessageW(hDlg, PROFILE_HOTKEY_CONTROL_IDS[slot],
            HKM_SETHOTKEY, hotkey, 0);
    }
}

static void ScrollProfileHotkeys(HWND hDlg, const int requestedOffset) {
    CaptureVisibleProfileHotkeys(hDlg);
    const int maxOffset = (std::max)(0,
        static_cast<int>(g_settingsProfileHotkeys.size()) -
        PROFILE_HOTKEY_VISIBLE_ROWS);
    g_settingsHotkeyOffset = (std::clamp)(requestedOffset, 0, maxOffset);
    RefreshProfileHotkeyControls(hDlg, false);
}

/**
 * Swaps UI visibility between the Profile, Shortcuts and Advanced layers
 */
static void ShowSettingsLayer(HWND hDlg, DlgLayer layer) {
    const int profileCtrls[] = {
        IDC_GRP_RGB_DEVICES, IDC_GRP_MSI, IDC_GRP_RAZER, IDC_GRP_SOURCE,
        IDC_GRP_THRESHOLDS, IDC_FRAME_THERMAL_CONTENT, IDC_SEPARATOR_PROFILE,
        IDC_EDIT_LABEL, IDC_CHK_ACTIVE_PROFILE, IDC_BTN_DELETE_PROFILE,
        IDC_COMBO_DEVICE, IDC_COMBO_AREA,
        IDC_CHK_CONTROL_MSI, IDC_LIST_RAZER_DEVICES,
        IDC_CHK_USE_GENERAL_THERMAL, IDC_TAB_THERMAL_DEVICES,
        IDC_COMBO_DATA_SOURCE, IDC_SENSOR_ID, IDC_TEMP_LOW, IDC_TEMP_MED, IDC_TEMP_HIGH,
        IDC_HEX_LOW, IDC_HEX_MED, IDC_HEX_HIGH, IDC_BTN_RESET,
        IDC_LBL_PROFILE_NAME, IDC_LBL_DEVICE, IDC_LBL_AREA,
        IDC_LBL_LOW, IDC_LBL_MED, IDC_LBL_HIGH, IDC_LBL_C1, IDC_LBL_C2, IDC_LBL_C3,
        IDC_LBL_HEX1, IDC_LBL_HEX2, IDC_LBL_HEX3
    };

    const int shortcutCtrls[] = {
        IDC_GRP_SHORTCUTS, IDC_LBL_TOGGLE, IDC_HK_TOGGLE,
        IDC_BTN_RESET_SHORTCUTS
    };

    const int advancedCtrls[] = {
        IDC_GRP_ADVANCED, IDC_GRP_LIGHTING_CONTROLLERS, IDC_GRP_ADV_RAZER_CONTROLLER,
        IDC_LBL_ADV_SENSOR, IDC_COMBO_SENSOR_UPDATE,
        IDC_LBL_ADV_LED, IDC_LBL_ADV_MSI_FPS, IDC_COMBO_LED_FPS,
        IDC_LBL_ADV_SMOOTH, IDC_COMBO_SMOOTHING,
        IDC_COMBO_RAZER_DEVICE, IDC_LBL_ADV_RAZER, IDC_COMBO_RAZER_FPS,
        IDC_LBL_ADV_MSI_RELEASE, IDC_COMBO_MSI_RELEASE,
        IDC_LBL_ADV_RAZER_RELEASE, IDC_COMBO_RAZER_RELEASE,
        IDC_BTN_RESET_ADVANCED, IDC_GRP_DATA_SOURCES, IDC_LBL_LHM_SERVER, IDC_EDIT_LHM_SERVER,
        IDC_GRP_LANGUAGE, IDC_LBL_LANGUAGE, IDC_COMBO_LANGUAGE,
        IDC_CHK_UPDATE_STARTUP, IDC_BTN_CHECK_UPDATE, IDC_BTN_INSTALL_UPDATE, IDC_LBL_UPDATE_STATUS
    };

    const bool showShortcuts = layer == LAYER_SHORTCUTS;

    // A native HOTKEY_CLASS control captures ordinary keys while it owns the
    // keyboard focus. Move focus to the visible tab strip before disabling and
    // hiding the editors, so shortcut capture cannot remain active on another
    // Settings layer. Entering Shortcuts itself never focuses an editor.
    if (!showShortcuts && IsSettingsHotkeyEditor(hDlg, GetFocus())) {
        const int focusTarget = layer == LAYER_PROFILE
            ? IDC_TAB_PROFILES : IDC_TAB_SETTINGS_ACTIONS;
        SetFocus(GetDlgItem(hDlg, focusTarget));
    }
    if (!showShortcuts) SetSettingsHotkeyCaptureIndicator(hDlg, nullptr);

    for (int id : profileCtrls) {
        HWND h = GetDlgItem(hDlg, id);
        if (!h) continue;
        const bool isRazerControl = id == IDC_GRP_RAZER || id == IDC_LIST_RAZER_DEVICES;
        ShowWindow(h, layer == LAYER_PROFILE && (!isRazerControl || g_razerAnyDetected.load()) ? SW_SHOW : SW_HIDE);
    }
    for (int id : shortcutCtrls) {
        HWND h = GetDlgItem(hDlg, id);
        if (!h) continue;
        if (id == IDC_HK_TOGGLE) EnableWindow(h, showShortcuts);
        ShowWindow(h, showShortcuts ? SW_SHOW : SW_HIDE);
    }
    if (showShortcuts) RefreshProfileHotkeyControls(hDlg, false);
    const int visibleHotkeys = (std::max)(0, (std::min)(
        PROFILE_HOTKEY_VISIBLE_ROWS,
        static_cast<int>(g_settingsProfileHotkeys.size()) -
        g_settingsHotkeyOffset));
    for (int i = 0; i < PROFILE_HOTKEY_VISIBLE_ROWS; ++i) {
        const bool visible = showShortcuts && i < visibleHotkeys;
        ShowWindow(GetDlgItem(hDlg, PROFILE_HOTKEY_LABEL_IDS[i]),
            visible ? SW_SHOW : SW_HIDE);
        HWND editor = GetDlgItem(hDlg, PROFILE_HOTKEY_CONTROL_IDS[i]);
        EnableWindow(editor, visible);
        ShowWindow(editor, visible ? SW_SHOW : SW_HIDE);
    }
    ShowWindow(GetDlgItem(hDlg, IDC_SCROLL_HOTKEY_PROFILES),
        showShortcuts &&
        static_cast<int>(g_settingsProfileHotkeys.size()) >
        PROFILE_HOTKEY_VISIBLE_ROWS ? SW_SHOW : SW_HIDE);
    ShowWindow(GetDlgItem(hDlg, IDC_LBL_HOTKEY_CAPTURE),
        showShortcuts && g_settingsHotkeyCaptureEditor ? SW_SHOW : SW_HIDE);
    for (int id : advancedCtrls) { HWND h = GetDlgItem(hDlg, id); if (h) ShowWindow(h, layer == LAYER_ADVANCED ? SW_SHOW : SW_HIDE); }
}

/**
 * Applies the active-language strings to every static/label/button in the
 * settings dialog. Safe to call at any time (also used for live switching).
 */
static void ApplyDialogTranslations(HWND hDlg) {
    // Profile layer
    SetDlgItemTextW(hDlg, IDC_LBL_PROFILE_NAME, T(STR_LBL_PROFILE_NAME));
    SetDlgItemTextW(hDlg, IDC_CHK_ACTIVE_PROFILE, T(STR_CHK_ACTIVE));
    SetDlgItemTextW(hDlg, IDC_BTN_DELETE_PROFILE, T(STR_BTN_DELETE_PROFILE));
    SetDlgItemTextW(hDlg, IDC_GRP_RGB_DEVICES, T(STR_GRP_RGB_DEVICES));
    SetDlgItemTextW(hDlg, IDC_GRP_MSI, T(STR_GRP_MSI));
    SetDlgItemTextW(hDlg, IDC_CHK_CONTROL_MSI, T(STR_CHK_CONTROL_MSI));
    SetDlgItemTextW(hDlg, IDC_LBL_DEVICE, T(STR_LBL_DEVICE));
    SetDlgItemTextW(hDlg, IDC_LBL_AREA, T(STR_LBL_AREA));
    SetDlgItemTextW(hDlg, IDC_GRP_RAZER, T(STR_GRP_RAZER));
    SetDlgItemTextW(hDlg, IDC_GRP_SOURCE, T(STR_GRP_SOURCE));
    SetDlgItemTextW(hDlg, IDC_GRP_THRESHOLDS, T(STR_GRP_THRESHOLDS));
    SetDlgItemTextW(hDlg, IDC_CHK_USE_GENERAL_THERMAL,
        T(STR_CHK_USE_GENERAL_THERMAL));
    SetDlgItemTextW(hDlg, IDC_LBL_LOW, T(STR_LBL_LOW));
    SetDlgItemTextW(hDlg, IDC_LBL_MED, T(STR_LBL_MED));
    SetDlgItemTextW(hDlg, IDC_LBL_HIGH, T(STR_LBL_HIGH));
    SetDlgItemTextW(hDlg, IDC_LBL_HEX1, T(STR_LBL_COLOR_HEX));
    SetDlgItemTextW(hDlg, IDC_LBL_HEX2, T(STR_LBL_COLOR_HEX));
    SetDlgItemTextW(hDlg, IDC_LBL_HEX3, T(STR_LBL_COLOR_HEX));
    SetDlgItemTextW(hDlg, IDC_BTN_RESET, T(STR_BTN_RESET_SCHEME));

    // Advanced layer
    SetDlgItemTextW(hDlg, IDC_GRP_ADVANCED, T(STR_GRP_ADVANCED));
    SetDlgItemTextW(hDlg, IDC_GRP_LIGHTING_CONTROLLERS, L"MSI");
    SetDlgItemTextW(hDlg, IDC_GRP_ADV_RAZER_CONTROLLER, L"Razer");
    SetDlgItemTextW(hDlg, IDC_LBL_ADV_SENSOR, T(STR_LBL_ADV_SENSOR));
    UpdateAdvancedMsiDeviceLabel(hDlg);
    SetDlgItemTextW(hDlg, IDC_LBL_ADV_MSI_FPS, T(STR_LBL_ADV_RAZER));
    SetDlgItemTextW(hDlg, IDC_LBL_ADV_RAZER, T(STR_LBL_ADV_RAZER));
    SetDlgItemTextW(hDlg, IDC_LBL_ADV_SMOOTH, T(STR_LBL_ADV_SMOOTH));
    SetDlgItemTextW(hDlg, IDC_LBL_ADV_MSI_RELEASE, T(STR_LBL_ADV_RELEASE));
    SetDlgItemTextW(hDlg, IDC_LBL_ADV_RAZER_RELEASE, T(STR_LBL_ADV_RELEASE));
    SetDlgItemTextW(hDlg, IDC_BTN_RESET_ADVANCED, T(STR_BTN_RESET_DEFAULTS));
    SetDlgItemTextW(hDlg, IDC_GRP_DATA_SOURCES, T(STR_GRP_DATA_SOURCES));
    SetDlgItemTextW(hDlg, IDC_LBL_LHM_SERVER, T(STR_LBL_LHM_SERVER));
    SetDlgItemTextW(hDlg, IDC_GRP_LANGUAGE, T(STR_GRP_LANGUAGE));
    SetDlgItemTextW(hDlg, IDC_LBL_LANGUAGE, T(STR_LBL_LANGUAGE));
    SetDlgItemTextW(hDlg, IDC_CHK_UPDATE_STARTUP, T(STR_CHECK_UPDATE_STARTUP));
    SetDlgItemTextW(hDlg, IDC_BTN_CHECK_UPDATE, T(STR_CHECK_UPDATE_NOW));
    SetDlgItemTextW(hDlg, IDC_BTN_INSTALL_UPDATE, T(STR_INSTALL_UPDATE));
    RefreshUpdateControls(hDlg);

    // Shortcuts layer
    SetDlgItemTextW(hDlg, IDC_GRP_SHORTCUTS, T(STR_GRP_SHORTCUTS));
    SetDlgItemTextW(hDlg, IDC_LBL_TOGGLE, T(STR_LBL_TOGGLE));
    SetDlgItemTextW(hDlg, IDC_LBL_HOTKEY_CAPTURE,
        T(STR_LBL_HOTKEY_CAPTURE));
    RefreshProfileHotkeyControls(hDlg, false);
    SetDlgItemTextW(hDlg, IDC_BTN_RESET_SHORTCUTS, T(STR_BTN_RESET_HOTKEYS));

    // Bottom bar
    SetDlgItemTextW(hDlg, IDC_CHK_STARTUP, T(STR_CHK_STARTUP));
    SetDlgItemTextW(hDlg, IDC_CHK_NOTIFICATIONS, T(STR_CHK_NOTIFICATIONS));
    SetDlgItemTextW(hDlg, IDOK, T(STR_BTN_SAVE));
    SetDlgItemTextW(hDlg, IDCANCEL, T(STR_BTN_CANCEL));

    // The add tab belongs to the profile strip; the fixed action strip only
    // contains Shortcuts and Advanced. Profile tabs keep their user labels.
    HWND hProfileTabs = GetDlgItem(hDlg, IDC_TAB_PROFILES);
    HWND hActionTabs = GetDlgItem(hDlg, IDC_TAB_SETTINGS_ACTIONS);
    TCITEMW tie = { 0 }; tie.mask = TCIF_TEXT;
    if (hProfileTabs && CanAddProfile()) {
        tie.pszText = const_cast<wchar_t*>(T(STR_TAB_NEW_PROFILE));
        SendMessage(hProfileTabs, TCM_SETITEMW, ProfileCount(), (LPARAM)&tie);
    }
    if (hActionTabs) {
        tie.pszText = (LPWSTR)T(STR_TAB_SHORTCUTS);
        SendMessage(hActionTabs, TCM_SETITEMW, 0, (LPARAM)&tie);
        tie.pszText = (LPWSTR)T(STR_TAB_ADVANCED);
        SendMessage(hActionTabs, TCM_SETITEMW, 1, (LPARAM)&tie);

        // Re-localize profile tabs still using a factory default name ("Profile N"
        // / "Perfil N" in any language) so a live language change updates them too.
        // User-named profiles are left untouched. The language combo lives on the
        // Advanced tab, so no profile label is being edited when we get here.
        std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
        for (int i = 0; i < static_cast<int>(g_Global.profiles.size()); i++) {
            Config& p = g_Global.profiles[i];
            bool isDefault = false;
            for (int l = 0; l < LANG_COUNT; l++) {
                wchar_t langDef[64]; swprintf_s(langDef, TR[l][STR_DEFAULT_PROFILE], i + 1);
                if (wcscmp(p.label, langDef) == 0) { isDefault = true; break; }
            }
            if (!isDefault) continue;
            swprintf_s(p.label, T(STR_DEFAULT_PROFILE), i + 1);
            tie.pszText = p.label;
            SendDlgItemMessageW(hDlg, IDC_TAB_PROFILES,
                TCM_SETITEMW, i, (LPARAM)&tie);
        }
        LayoutSettingsTopTabs(hDlg);
    }

    // Smoothing combo values are words -> translate (preserving selection)
    HWND hSmooth = GetDlgItem(hDlg, IDC_COMBO_SMOOTHING);
    int sel = (int)SendMessage(hSmooth, CB_GETCURSEL, 0, 0);
    SendMessage(hSmooth, CB_RESETCONTENT, 0, 0);
    SendMessage(hSmooth, CB_ADDSTRING, 0, (LPARAM)T(STR_SMOOTH_DISABLED));
    SendMessage(hSmooth, CB_ADDSTRING, 0, (LPARAM)T(STR_SMOOTH_SLOW));
    SendMessage(hSmooth, CB_ADDSTRING, 0, (LPARAM)T(STR_SMOOTH_NORMAL));
    SendMessage(hSmooth, CB_ADDSTRING, 0, (LPARAM)T(STR_SMOOTH_FAST));
    if (sel >= 0) SendMessage(hSmooth, CB_SETCURSEL, sel, 0);

    PopulateMsiReleaseCombo(hDlg);

    auto translateRazerReleaseCombo = [&](const StrId animatedLabel) {
        HWND combo = GetDlgItem(hDlg, IDC_COMBO_RAZER_RELEASE);
        const int selection = static_cast<int>(SendMessage(combo, CB_GETCURSEL, 0, 0));
        SendMessage(combo, CB_RESETCONTENT, 0, 0);
        SendMessage(combo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(T(STR_RELEASE_OFF)));
        SendMessage(combo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(T(animatedLabel)));
        if (selection >= 0) SendMessage(combo, CB_SETCURSEL, selection, 0);
    };
    translateRazerReleaseCombo(STR_RELEASE_RAZER_SPECTRUM);
}

static bool ValidateHotkeys(HWND hDlg) {
    CaptureVisibleProfileHotkeys(hDlg);
    std::vector<WORD> keys;
    keys.reserve(g_settingsProfileHotkeys.size() + 1);
    keys.push_back(static_cast<WORD>(SendDlgItemMessageW(
        hDlg, IDC_HK_TOGGLE, HKM_GETHOTKEY, 0, 0)));
    keys.insert(keys.end(), g_settingsProfileHotkeys.begin(),
        g_settingsProfileHotkeys.end());

    for (int i = 0; i < static_cast<int>(keys.size()); ++i) {
        if (LOBYTE(keys[i]) == 0) continue;
        for (int j = i + 1; j < static_cast<int>(keys.size()); ++j) {
            if (keys[i] == keys[j]) {
                MessageBoxW(hDlg, T(STR_MSG_DUP_HOTKEY), T(STR_MSG_ERROR_TITLE), MB_ICONWARNING);
                return false;
            }
        }
    }
    return true;
}

static void SaveHotkeysFromUI(HWND hDlg) {
    CaptureVisibleProfileHotkeys(hDlg);
    g_Global.hotkeys.toggleLEDs = static_cast<WORD>(SendDlgItemMessageW(
        hDlg, IDC_HK_TOGGLE, HKM_GETHOTKEY, 0, 0));
    g_Global.hotkeys.profiles = g_settingsProfileHotkeys;
    g_Global.hotkeys.profiles.resize(g_Global.profiles.size(), 0);
}

/**
 * Main Settings Dialog Procedure
 */
INT_PTR CALLBACK SettingsDlgProc(HWND hDlg, UINT message, WPARAM wParam, LPARAM lParam) {
    static HBRUSH hBrushLow = NULL, hBrushMed = NULL, hBrushHigh = NULL;
    static int s_currentTab = 0;
    static int s_tempActiveIndex = 0;
    static int s_langSnapshot = LANG_EN;
    static GlobalConfig s_snapshot;

    switch (message) {
    case WM_DRAWITEM: {
        const auto draw = reinterpret_cast<const DRAWITEMSTRUCT*>(lParam);
        if (!draw || draw->CtlID != IDC_BTN_DELETE_PROFILE) break;
        const int savedDc = SaveDC(draw->hDC);

        const bool enabled = (draw->itemState & ODS_DISABLED) == 0;
        const bool pressed = (draw->itemState & ODS_SELECTED) != 0;
        const COLORREF background = !enabled ? RGB(160, 160, 160)
            : pressed ? RGB(145, 26, 26) : RGB(196, 43, 43);
        HBRUSH fill = CreateSolidBrush(background);
        FillRect(draw->hDC, &draw->rcItem, fill);
        DeleteObject(fill);
        FrameRect(draw->hDC, &draw->rcItem,
            reinterpret_cast<HBRUSH>(GetStockObject(BLACK_BRUSH)));

        wchar_t text[64] = {};
        GetWindowTextW(draw->hwndItem, text, static_cast<int>(std::size(text)));
        const HFONT font = reinterpret_cast<HFONT>(SendMessageW(
            draw->hwndItem, WM_GETFONT, 0, 0));
        const HGDIOBJ oldFont = font ? SelectObject(draw->hDC, font) : nullptr;
        SetBkMode(draw->hDC, TRANSPARENT);
        SetTextColor(draw->hDC, enabled ? RGB(255, 255, 255) : RGB(235, 235, 235));
        RECT textRect = draw->rcItem;
        if (pressed) OffsetRect(&textRect, 1, 1);
        DrawTextW(draw->hDC, text, -1, &textRect,
            DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS);
        if (oldFont) SelectObject(draw->hDC, oldFont);
        if ((draw->itemState & ODS_FOCUS) != 0) {
            RECT focusRect = draw->rcItem;
            InflateRect(&focusRect, -3, -3);
            DrawFocusRect(draw->hDC, &focusRect);
        }
        if (savedDc != 0) RestoreDC(draw->hDC, savedDc);
        return TRUE;
    }

    case WM_CTLCOLOREDIT: {
        HDC hdc = (HDC)wParam;
        HWND hCtrl = (HWND)lParam;
        int id = GetDlgCtrlID(hCtrl);
        HBRUSH hSelectedBrush = NULL;

        if (id == IDC_HEX_LOW) hSelectedBrush = hBrushLow;
        else if (id == IDC_HEX_MED) hSelectedBrush = hBrushMed;
        else if (id == IDC_HEX_HIGH) hSelectedBrush = hBrushHigh;

        if (hSelectedBrush) {
            wchar_t buf[10];
            GetWindowTextW(hCtrl, buf, 10);
            if (IsValidHex(buf)) {
                COLORREF c = HexToColor(buf);
                SetBkColor(hdc, c);
                if (IsColorDark(c)) SetTextColor(hdc, RGB(255, 255, 255));
                else SetTextColor(hdc, RGB(0, 0, 0));
                return (INT_PTR)hSelectedBrush;
            }
        }
        return (INT_PTR)GetStockObject(WHITE_BRUSH);
    }

    case WM_INITDIALOG: {
        g_hSettingsDlg = hDlg; // let the engine notify us when hardware becomes ready
        g_sensorUiCatalog.clear();
        g_sensorUiCatalogUrl.clear();
        g_sensorUiCatalogValid = false;

        HWND hMainWnd = GetParent(hDlg);
        if (hMainWnd) {
            UnregisterHotKey(hMainWnd, 1);
            for (int i = 0; i < MAX_PROFILE_COUNT; ++i) {
                UnregisterHotKey(hMainWnd, PROFILE_HOTKEY_ID_BASE + i);
            }
        }

        RECT rcDlg; GetWindowRect(hDlg, &rcDlg);
        int dwWidth = rcDlg.right - rcDlg.left;
        int dwHeight = rcDlg.bottom - rcDlg.top;
        int x = (GetSystemMetrics(SM_CXSCREEN) - dwWidth) / 2;
        int y = (GetSystemMetrics(SM_CYSCREEN) - dwHeight) / 2;
        SetWindowPos(hDlg, HWND_TOPMOST, x, y, 0, 0, SWP_NOSIZE);

        LoadSettings();
        CreateSettingsTabFonts(hDlg);
        if (g_selectedTabFont) {
            SendDlgItemMessageW(hDlg, IDC_LBL_HOTKEY_CAPTURE, WM_SETFONT,
                reinterpret_cast<WPARAM>(g_selectedTabFont), TRUE);
        }
        g_settingsHotkeyCaptureEditor = nullptr;
        InstallSettingsHotkeySubclasses(hDlg);

        {
            std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
            s_snapshot = g_Global;
            s_tempActiveIndex = g_Global.activeProfileIndex;
        }

        RebuildProfileTabs(hDlg, s_tempActiveIndex);

        HWND hSensorUpdate = GetDlgItem(hDlg, IDC_COMBO_SENSOR_UPDATE);
        SendMessage(hSensorUpdate, CB_ADDSTRING, 0, (LPARAM)L"250 ms");
        SendMessage(hSensorUpdate, CB_ADDSTRING, 0, (LPARAM)L"500 ms");
        SendMessage(hSensorUpdate, CB_ADDSTRING, 0, (LPARAM)L"1000 ms");

        HWND hLedFPS = GetDlgItem(hDlg, IDC_COMBO_LED_FPS);
        SendMessage(hLedFPS, CB_ADDSTRING, 0, (LPARAM)L"25 FPS");
        SendMessage(hLedFPS, CB_ADDSTRING, 0, (LPARAM)L"20 FPS");
        SendMessage(hLedFPS, CB_ADDSTRING, 0, (LPARAM)L"15 FPS");

        HWND hRazerFPS = GetDlgItem(hDlg, IDC_COMBO_RAZER_FPS);
        SendMessage(hRazerFPS, CB_ADDSTRING, 0, (LPARAM)L"25 FPS");
        SendMessage(hRazerFPS, CB_ADDSTRING, 0, (LPARAM)L"20 FPS");
        SendMessage(hRazerFPS, CB_ADDSTRING, 0, (LPARAM)L"15 FPS");

        HWND hDataSource = GetDlgItem(hDlg, IDC_COMBO_DATA_SOURCE);
        SendMessage(hDataSource, CB_ADDSTRING, 0, (LPARAM)L"LibreHardwareMonitor");
        SendMessage(hDataSource, CB_SETCURSEL, 0, 0);

        // Smoothing combo is filled by ApplyDialogTranslations (its values are words).

        // Language combo: names are shown in their own language (not translated).
        HWND hLang = GetDlgItem(hDlg, IDC_COMBO_LANGUAGE);
        SendMessage(hLang, CB_ADDSTRING, 0, (LPARAM)L"English");
        SendMessage(hLang, CB_ADDSTRING, 0, (LPARAM)L"Español");

        PopulateDeviceList(hDlg);

        SendDlgItemMessageW(hDlg, IDC_HK_TOGGLE, HKM_SETHOTKEY,
            s_snapshot.hotkeys.toggleLEDs, 0);
        g_settingsProfileHotkeys = s_snapshot.hotkeys.profiles;
        g_settingsProfileHotkeys.resize(s_snapshot.profiles.size(), 0);
        g_settingsHotkeyOffset = 0;
        RefreshProfileHotkeyControls(hDlg, false);

        // Apply translations (also fills the smoothing combo), then load the
        // global advanced + language selections. Snapshot language for Cancel.
        ApplyDialogTranslations(hDlg);
        LoadGlobalAdvancedToUI(hDlg);
        s_langSnapshot = g_Language.load();

        s_currentTab = g_showUpdateSettings ? AdvancedTabIndex() : s_tempActiveIndex;
        g_showUpdateSettings = false;
        SelectSettingsTab(hDlg, s_currentTab);

        ShowSettingsLayer(hDlg, LayerForTab(s_currentTab));
        UpdateRazerPanelLayout(hDlg);
        if (LayerForTab(s_currentTab) == LAYER_PROFILE) {
            LoadProfileToUI(hDlg, s_currentTab, s_tempActiveIndex);
            SetMsiHardwareControlsEnabled(hDlg, !g_Resetting_sdk.load());
        }
        UpdateDeleteProfileButton(hDlg, s_currentTab);

        oldEditProc = (WNDPROC)SetWindowLongPtr(GetDlgItem(hDlg, IDC_HEX_LOW), GWLP_WNDPROC, (LONG_PTR)ColorEditSubclassProc);
        SetWindowLongPtr(GetDlgItem(hDlg, IDC_HEX_MED), GWLP_WNDPROC, (LONG_PTR)ColorEditSubclassProc);
        SetWindowLongPtr(GetDlgItem(hDlg, IDC_HEX_HIGH), GWLP_WNDPROC, (LONG_PTR)ColorEditSubclassProc);

        if (ValidStartupTaskExists()) CheckDlgButton(hDlg, IDC_CHK_STARTUP, BST_CHECKED);
        if (g_NotificationsEnabled) CheckDlgButton(hDlg, IDC_CHK_NOTIFICATIONS, BST_CHECKED);

        return (INT_PTR)TRUE;
    }

    case WM_APP_SHOW_UPDATES:
        if (IsProfileIndex(s_currentTab)) SaveUIToProfile(hDlg, s_currentTab);
        else if (s_currentTab == ShortcutsTabIndex()) {
            if (!ValidateHotkeys(hDlg)) return TRUE;
            SaveHotkeysFromUI(hDlg);
        }
        s_currentTab = AdvancedTabIndex();
        SelectSettingsTab(hDlg, s_currentTab);
        ShowSettingsLayer(hDlg, LAYER_ADVANCED);
        UpdateDeleteProfileButton(hDlg, s_currentTab);
        RefreshUpdateControls(hDlg);
        return TRUE;

    case WM_NOTIFY: {
        LPNMHDR pnm = (LPNMHDR)lParam;
        if ((pnm->idFrom == IDC_TAB_PROFILES ||
            pnm->idFrom == IDC_TAB_SETTINGS_ACTIONS ||
            pnm->idFrom == IDC_TAB_THERMAL_DEVICES) &&
            pnm->code == NM_CUSTOMDRAW) {
            const auto draw = reinterpret_cast<const NMCUSTOMDRAW*>(lParam);
            LRESULT result = CDRF_DODEFAULT;
            if (draw->dwDrawStage == CDDS_PREPAINT) {
                result = CDRF_NOTIFYITEMDRAW;
            }
            else if (draw->dwDrawStage == CDDS_ITEMPREPAINT) {
                const int selected = TabCtrl_GetCurSel(pnm->hwndFrom);
                const bool isSelected = static_cast<int>(draw->dwItemSpec) == selected;
                const bool isAddProfileTab = pnm->idFrom == IDC_TAB_PROFILES &&
                    CanAddProfile() &&
                    static_cast<int>(draw->dwItemSpec) == ProfileCount();
                const HFONT font = isAddProfileTab && g_addProfileTabFont
                    ? g_addProfileTabFont
                    : isSelected && g_selectedTabFont
                        ? g_selectedTabFont
                        : reinterpret_cast<HFONT>(SendMessageW(
                            pnm->hwndFrom, WM_GETFONT, 0, 0));
                if (font) SelectObject(draw->hdc, font);
                result = CDRF_NEWFONT;
            }
            SetWindowLongPtr(hDlg, DWLP_MSGRESULT, result);
            return TRUE;
        }
        if (pnm->idFrom == IDC_TAB_THERMAL_DEVICES &&
            pnm->code == TCN_SELCHANGING && !g_thermalTabsUpdating &&
            IsProfileIndex(s_currentTab)) {
            if (IsDlgButtonChecked(hDlg, IDC_CHK_USE_GENERAL_THERMAL) == BST_CHECKED) {
                SetWindowLongPtr(hDlg, DWLP_MSGRESULT, TRUE);
                return TRUE;
            }
            SaveThermalSchemeControls(hDlg, s_currentTab);
            return FALSE;
        }
        if (pnm->idFrom == IDC_TAB_THERMAL_DEVICES &&
            pnm->code == TCN_SELCHANGE && !g_thermalTabsUpdating &&
            IsProfileIndex(s_currentTab)) {
            LoadThermalSchemeControls(hDlg, s_currentTab);
            return TRUE;
        }
        if (pnm->idFrom == IDC_LIST_RAZER_DEVICES &&
            pnm->code == LVN_ITEMCHANGED && !g_razerListUpdating &&
            IsProfileIndex(s_currentTab)) {
            const auto change = reinterpret_cast<const NMLISTVIEW*>(lParam);
            if ((change->uChanged & LVIF_STATE) != 0 &&
                (change->uOldState & LVIS_STATEIMAGEMASK) !=
                (change->uNewState & LVIS_STATEIMAGEMASK)) {
                RebuildThermalDeviceTabs(hDlg, s_currentTab, true);
            }
            return TRUE;
        }
        if ((pnm->idFrom == IDC_TAB_PROFILES ||
            pnm->idFrom == IDC_TAB_SETTINGS_ACTIONS) &&
            pnm->code == TCN_SELCHANGE) {
            const int newTab = pnm->idFrom == IDC_TAB_PROFILES
                ? TabCtrl_GetCurSel(pnm->hwndFrom)
                : LogicalTabFromActionTab(TabCtrl_GetCurSel(pnm->hwndFrom));
            if (newTab < 0) return TRUE;

            // Persist the tab we are leaving
            if (IsProfileIndex(s_currentTab)) SaveUIToProfile(hDlg, s_currentTab);
            else if (s_currentTab == ShortcutsTabIndex()) {
                if (!ValidateHotkeys(hDlg)) {
                    SelectSettingsTab(hDlg, s_currentTab);
                    return TRUE;
                }
                SaveHotkeysFromUI(hDlg);
            }
            else if (s_currentTab == AdvancedTabIndex()) SaveGlobalAdvancedFromUI(hDlg);

            if (newTab == AddProfileTabIndex()) {
                const int newIndex = ProfileCount();
                if (newIndex >= MAX_PROFILE_COUNT) {
                    wchar_t limitMessage[128] = {};
                    swprintf_s(limitMessage, T(STR_MSG_PROFILE_LIMIT), MAX_PROFILE_COUNT);
                    MessageBoxW(hDlg, limitMessage,
                        T(STR_MSG_INFO_TITLE), MB_OK | MB_ICONINFORMATION);
                    RebuildProfileTabs(hDlg, s_currentTab);
                    return TRUE;
                }
                {
                    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                    g_Global.profiles.push_back(CreateBlankProfile(
                        g_Global, newIndex, g_Language.load()));
                    g_Global.hotkeys.profiles.resize(
                        g_Global.profiles.size(), 0);
                    s_snapshot.profiles.push_back(CreateBlankProfile(
                        s_snapshot, newIndex, s_langSnapshot));
                    s_snapshot.hotkeys.profiles.resize(
                        s_snapshot.profiles.size(), 0);
                    g_settingsProfileHotkeys.resize(
                        g_Global.profiles.size(), 0);
                    g_RuntimeGlobal = s_snapshot;
                    SaveProfiles(s_snapshot);
                    SaveHotkeys(s_snapshot.hotkeys,
                        static_cast<int>(s_snapshot.profiles.size()));
                }
                s_currentTab = newIndex;
                RebuildProfileTabs(hDlg, s_currentTab);
                ShowSettingsLayer(hDlg, LAYER_PROFILE);
                UpdateRazerPanelLayout(hDlg);
                LoadProfileToUI(hDlg, s_currentTab, s_tempActiveIndex);
                SetMsiHardwareControlsEnabled(hDlg, !g_Resetting_sdk.load());
                UpdateDeleteProfileButton(hDlg, s_currentTab);
                Log("[Settings] Profile created and saved immediately.");
                return TRUE;
            }

            s_currentTab = newTab;
            SelectSettingsTab(hDlg, s_currentTab);

            ShowSettingsLayer(hDlg, LayerForTab(s_currentTab));
            UpdateRazerPanelLayout(hDlg);
            if (LayerForTab(s_currentTab) == LAYER_PROFILE) {
                LoadProfileToUI(hDlg, s_currentTab, s_tempActiveIndex);
                SetMsiHardwareControlsEnabled(hDlg, !g_Resetting_sdk.load());
            }
            else if (LayerForTab(s_currentTab) == LAYER_ADVANCED) {
                PopulateMsiReleaseCombo(hDlg);
                PopulateAdvancedRazerDevices(hDlg);
                UpdateAdvancedMsiDeviceLabel(hDlg);
            }
            UpdateDeleteProfileButton(hDlg, s_currentTab);
        }
        break;
    }

    case WM_VSCROLL:
        if (reinterpret_cast<HWND>(lParam) ==
            GetDlgItem(hDlg, IDC_SCROLL_HOTKEY_PROFILES)) {
            int requestedOffset = g_settingsHotkeyOffset;
            switch (LOWORD(wParam)) {
            case SB_LINEUP: requestedOffset--; break;
            case SB_LINEDOWN: requestedOffset++; break;
            case SB_PAGEUP: requestedOffset -= PROFILE_HOTKEY_VISIBLE_ROWS; break;
            case SB_PAGEDOWN: requestedOffset += PROFILE_HOTKEY_VISIBLE_ROWS; break;
            case SB_THUMBPOSITION:
            case SB_THUMBTRACK: {
                SCROLLINFO scrollInfo = { sizeof(scrollInfo) };
                scrollInfo.fMask = SIF_TRACKPOS;
                GetScrollInfo(GetDlgItem(hDlg, IDC_SCROLL_HOTKEY_PROFILES),
                    SB_CTL, &scrollInfo);
                requestedOffset = scrollInfo.nTrackPos;
                break;
            }
            default: return TRUE;
            }
            ScrollProfileHotkeys(hDlg, requestedOffset);
            return TRUE;
        }
        break;

    case WM_MOUSEWHEEL:
        if (s_currentTab == ShortcutsTabIndex()) {
            const int wheelSteps = GET_WHEEL_DELTA_WPARAM(wParam) / WHEEL_DELTA;
            if (wheelSteps != 0) {
                ScrollProfileHotkeys(hDlg,
                    g_settingsHotkeyOffset - wheelSteps);
            }
            return TRUE;
        }
        break;

    case WM_COMMAND: {
        int id = LOWORD(wParam);
        int code = HIWORD(wParam);

        if (id == IDC_BTN_CHECK_UPDATE && code == BN_CLICKED) {
            StartUpdateCheck(GetParent(hDlg), false);
            return TRUE;
        }
        if (id == IDC_BTN_INSTALL_UPDATE && code == BN_CLICKED) {
            if (CurrentUpdateState().phase == UpdatePhase::Ready) RequestUpdateRestart(GetParent(hDlg));
            else StartUpdateDownload(GetParent(hDlg));
            return TRUE;
        }

        HWND commandControl = reinterpret_cast<HWND>(lParam);
        if (code == EN_CHANGE && commandControl &&
            commandControl == g_settingsHotkeyCaptureEditor &&
            IsSettingsHotkeyEditor(hDlg, commandControl)) {
            // A complete combination was captured. End capture immediately so
            // subsequent keys cannot silently replace it until the user focuses
            // a hotkey box again.
            SetSettingsHotkeyCaptureIndicator(hDlg, nullptr);
            SetFocus(GetDlgItem(hDlg, IDC_TAB_SETTINGS_ACTIONS));
            return TRUE;
        }

        if (id == IDC_CHK_ACTIVE_PROFILE && code == BN_CLICKED) {
            if (IsDlgButtonChecked(hDlg, IDC_CHK_ACTIVE_PROFILE)) {
                s_tempActiveIndex = s_currentTab;
            }
            else {
                if (s_tempActiveIndex == s_currentTab)
                    CheckDlgButton(hDlg, IDC_CHK_ACTIVE_PROFILE, BST_CHECKED);
            }
            return TRUE;
        }

        if (id == IDC_BTN_DELETE_PROFILE && code == BN_CLICKED) {
            if (!IsProfileIndex(s_currentTab)) return TRUE;
            int activeProfileIndex = 0;
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                activeProfileIndex = g_Global.activeProfileIndex;
            }
            if (s_currentTab == activeProfileIndex ||
                s_currentTab == s_tempActiveIndex) {
                MessageBoxW(hDlg, T(STR_MSG_ACTIVE_PROFILE),
                    T(STR_MSG_ERROR_TITLE), MB_OK | MB_ICONERROR);
                return TRUE;
            }
            if (ProfileCount() <= 1) {
                MessageBoxW(hDlg, T(STR_MSG_LAST_PROFILE),
                    T(STR_MSG_INFO_TITLE), MB_OK | MB_ICONINFORMATION);
                return TRUE;
            }

            wchar_t profileLabel[64] = {};
            GetDlgItemTextW(hDlg, IDC_EDIT_LABEL, profileLabel,
                static_cast<int>(std::size(profileLabel)));
            if (profileLabel[0] == L'\0') {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                wcscpy_s(profileLabel, g_Global.profiles[s_currentTab].label);
            }
            wchar_t confirmation[384] = {};
            swprintf_s(confirmation, T(STR_MSG_DELETE_PROFILE), profileLabel);
            if (MessageBoxW(hDlg, confirmation, T(STR_BTN_DELETE_PROFILE),
                MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2) != IDYES) {
                return TRUE;
            }

            const int deletedIndex = s_currentTab;
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                DeleteProfileAt(g_Global, deletedIndex, g_Language.load());
                DeleteProfileAt(s_snapshot, deletedIndex, s_langSnapshot);
                const int remainingCount = static_cast<int>(g_Global.profiles.size());
                if (s_tempActiveIndex > deletedIndex) --s_tempActiveIndex;
                else if (s_tempActiveIndex == deletedIndex) {
                    s_tempActiveIndex = (std::min)(deletedIndex, remainingCount - 1);
                }
                s_currentTab = (std::min)(deletedIndex, remainingCount - 1);
                if (deletedIndex < static_cast<int>(
                    g_settingsProfileHotkeys.size())) {
                    g_settingsProfileHotkeys.erase(
                        g_settingsProfileHotkeys.begin() + deletedIndex);
                }
                g_settingsProfileHotkeys.resize(remainingCount, 0);
                g_RuntimeGlobal = s_snapshot;
                SaveProfiles(s_snapshot);
                SaveHotkeys(s_snapshot.hotkeys,
                    static_cast<int>(s_snapshot.profiles.size()));
            }

            RebuildProfileTabs(hDlg, s_currentTab);
            ShowSettingsLayer(hDlg, LAYER_PROFILE);
            UpdateRazerPanelLayout(hDlg);
            LoadProfileToUI(hDlg, s_currentTab, s_tempActiveIndex);
            SetMsiHardwareControlsEnabled(hDlg, !g_Resetting_sdk.load());
            UpdateDeleteProfileButton(hDlg, s_currentTab);
            Log("[Settings] Profile deleted and saved immediately.");
            return TRUE;
        }

        if (id == IDC_CHK_CONTROL_MSI && code == BN_CLICKED) {
            SetMsiHardwareControlsEnabled(hDlg, !g_Resetting_sdk.load());
            if (IsProfileIndex(s_currentTab)) {
                RebuildThermalDeviceTabs(hDlg, s_currentTab, true);
            }
            return TRUE;
        }

        if (id == IDC_CHK_USE_GENERAL_THERMAL && code == BN_CLICKED) {
            if (IsProfileIndex(s_currentTab)) {
                RebuildThermalDeviceTabs(hDlg, s_currentTab, true);
                InvalidateRect(GetDlgItem(hDlg, IDC_TAB_THERMAL_DEVICES), nullptr, TRUE);
            }
            return TRUE;
        }

        if (id == IDC_COMBO_DEVICE && code == CBN_SELCHANGE) {
            int idx = (int)SendMessage((HWND)lParam, CB_GETCURSEL, 0, 0);
            wchar_t* devType = (wchar_t*)SendMessage((HWND)lParam, CB_GETITEMDATA, idx, 0);
            if (devType) PopulateAreaList(hDlg, devType, 0);
            return TRUE;
        }

        if (id == IDC_COMBO_RAZER_DEVICE && code == CBN_SELCHANGE) {
            SaveAdvancedRazerDeviceSettings(hDlg);
            const int selection = static_cast<int>(SendMessage(
                GetDlgItem(hDlg, IDC_COMBO_RAZER_DEVICE), CB_GETCURSEL, 0, 0));
            const auto deviceKey = reinterpret_cast<const wchar_t*>(SendMessage(
                GetDlgItem(hDlg, IDC_COMBO_RAZER_DEVICE), CB_GETITEMDATA, selection, 0));
            g_advancedRazerDeviceKey = deviceKey &&
                deviceKey != reinterpret_cast<const wchar_t*>(CB_ERR) ? deviceKey : L"";
            LoadAdvancedRazerDeviceSettings(hDlg, g_advancedRazerDeviceKey);
            return TRUE;
        }

        if (id == IDC_COMBO_LANGUAGE && code == CBN_SELCHANGE) {
            int idxLang = (int)SendMessage((HWND)lParam, CB_GETCURSEL, 0, 0);
            if (idxLang < 0 || idxLang >= LANG_COUNT) idxLang = LANG_EN;
            g_Language = idxLang;
            ApplyDialogTranslations(hDlg); // live language switch
            UpdateRazerPanelLayout(hDlg);
            return TRUE;
        }

        if (code == EN_CHANGE) {
            if (id == IDC_HEX_LOW || id == IDC_HEX_MED || id == IDC_HEX_HIGH) {
                wchar_t buf[10]; GetDlgItemTextW(hDlg, id, buf, 10);
                if (IsValidHex(buf)) {
                    COLORREF newCol = HexToColor(buf);
                    HBRUSH newBrush = CreateSolidBrush(newCol);
                    if (id == IDC_HEX_LOW) { if (hBrushLow) DeleteObject(hBrushLow); hBrushLow = newBrush; }
                    else if (id == IDC_HEX_MED) { if (hBrushMed) DeleteObject(hBrushMed); hBrushMed = newBrush; }
                    else if (id == IDC_HEX_HIGH) { if (hBrushHigh) DeleteObject(hBrushHigh); hBrushHigh = newBrush; }
                    InvalidateRect(GetDlgItem(hDlg, id), NULL, TRUE);
                }
            }
            else if (id == IDC_EDIT_LABEL) {
                wchar_t newLabel[64]; GetDlgItemTextW(hDlg, IDC_EDIT_LABEL, newLabel, 64);
                HWND hTab = GetDlgItem(hDlg, IDC_TAB_PROFILES);
                if (hTab && IsProfileIndex(s_currentTab)) {
                    TCITEMW tie = { 0 }; tie.mask = TCIF_TEXT; tie.pszText = newLabel;
                    SendMessage(hTab, TCM_SETITEMW, s_currentTab, (LPARAM)&tie);
                }
            }
            return TRUE;
        }

        if (id == IDOK) {
            if (!ValidateHotkeys(hDlg)) {
                return TRUE;
            }

            RuntimeConfigChanges runtimeChanges;
            int runtimeVersion = g_ConfigVersion.load();
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);

                g_Global.activeProfileIndex = s_tempActiveIndex;

                if (IsProfileIndex(s_currentTab)) SaveUIToProfile(hDlg, s_currentTab);
                SaveHotkeysFromUI(hDlg);
                SaveGlobalAdvancedFromUI(hDlg);

                SetStartupTask(IsDlgButtonChecked(hDlg, IDC_CHK_STARTUP) == BST_CHECKED);
                g_NotificationsEnabled = (IsDlgButtonChecked(hDlg, IDC_CHK_NOTIFICATIONS) == BST_CHECKED);
                runtimeChanges = CompareRuntimeConfig(g_RuntimeGlobal, g_Global);
                g_RuntimeGlobal = g_Global;
                SaveSettings();
                if (runtimeChanges.Any()) {
                    if (runtimeChanges.sensorInputs) ClearTemperatureSnapshot();
                    runtimeVersion = ++g_ConfigVersion;
                }
            }
            NotifyRuntimeConfigChanges(runtimeChanges,
                "runtime changes saved", runtimeVersion);
            if (g_updateRestartOnSave) PostMessageW(GetParent(hDlg), WM_APP_INSTALL_UPDATE, 0, 0);
            EndDialog(hDlg, IDOK);
            return TRUE;
        }

        if (id == IDCANCEL) {
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                g_Global = s_snapshot;
            }
            g_Language = s_langSnapshot; // revert any live language change
            // Worker threads consume g_RuntimeGlobal, never this editable draft.
            // Cancelling therefore restores the UI model without invalidating
            // sensors or issuing any RGB command.
            EndDialog(hDlg, IDCANCEL);
            return TRUE;
        }

        if (id == IDC_BTN_RESET_SHORTCUTS) {
            SendDlgItemMessageW(hDlg, IDC_HK_TOGGLE,
                HKM_SETHOTKEY, 0, 0);
            std::fill(g_settingsProfileHotkeys.begin(),
                g_settingsProfileHotkeys.end(), 0);
            RefreshProfileHotkeyControls(hDlg, false);
            return TRUE;
        }

        if (id == IDC_BTN_RESET) {
            SetDlgItemInt(hDlg, IDC_TEMP_LOW, 50, TRUE);
            SetDlgItemInt(hDlg, IDC_TEMP_MED, 70, TRUE);
            SetDlgItemInt(hDlg, IDC_TEMP_HIGH, 90, TRUE);
            SetDlgItemTextW(hDlg, IDC_HEX_LOW, L"#00FF00");
            SetDlgItemTextW(hDlg, IDC_HEX_MED, L"#FFFF00");
            SetDlgItemTextW(hDlg, IDC_HEX_HIGH, L"#FF0000");
            SendMessage(hDlg, WM_COMMAND, MAKEWPARAM(IDC_HEX_LOW, EN_CHANGE), 0);
            SendMessage(hDlg, WM_COMMAND, MAKEWPARAM(IDC_HEX_MED, EN_CHANGE), 0);
            SendMessage(hDlg, WM_COMMAND, MAKEWPARAM(IDC_HEX_HIGH, EN_CHANGE), 0);
            return TRUE;
        }

        if (id == IDC_BTN_RESET_ADVANCED) {
            CheckDlgButton(hDlg, IDC_CHK_UPDATE_STARTUP, BST_CHECKED);
            SendMessage(GetDlgItem(hDlg, IDC_COMBO_SENSOR_UPDATE), CB_SETCURSEL, 1, 0);
            SendMessage(GetDlgItem(hDlg, IDC_COMBO_LED_FPS), CB_SETCURSEL, 0, 0);
            SendMessage(GetDlgItem(hDlg, IDC_COMBO_RAZER_FPS), CB_SETCURSEL, 0, 0);
            SendMessage(GetDlgItem(hDlg, IDC_COMBO_MSI_RELEASE), CB_SETCURSEL, 0, 0);
            SendMessage(GetDlgItem(hDlg, IDC_COMBO_RAZER_RELEASE), CB_SETCURSEL, 0, 0);
            SendMessage(GetDlgItem(hDlg, IDC_COMBO_SMOOTHING), CB_SETCURSEL, 2, 0);
            SetDlgItemTextW(hDlg, IDC_EDIT_LHM_SERVER, DEF_SERVER_URL);
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                for (auto& [deviceKey, settings] : g_Global.razerDeviceSettings) {
                    settings = RazerDeviceSettings{};
                }
            }
            return TRUE;
        }
    } break;

    case WM_APP_HWREADY: {
        // Hardware just became available (SDK init/recovery finished). If we are on
        // a profile tab and the device list is empty because the snapshot wasn't
        // ready when the dialog opened, fill it now. Only touch the hardware combos
        // (never the user's other in-progress edits), and only when empty.
        if (IsProfileIndex(s_currentTab)) {
            HWND hDev = GetDlgItem(hDlg, IDC_COMBO_DEVICE);
            if (SendMessage(hDev, CB_GETCOUNT, 0, 0) == 0) {
                PopulateDeviceList(hDlg);
                wchar_t targetDevice[256] = {}; int targetLed;
                {
                    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                    Config& p = g_Global.profiles[s_currentTab];
                    wcscpy_s(targetDevice, p.targetDevice);
                    targetLed = p.targetLedIndex;
                }
                int devCount = (int)SendMessage(hDev, CB_GETCOUNT, 0, 0);
                for (int i = 0; i < devCount; i++) {
                    wchar_t* dn = (wchar_t*)SendMessage(hDev, CB_GETITEMDATA, i, 0);
                    if (dn && wcscmp(dn, targetDevice) == 0) { SendMessage(hDev, CB_SETCURSEL, i, 0); break; }
                }
                PopulateAreaList(hDlg, targetDevice, targetLed);
            }
            SetMsiHardwareControlsEnabled(hDlg, !g_Resetting_sdk.load());
        }
        else if (s_currentTab == AdvancedTabIndex()) {
            PopulateMsiReleaseCombo(hDlg);
            UpdateAdvancedMsiDeviceLabel(hDlg);
        }
        return (INT_PTR)TRUE;
    }

    case WM_APP_RAZERREADY:
        UpdateRazerPanelLayout(hDlg);
        if (s_currentTab == AdvancedTabIndex()) PopulateAdvancedRazerDevices(hDlg);
        ShowSettingsLayer(hDlg, LayerForTab(s_currentTab));
        if (IsProfileIndex(s_currentTab)) {
            RebuildThermalDeviceTabs(hDlg, s_currentTab, true);
        }
        return (INT_PTR)TRUE;

    case WM_APP_STATUS:
        // Recovery status is marshalled by the main UI window. Only the MSI
        // hardware selectors are gated; the rest of Settings stays interactive.
        SetMsiHardwareControlsEnabled(hDlg, wParam == 0);
        return (INT_PTR)TRUE;

    case WM_DESTROY:
        RemoveSettingsHotkeySubclasses(hDlg);
        g_hSettingsDlg = NULL;
        RegisterAppHotkeys(GetParent(hDlg));
        if (hBrushLow) { DeleteObject(hBrushLow); hBrushLow = NULL; }
        if (hBrushMed) { DeleteObject(hBrushMed); hBrushMed = NULL; }
        if (hBrushHigh) { DeleteObject(hBrushHigh); hBrushHigh = NULL; }
        if (g_selectedTabFont) {
            DeleteObject(g_selectedTabFont);
            g_selectedTabFont = nullptr;
        }
        if (g_addProfileTabFont) {
            DeleteObject(g_addProfileTabFont);
            g_addProfileTabFont = nullptr;
        }
        ClearComboHeapData(GetDlgItem(hDlg, IDC_SENSOR_ID));
        ClearComboHeapData(GetDlgItem(hDlg, IDC_COMBO_DEVICE));
        ClearComboHeapData(GetDlgItem(hDlg, IDC_COMBO_MSI_RELEASE));
        ClearComboHeapData(GetDlgItem(hDlg, IDC_COMBO_RAZER_DEVICE));
        g_advancedRazerDeviceKey.clear();
        g_razerUiDevices.clear();
        g_sensorUiCatalog.clear();
        g_sensorUiCatalogUrl.clear();
        g_sensorUiCatalogValid = false;
        g_thermalUiTargets.clear();
        g_thermalUiProfileIndex = -1;
        SetWindowLongPtr(GetDlgItem(hDlg, IDC_HEX_LOW), GWLP_WNDPROC, (LONG_PTR)oldEditProc);
        SetWindowLongPtr(GetDlgItem(hDlg, IDC_HEX_MED), GWLP_WNDPROC, (LONG_PTR)oldEditProc);
        SetWindowLongPtr(GetDlgItem(hDlg, IDC_HEX_HIGH), GWLP_WNDPROC, (LONG_PTR)oldEditProc);
        break;
    }
    return (INT_PTR)FALSE;
}

/**
 * About Dialog Procedure
 */
INT_PTR CALLBACK AboutDlgProc(HWND hDlg, UINT message, WPARAM wParam, LPARAM lParam) {
    static HFONT hFontLink = NULL;

    switch (message) {
    case WM_INITDIALOG: {
        HWND hLink = GetDlgItem(hDlg, IDC_GITHUB_LINK);
        SetClassLongPtr(hLink, GCLP_HCURSOR, (LONG_PTR)LoadCursor(NULL, IDC_HAND));

        RECT rcDlg; GetWindowRect(hDlg, &rcDlg);
        int dwWidth = rcDlg.right - rcDlg.left; int dwHeight = rcDlg.bottom - rcDlg.top;
        int x = (GetSystemMetrics(SM_CXSCREEN) - dwWidth) / 2; int y = (GetSystemMetrics(SM_CYSCREEN) - dwHeight) / 2;
        SetWindowPos(hDlg, HWND_TOPMOST, x, y, 0, 0, SWP_NOSIZE);

        HICON hIcon = (HICON)LoadImage(GetModuleHandle(NULL), MAKEINTRESOURCE(IDI_ICON1), IMAGE_ICON, 48, 48, LR_SHARED);
        SendMessage(GetDlgItem(hDlg, IDC_ABOUT_ICON), STM_SETIMAGE, IMAGE_ICON, (LPARAM)hIcon);

        std::wstring versionStr = L"MysticFight " + std::wstring(APP_VERSION);
        SetDlgItemTextW(hDlg, IDC_ABOUT_VERSION, versionStr.c_str());

        SetDlgItemTextW(hDlg, IDC_ABOUT_BY, T(STR_ABOUT_BY));
        SetDlgItemTextW(hDlg, IDC_ABOUT_DESC, T(STR_ABOUT_DESC));
        SetDlgItemTextW(hDlg, IDC_GITHUB_LINK, T(STR_ABOUT_GITHUB));
        SetDlgItemTextW(hDlg, IDOK, T(STR_ABOUT_CLOSE));

        HFONT hFont = (HFONT)SendMessage(GetDlgItem(hDlg, IDC_GITHUB_LINK), WM_GETFONT, 0, 0);
        LOGFONT lf; GetObject(hFont, sizeof(LOGFONT), &lf);
        lf.lfUnderline = TRUE;
        hFontLink = CreateFontIndirect(&lf);
        SendMessage(GetDlgItem(hDlg, IDC_GITHUB_LINK), WM_SETFONT, (WPARAM)hFontLink, TRUE);
        return (INT_PTR)TRUE;
    }
    case WM_CTLCOLORSTATIC: {
        if ((HWND)lParam == GetDlgItem(hDlg, IDC_GITHUB_LINK)) {
            SetTextColor((HDC)wParam, RGB(0, 102, 204));
            SetBkMode((HDC)wParam, TRANSPARENT);
            return (INT_PTR)GetStockObject(NULL_BRUSH);
        }
        break;
    }
    case WM_COMMAND:
        if (LOWORD(wParam) == IDOK || LOWORD(wParam) == IDCANCEL) {
            EndDialog(hDlg, LOWORD(wParam));
            return (INT_PTR)TRUE;
        }
        if (LOWORD(wParam) == IDC_GITHUB_LINK) RunShellNonAdmin(L"https://github.com/tonikelope/MysticFight");
        break;
    case WM_DESTROY:
        if (hFontLink) { DeleteObject(hFontLink); hFontLink = NULL; }
        break;
    }
    return (INT_PTR)FALSE;
}


// ============================================================================
// SYSTEM CLEANUP & MESSAGING
// ============================================================================

/**
 * Releases all handles, libraries, and resets hardware state before exit
 */
// UI-thread shutdown. The isolated host owns SDK power-off and release, so this
// remains safe even if the vendor DLL is wedged during shutdown.
static void FinalCleanup(HWND hWnd) {
    Log("[MysticFight] Final cleaning...");

    if (hWnd) {
        NOTIFYICONDATA nid = { sizeof(NOTIFYICONDATA), hWnd, 1 };
        Shell_NotifyIcon(NIM_DELETE, &nid);

        if (g_hIconGray) {
            DestroyIcon(g_hIconGray);
            g_hIconGray = NULL;
        }

        g_hIconColor = NULL;

        UnregisterHotKey(hWnd, 1);
        for (int i = 0; i < MAX_PROFILE_COUNT; ++i) {
            UnregisterHotKey(hWnd, PROFILE_HOTKEY_ID_BASE + i);
        }
        Log("[MysticFight] Global Hot Keys Unregistered");
    }

    CoUninitialize();

    // Worker synchronization events are intentionally not closed here. During
    // shutdown a worker may still be wedged in a bounded external call and could
    // reference them; the OS reclaims the handles on process exit.

    if (g_hMutex) { ReleaseMutex(g_hMutex); CloseHandle(g_hMutex); g_hMutex = NULL; }

    Log("[MysticFight] Cleaning finished.");
}

static void WakeWorkersForWindowsShutdown() {
    g_Running = false;
    if (g_hSensorEvent) SetEvent(g_hSensorEvent);
    if (g_hEngineEvent) SetEvent(g_hEngineEvent);
    if (g_hRazerEvent) SetEvent(g_hRazerEvent);
}

static void WaitForDeviceReleaseOnWindowsShutdown() {
    HANDLE releaseEvents[2] = {};
    DWORD releaseEventCount = 0;
    if (g_hMsiReleaseDoneEvent) {
        releaseEvents[releaseEventCount++] = g_hMsiReleaseDoneEvent;
    }
    if (g_hRazerReleaseDoneEvent) {
        releaseEvents[releaseEventCount++] = g_hRazerReleaseDoneEvent;
    }
    if (releaseEventCount == 0) return;

    Log("[MysticFight] Waiting for device release before ending the Windows session...");
    const DWORD result = WaitForMultipleObjects(releaseEventCount, releaseEvents, TRUE,
        WINDOWS_SHUTDOWN_RELEASE_WAIT_MS);
    if (result == WAIT_OBJECT_0) {
        Log("[MysticFight] Windows shutdown device release completed.");
    }
    else if (result == WAIT_TIMEOUT) {
        Log("[MysticFight] Windows shutdown device release deadline exceeded.");
    }
    else {
        char message[192] = {};
        snprintf(message, sizeof(message),
            "[MysticFight] Could not wait for Windows shutdown device release (Error: %lu).",
            GetLastError());
        Log(message);
    }
}

// Defined later; used by the WM_APP_LETSDANCE handler below.
static void ShowLetsDanceNotification(HWND hWnd);

/**
 * Main Application Window Procedure
 */
static LRESULT CALLBACK WndProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam) {
    switch (message) {
    case WM_HOTKEY:
        // Settings owns shortcut editing. Ignore even an already-queued
        // WM_HOTKEY while it is open; WM_INITDIALOG also unregisters every
        // configured hotkey so no new notifications should be generated.
        if (g_SettingsOpen.load()) return 0;
        if (wParam == 1) {
            ToggleLights(hWnd);
        }
        else if (wParam >= PROFILE_HOTKEY_ID_BASE &&
            wParam < PROFILE_HOTKEY_ID_BASE + MAX_PROFILE_COUNT) {
            SwitchActiveProfile(hWnd,
                static_cast<int>(wParam) - PROFILE_HOTKEY_ID_BASE);
        }
        return 0;

    case WM_TRAYICON:
        if (lParam == WM_RBUTTONUP) {
            POINT curPoint; GetCursorPos(&curPoint);
            HMENU hMenu = CreatePopupMenu();

            if (hMenu) {

                UINT toggleFlags = MF_STRING | (g_LedsEnabled ? MF_CHECKED : MF_UNCHECKED);
                AppendMenuW(hMenu, toggleFlags, ID_TRAY_TOGGLE_LEDS, T(STR_TRAY_LIGHTS));
                AppendMenuW(hMenu, MF_SEPARATOR, 0, NULL);

                // Profile Submenu Creation
                HMENU hProfileMenu = CreatePopupMenu();
                std::vector<std::wstring> profileLabels;
                int activeProfile = 0;
                {
                    std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                    profileLabels.reserve(g_Global.profiles.size());
                    for (const Config& profile : g_Global.profiles) {
                        profileLabels.emplace_back(profile.label);
                    }
                    activeProfile = g_Global.activeProfileIndex;
                }
                for (int i = 0; i < static_cast<int>(profileLabels.size()); i++) {
                    UINT flags = MF_STRING | (i == activeProfile ? MF_CHECKED : 0);
                    AppendMenuW(hProfileMenu, flags, ID_TRAY_PROFILE_BASE + i,
                        profileLabels[i].c_str());
                }

                AppendMenuW(hMenu, MF_POPUP, (UINT_PTR)hProfileMenu, T(STR_TRAY_ACTIVE_PROFILE));
                AppendMenuW(hMenu, MF_SEPARATOR, 0, NULL);
                InsertMenuW(hMenu, -1, MF_BYPOSITION | MF_STRING, ID_TRAY_CONFIG, T(STR_TRAY_SETTINGS));
                InsertMenuW(hMenu, -1, MF_BYPOSITION | MF_STRING, ID_TRAY_ABOUT, T(STR_TRAY_ABOUT));
                InsertMenuW(hMenu, -1, MF_BYPOSITION | MF_STRING, ID_TRAY_LOG, T(STR_TRAY_LOG));
                InsertMenuW(hMenu, -1, MF_BYPOSITION | MF_SEPARATOR, 0, NULL);
                InsertMenuW(hMenu, -1, MF_BYPOSITION | MF_STRING, ID_TRAY_EXIT, T(STR_TRAY_EXIT));

                SetForegroundWindow(hWnd);
                TrackPopupMenu(hMenu, TPM_BOTTOMALIGN | TPM_LEFTALIGN, curPoint.x, curPoint.y, 0, hWnd, NULL);
                DestroyMenu(hMenu);
            }
        }
        break;

    case WM_COMMAND:
        if (LOWORD(wParam) == ID_TRAY_TOGGLE_LEDS) {
            ToggleLights(hWnd);
        }

        if (LOWORD(wParam) == ID_TRAY_EXIT) { g_Running = false; PostQuitMessage(0); }

        // Handle Profile Switching via Tray
        if (LOWORD(wParam) >= ID_TRAY_PROFILE_BASE &&
            LOWORD(wParam) < ID_TRAY_PROFILE_BASE + MAX_PROFILE_COUNT) {
            SwitchActiveProfile(hWnd, LOWORD(wParam) - ID_TRAY_PROFILE_BASE);
        }

        if (LOWORD(wParam) == ID_TRAY_LOG) {
            wchar_t fullLogPath[MAX_PATH]; GetFullPathNameW(LOG_FILENAME, MAX_PATH, fullLogPath, NULL);
            RunShellNonAdmin(fullLogPath);
        }

        // Settings is UI-only and reads the cached hardware snapshot. Keep it
        // available while the engine thread is recovering (or stuck inside the
        // SDK), so a hardware failure cannot lock the user out of configuration.
        if (LOWORD(wParam) == ID_TRAY_CONFIG) {
            if (g_SettingsOpen) {
                HWND hExisting = FindWindowW(L"#32770", L"MysticFight Settings - by tonikelope");
                if (hExisting) {
                    if (g_showUpdateSettings) SendMessageW(hExisting, WM_APP_SHOW_UPDATES, 0, 0);
                    SetForegroundWindow(hExisting);
                }
                g_showUpdateSettings = false;
                break;
            }
            g_SettingsOpen = true;
            DialogBoxParamW(GetModuleHandle(NULL), MAKEINTRESOURCEW(IDD_SETTINGS), hWnd, (DLGPROC)SettingsDlgProc, 0);
            g_SettingsOpen = false;
        }

        if (LOWORD(wParam) == ID_TRAY_ABOUT) {
            if (g_AboutOpen) {
                HWND hExistingAbout = FindWindowW(L"#32770", L"About MysticFight");
                if (hExistingAbout) SetForegroundWindow(hExistingAbout);
                break;
            }
            g_AboutOpen = true;
            DialogBoxParamW(GetModuleHandle(NULL), MAKEINTRESOURCEW(IDD_ABOUT), hWnd, (DLGPROC)AboutDlgProc, 0);
            g_AboutOpen = false;
        }
        break;

    case WM_APP_UPDATE_RESULT: {
        const UpdateState state = CurrentUpdateState();
        if (g_hSettingsDlg) RefreshUpdateControls(g_hSettingsDlg);
        if (state.phase == UpdatePhase::Error) {
            const std::wstring error = state.error.empty() ? state.check.error : state.error;
            char message[512]{};
            snprintf(message, sizeof(message), "[Update] %ls", error.c_str());
            Log(message);
            if (!wParam) MessageBoxW(g_hSettingsDlg ? g_hSettingsDlg : hWnd,
                error.c_str(), L"MysticFight", MB_OK | MB_ICONWARNING);
        }
        else if (state.phase == UpdatePhase::Available && wParam) {
            bool enabled;
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                enabled = g_RuntimeGlobal.checkForUpdates;
            }
            if (enabled) {
                wchar_t message[256]{};
                swprintf_s(message, T(STR_UPDATE_NOTICE), state.check.release.version.c_str());
                if (MessageBoxW(g_hSettingsDlg ? g_hSettingsDlg : hWnd, message, L"MysticFight",
                    MB_YESNO | MB_ICONINFORMATION) == IDYES) {
                    g_showUpdateSettings = true;
                    PostMessageW(hWnd, WM_COMMAND, ID_TRAY_CONFIG, 0);
                }
            }
        }
        else if (state.phase == UpdatePhase::Ready) RequestUpdateRestart(hWnd);
        return 0;
    }

    case WM_APP_INSTALL_UPDATE: {
        const UpdateState state = CurrentUpdateState();
        if (state.phase != UpdatePhase::Ready || g_updateHelperLaunched) return 0;
        std::wstring error;
        if (!AppUpdater::Launch(state.prepared, error)) {
            MessageBoxW(hWnd, error.c_str(), L"MysticFight", MB_OK | MB_ICONERROR);
            return 0;
        }
        g_updateHelperLaunched = true;
        Log("[Update] Verified update helper started; closing for installation and restart.");
        g_Running = false;
        PostQuitMessage(0);
        return 0;
    }

    // ---- Messages posted by the LED engine thread (executed here, on the UI thread) ----
    case WM_APP_STATUS:
        if (wParam == 1)      UpdateStatus(hWnd, T(STR_STATUS_RESTARTING));
        else if (wParam == 2) UpdateStatus(hWnd, T(STR_STATUS_CONNECTING));
        else if (wParam == 3) UpdateStatus(hWnd, T(STR_STATUS_MSI_RETRYING));
        else                  UpdateStatus(hWnd, NULL);
        if (g_hSettingsDlg) SendMessageW(g_hSettingsDlg, WM_APP_STATUS, wParam, 0);
        return 0;

    case WM_APP_LETSDANCE:
        ShowLetsDanceNotification(hWnd);
        return 0;

    case WM_APP_HWREADY:
        // Hardware was (re)enumerated. If the settings dialog is open, let it fill
        // in a device list that was empty because the snapshot wasn't ready yet.
        if (g_hSettingsDlg) SendMessageW(g_hSettingsDlg, WM_APP_HWREADY, 0, 0);
        return 0;

    case WM_APP_RAZERREADY:
        // Detection never writes to the keyboard. It only changes whether the
        // optional Razer profile panel is visible.
        if (g_hSettingsDlg) SendMessageW(g_hSettingsDlg, WM_APP_RAZERREADY, 0, 0);
        return 0;

    case WM_QUERYENDSESSION:
        // A query only: allow the session to end. Acting here (and returning FALSE)
        // would veto Windows shutdown/restart.
        return TRUE;

    case WM_ENDSESSION:
        if (wParam) { // the session is actually ending
            if (!g_windows_shutdown) {
                Log("[MysticFight] Windows Shutdown detected...");
                g_windows_shutdown = true;
                // Windows is allowed to terminate a background application as
                // soon as this handler returns. Keep WM_ENDSESSION active only
                // for the bounded device-release phase; the workers remain the
                // sole owners of MSI IPC and Razer HID.
                WakeWorkersForWindowsShutdown();
                WaitForDeviceReleaseOnWindowsShutdown();
            }
            PostQuitMessage(0);
        }
        return 0;

    case WM_CLOSE:
    case WM_DESTROY:
        g_Running = false; PostQuitMessage(0); return 0;
    }
    return DefWindowProc(hWnd, message, wParam, lParam);
}

/**
 * Dynamically binds MSI SDK functions from DLL
 */
static bool BindMSISDK(HMODULE hLib) {
    if (!hLib) return false;

    lpMLAPI_Initialize = (LPMLAPI_Initialize)GetProcAddress(hLib, "MLAPI_Initialize");
    lpMLAPI_GetDeviceInfo = (LPMLAPI_GetDeviceInfo)GetProcAddress(hLib, "MLAPI_GetDeviceInfo");
    lpMLAPI_SetLedColor = (LPMLAPI_SetLedColor)GetProcAddress(hLib, "MLAPI_SetLedColor");
    lpMLAPI_SetLedStyle = (LPMLAPI_SetLedStyle)GetProcAddress(hLib, "MLAPI_SetLedStyle");
    lpMLAPI_SetLedSpeed = (LPMLAPI_SetLedSpeed)GetProcAddress(hLib, "MLAPI_SetLedSpeed");
    lpMLAPI_Release = (LPMLAPI_Release)GetProcAddress(hLib, "MLAPI_Release");
    lpMLAPI_GetDeviceNameEx = (LPMLAPI_GetDeviceNameEx)GetProcAddress(hLib, "MLAPI_GetDeviceNameEx");
    lpMLAPI_GetLedInfo = (LPMLAPI_GetLedInfo)GetProcAddress(hLib, "MLAPI_GetLedInfo");

    if (!lpMLAPI_Initialize || !lpMLAPI_GetDeviceInfo || !lpMLAPI_SetLedColor ||
        !lpMLAPI_SetLedStyle || !lpMLAPI_Release) {
        Log("[MysticFight] Error: Critical MSI SDK functions missing.");
        return false;
    }
    return true;
}

static const char* SdkCommandName(SdkCommand command) {
    switch (command) {
    case SdkCommand::Initialize: return "Initialize";
    case SdkCommand::SetStyle: return "SetStyle";
    case SdkCommand::SetColor: return "SetColor";
    case SdkCommand::Heartbeat: return "Heartbeat";
    case SdkCommand::Shutdown: return "Shutdown";
    default: return "Unknown";
    }
}

static bool PipeReadExact(HANDLE pipe, void* buffer, DWORD bytes) {
    BYTE* cursor = static_cast<BYTE*>(buffer);
    DWORD total = 0;
    while (total < bytes) {
        DWORD received = 0;
        if (!ReadFile(pipe, cursor + total, bytes - total, &received, NULL) || received == 0) return false;
        total += received;
    }
    return true;
}

static bool PipeWriteExact(HANDLE pipe, const void* buffer, DWORD bytes) {
    const BYTE* cursor = static_cast<const BYTE*>(buffer);
    DWORD total = 0;
    while (total < bytes) {
        DWORD written = 0;
        if (!WriteFile(pipe, cursor + total, bytes - total, &written, NULL) || written == 0) return false;
        total += written;
    }
    return true;
}

static void CloseSdkHostHandles() {
    if (g_hSdkRequestWrite) { CloseHandle(g_hSdkRequestWrite); g_hSdkRequestWrite = NULL; }
    if (g_hSdkResponseRead) { CloseHandle(g_hSdkResponseRead); g_hSdkResponseRead = NULL; }
    if (g_hSdkHostProcess) { CloseHandle(g_hSdkHostProcess); g_hSdkHostProcess = NULL; }
    if (g_hSdkJob) { CloseHandle(g_hSdkJob); g_hSdkJob = NULL; }
    g_sdkHostProcessId = 0;
}

static void TerminateSdkHost(const char* reason) {
    if (g_hSdkHostProcess && WaitForSingleObject(g_hSdkHostProcess, 0) == WAIT_TIMEOUT) {
        char msg[256];
        snprintf(msg, sizeof(msg), "[SDK Supervisor] Terminating host pid=%lu reason=%s",
            g_sdkHostProcessId, reason ? reason : "unspecified");
        Log(msg);
        TerminateProcess(g_hSdkHostProcess, 2);
        WaitForSingleObject(g_hSdkHostProcess, 500);
    }
    CloseSdkHostHandles();
}

static bool StartSdkHost() {
    TerminateSdkHost("replace stale host");

    SECURITY_ATTRIBUTES sa = { sizeof(sa), NULL, TRUE };
    HANDLE requestRead = NULL, requestWrite = NULL;
    HANDLE responseRead = NULL, responseWrite = NULL;

    if (!CreatePipe(&requestRead, &requestWrite, &sa, 0) ||
        !CreatePipe(&responseRead, &responseWrite, &sa, 0)) {
        if (requestRead) CloseHandle(requestRead);
        if (requestWrite) CloseHandle(requestWrite);
        if (responseRead) CloseHandle(responseRead);
        if (responseWrite) CloseHandle(responseWrite);
        Log("[SDK Supervisor] Failed to create IPC pipes.");
        return false;
    }

    if (!SetHandleInformation(requestWrite, HANDLE_FLAG_INHERIT, 0) ||
        !SetHandleInformation(responseRead, HANDLE_FLAG_INHERIT, 0)) {
        CloseHandle(requestRead); CloseHandle(requestWrite);
        CloseHandle(responseRead); CloseHandle(responseWrite);
        Log("[SDK Supervisor] Failed to secure parent IPC handles against inheritance.");
        return false;
    }

    wchar_t exePath[MAX_PATH];
    DWORD exePathLength = GetModuleFileNameW(NULL, exePath, MAX_PATH);
    if (exePathLength == 0 || exePathLength >= MAX_PATH) {
        CloseHandle(requestRead); CloseHandle(requestWrite);
        CloseHandle(responseRead); CloseHandle(responseWrite);
        return false;
    }
    exePath[exePathLength] = L'\0';

    std::wstring workDir(exePath, exePathLength);
    size_t lastSlash = workDir.find_last_of(L'\\');
    if (lastSlash != std::wstring::npos) workDir.resize(lastSlash);

    std::wstring commandLine = L"\"" + std::wstring(exePath) + L"\" --sdk-host " +
        std::to_wstring(reinterpret_cast<uintptr_t>(requestRead)) + L" " +
        std::to_wstring(reinterpret_cast<uintptr_t>(responseWrite));
    std::vector<wchar_t> mutableCommand(commandLine.begin(), commandLine.end());
    mutableCommand.push_back(L'\0');

    STARTUPINFOW si = { sizeof(si) };
    PROCESS_INFORMATION pi = {};
    // Keep the child suspended until it belongs to the kill-on-close job. This
    // removes the small startup window in which an orphan host could escape.
    BOOL created = CreateProcessW(exePath, mutableCommand.data(), NULL, NULL, TRUE,
        CREATE_NO_WINDOW | CREATE_SUSPENDED, NULL, workDir.c_str(), &si, &pi);

    CloseHandle(requestRead);
    CloseHandle(responseWrite);

    if (!created) {
        CloseHandle(requestWrite);
        CloseHandle(responseRead);
        char msg[160];
        snprintf(msg, sizeof(msg), "[SDK Supervisor] CreateProcess failed (Error: %lu)", GetLastError());
        Log(msg);
        return false;
    }

    HANDLE job = CreateJobObjectW(NULL, NULL);
    JOBOBJECT_EXTENDED_LIMIT_INFORMATION jobInfo = {};
    jobInfo.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
    if (!job || !SetInformationJobObject(job, JobObjectExtendedLimitInformation,
        &jobInfo, sizeof(jobInfo)) || !AssignProcessToJobObject(job, pi.hProcess)) {
        Log("[SDK Supervisor] Failed to place SDK host in kill-on-close job.");
        TerminateProcess(pi.hProcess, 2);
        WaitForSingleObject(pi.hProcess, 500);
        if (job) CloseHandle(job);
        CloseHandle(pi.hThread);
        CloseHandle(pi.hProcess);
        CloseHandle(requestWrite);
        CloseHandle(responseRead);
        return false;
    }

    if (ResumeThread(pi.hThread) == static_cast<DWORD>(-1)) {
        Log("[SDK Supervisor] Failed to resume isolated SDK host.");
        TerminateProcess(pi.hProcess, 2);
        WaitForSingleObject(pi.hProcess, 500);
        CloseHandle(job);
        CloseHandle(pi.hThread);
        CloseHandle(pi.hProcess);
        CloseHandle(requestWrite);
        CloseHandle(responseRead);
        return false;
    }
    CloseHandle(pi.hThread);

    g_hSdkJob = job;
    g_hSdkHostProcess = pi.hProcess;
    g_hSdkRequestWrite = requestWrite;
    g_hSdkResponseRead = responseRead;
    g_sdkHostProcessId = pi.dwProcessId;
    g_lastSdkProgress = GetTickCount64();

    char msg[160];
    snprintf(msg, sizeof(msg), "[SDK Supervisor] Host started pid=%lu", g_sdkHostProcessId);
    Log(msg);
    return true;
}

enum class SdkResponseWait { Complete, Broken, TimedOut, Cancelled };
enum class SdkCallPhase { Runtime, Shutdown };

static SdkResponseWait ReadSdkResponseWithTimeout(SdkIpcResponse& response,
    DWORD expectedBytes, DWORD timeout, SdkCallPhase phase) {
    BYTE* cursor = reinterpret_cast<BYTE*>(&response);
    DWORD total = 0;
    const ULONGLONG deadline = GetTickCount64() + timeout;
    ULONGLONG exitDeadline = 0;

    while (total < expectedBytes) {
        if (!g_hSdkResponseRead || !g_hSdkHostProcess) return SdkResponseWait::Broken;

        DWORD available = 0;
        if (!PeekNamedPipe(g_hSdkResponseRead, NULL, 0, NULL, &available, NULL)) {
            return SdkResponseWait::Broken;
        }

        if (available > 0) {
            DWORD chunk = min(available, expectedBytes - total);
            DWORD received = 0;
            if (!ReadFile(g_hSdkResponseRead, cursor + total, chunk, &received, NULL) || received == 0) {
                return SdkResponseWait::Broken;
            }
            total += received;
            continue;
        }

        if (WaitForSingleObject(g_hSdkHostProcess, 0) != WAIT_TIMEOUT) {
            return SdkResponseWait::Broken;
        }
        const ULONGLONG now = GetTickCount64();
        if (phase == SdkCallPhase::Runtime && !g_Running) {
            // A nearly finished command can still leave the host usable for
            // releasing the LEDs. A wedged one must give way to shutdown.
            if (exitDeadline == 0) {
                exitDeadline = (std::min)(deadline, now + SDK_EXIT_IN_FLIGHT_GRACE_MS);
            }
            if (now >= exitDeadline) return SdkResponseWait::Cancelled;
        }
        if (now >= deadline) return SdkResponseWait::TimedOut;
        Sleep(10);
    }
    return SdkResponseWait::Complete;
}

static int SendSdkCommand(SdkIpcRequest& request, SdkIpcResponse* responseOut, DWORD timeout,
    SdkCallPhase phase = SdkCallPhase::Runtime) {
    if (phase == SdkCallPhase::Runtime && !g_Running) return SDK_IPC_CANCELLED;
    if (!g_hSdkHostProcess || !g_hSdkRequestWrite || !g_hSdkResponseRead) return SDK_IPC_BROKEN;

    request.magic = SDK_IPC_MAGIC;
    request.version = SDK_IPC_VERSION;
    request.sequence = ++g_sdkSequence;
    const char* opName = SdkCommandName(request.command);
    bool traceEveryCall = request.command != SdkCommand::SetColor && request.command != SdkCommand::Heartbeat;

    if (traceEveryCall) {
        char begin[192];
        snprintf(begin, sizeof(begin), "[SDK IPC] BEGIN seq=%lu op=%s pid=%lu",
            request.sequence, opName, g_sdkHostProcessId);
        Log(begin);
    }

    ULONGLONG started = GetTickCount64();
    if (!PipeWriteExact(g_hSdkRequestWrite, &request, sizeof(request))) {
        Log("[SDK IPC] Command pipe broke while writing.");
        TerminateSdkHost("command pipe write failure");
        return SDK_IPC_BROKEN;
    }

    DWORD expectedBytes = request.command == SdkCommand::Initialize
        ? static_cast<DWORD>(sizeof(SdkIpcResponse))
        : SDK_IPC_RESPONSE_HEADER_SIZE;
    // Reuse one per-thread buffer. The snapshot payload is large, but render
    // commands only clear/read the compact header and do no heap allocation.
    static thread_local SdkIpcResponse response;
    ZeroMemory(&response, expectedBytes);
    const SdkResponseWait wait = ReadSdkResponseWithTimeout(response, expectedBytes, timeout, phase);
    if (wait == SdkResponseWait::Cancelled) {
        TerminateSdkHost("in-flight SDK command cancelled for application exit");
        return SDK_IPC_CANCELLED;
    }
    if (wait != SdkResponseWait::Complete) {
        const bool timedOut = wait == SdkResponseWait::TimedOut;
        char failure[256];
        snprintf(failure, sizeof(failure), "[SDK IPC] %s seq=%lu op=%s elapsed=%llums budget=%lums",
            timedOut ? "TIMEOUT" : "BROKEN", request.sequence, opName,
            GetTickCount64() - started, timeout);
        Log(failure);
        TerminateSdkHost(timedOut ? "SDK call timeout" : "response pipe failure");
        return timedOut ? SDK_IPC_TIMEOUT : SDK_IPC_BROKEN;
    }

    if (response.magic != SDK_IPC_MAGIC || response.version != SDK_IPC_VERSION ||
        response.sequence != request.sequence || response.hostProcessId != g_sdkHostProcessId) {
        Log("[SDK IPC] Invalid response packet; terminating host.");
        TerminateSdkHost("protocol mismatch");
        return SDK_HOST_PROTOCOL_ERROR;
    }
    if (request.command == SdkCommand::Initialize) {
        if (response.deviceCount > SDK_IPC_MAX_DEVICES) {
            Log("[SDK IPC] Invalid device count in initialization response.");
            TerminateSdkHost("invalid snapshot bounds");
            return SDK_HOST_PROTOCOL_ERROR;
        }
        for (DWORD i = 0; i < response.deviceCount; ++i) {
            if (response.devices[i].areaCount > SDK_IPC_MAX_AREAS) {
                Log("[SDK IPC] Invalid LED-area count in initialization response.");
                TerminateSdkHost("invalid snapshot bounds");
                return SDK_HOST_PROTOCOL_ERROR;
            }
        }
    }

    ULONGLONG elapsed = GetTickCount64() - started;
    g_lastSdkProgress = GetTickCount64();
    if (traceEveryCall || response.result != MLAPI_OK || elapsed >= 250) {
        char end[224];
        snprintf(end, sizeof(end), "[SDK IPC] END seq=%lu op=%s result=%d elapsed=%llums",
            request.sequence, opName, response.result, elapsed);
        Log(end);
    }

    if (responseOut) {
        ZeroMemory(responseOut, sizeof(*responseOut));
        memcpy(responseOut, &response, expectedBytes);
    }
    return response.result;
}

static void CopySnapshotToResponse(SdkIpcResponse& response) {
    std::lock_guard<std::mutex> lock(g_hwMutex);
    response.deviceCount = min(static_cast<DWORD>(g_hwSnapshot.size()), SDK_IPC_MAX_DEVICES);
    for (DWORD i = 0; i < response.deviceCount; ++i) {
        const HwDevice& source = g_hwSnapshot[i];
        SdkIpcDevice& target = response.devices[i];
        wcsncpy_s(target.type, source.type.c_str(), _TRUNCATE);
        wcsncpy_s(target.friendly, source.friendly.c_str(), _TRUNCATE);
        target.areaCount = min(static_cast<DWORD>(source.areas.size()), SDK_IPC_MAX_AREAS);
        for (DWORD j = 0; j < target.areaCount; ++j) {
            target.areas[j].index = source.areas[j].index;
            wcsncpy_s(target.areas[j].name, source.areas[j].name.c_str(), _TRUNCATE);
            wcsncpy_s(target.areas[j].animatedReleaseStyle,
                source.areas[j].animatedReleaseStyle.c_str(), _TRUNCATE);
            std::wstring serializedStyles;
            for (const auto& style : source.areas[j].supportedStyles) {
                if (style.empty() || style.size() >= _countof(target.areas[j].animatedReleaseStyle)) {
                    continue;
                }
                const size_t required = style.size() + (serializedStyles.empty() ? 0 : 1);
                if (serializedStyles.size() + required >= _countof(target.areas[j].supportedStyles)) {
                    break;
                }
                if (!serializedStyles.empty()) serializedStyles.push_back(L'\x1f');
                serializedStyles.append(style);
            }
            wcscpy_s(target.areas[j].supportedStyles, serializedStyles.c_str());
        }
    }
}

static int SdkHostMain(HANDLE requestRead, HANDLE responseWrite) {
    g_isSdkHost = true;
    HRESULT coHr = CoInitializeEx(NULL, COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE);
    bool comInitialized = SUCCEEDED(coHr);

    g_hLibrary = LoadLibraryW(L"MysticLight_SDK.dll");
    bool bound = comInitialized && g_hLibrary && BindMSISDK(g_hLibrary);
    bool initialized = false;
    bool running = true;
    auto responseStorage = std::make_unique<SdkIpcResponse>();
    SdkIpcResponse& response = *responseStorage;

    while (running) {
        SdkIpcRequest request = {};
        if (!PipeReadExact(requestRead, &request, sizeof(request))) break;

        DWORD responseBytes = request.command == SdkCommand::Initialize
            ? static_cast<DWORD>(sizeof(SdkIpcResponse))
            : SDK_IPC_RESPONSE_HEADER_SIZE;
        ZeroMemory(&response, responseBytes);
        response.magic = SDK_IPC_MAGIC;
        response.version = SDK_IPC_VERSION;
        response.sequence = request.sequence;
        response.hostProcessId = GetCurrentProcessId();
        response.result = SDK_HOST_PROTOCOL_ERROR;
        response.initializeResult = MLAPI_NOT_INITIALIZED;
        response.deviceInfoResult = MLAPI_NOT_INITIALIZED;

        if (request.magic == SDK_IPC_MAGIC && request.version == SDK_IPC_VERSION) {
            if (!bound) {
                response.result = comInitialized ? SDK_HOST_LOAD_FAILED : SDK_HOST_COM_FAILED;
            }
            else switch (request.command) {
            case SdkCommand::Initialize: {
                if (initialized) {
                    lpMLAPI_Release();
                    initialized = false;
                }
                response.initializeResult = lpMLAPI_Initialize();
                response.result = response.initializeResult;
                if (response.initializeResult == MLAPI_OK) {
                    initialized = true;
                    response.deviceInfoResult = BuildHardwareSnapshot();
                    response.result = response.deviceInfoResult;
                    if (response.result == MLAPI_OK) CopySnapshotToResponse(response);
                }
                break;
            }
            case SdkCommand::SetStyle:
                response.result = initialized
                    ? lpMLAPI_SetLedStyle(_bstr_t(request.device), request.ledIndex, _bstr_t(request.style))
                    : MLAPI_NOT_INITIALIZED;
                break;
            case SdkCommand::SetColor:
                response.result = initialized
                    ? lpMLAPI_SetLedColor(_bstr_t(request.device), request.ledIndex, request.r, request.g, request.b)
                    : MLAPI_NOT_INITIALIZED;
                break;
            case SdkCommand::Heartbeat: {
                SAFEARRAY* types = nullptr;
                SAFEARRAY* counts = nullptr;
                response.result = initialized ? lpMLAPI_GetDeviceInfo(&types, &counts) : MLAPI_NOT_INITIALIZED;
                if (response.result == MLAPI_OK && (!types || !counts)) response.result = MLAPI_ERROR;
                if (types) SafeArrayDestroy(types);
                if (counts) SafeArrayDestroy(counts);
                break;
            }
            case SdkCommand::Shutdown:
                response.result = initialized ? lpMLAPI_Release() : MLAPI_OK;
                initialized = false;
                running = false;
                break;
            default:
                response.result = SDK_HOST_PROTOCOL_ERROR;
                break;
            }
        }

        if (!PipeWriteExact(responseWrite, &response, responseBytes)) break;
    }

    if (initialized && lpMLAPI_Release) lpMLAPI_Release();
    if (g_hLibrary) { FreeLibrary(g_hLibrary); g_hLibrary = NULL; }
    CloseHandle(requestRead);
    CloseHandle(responseWrite);
    if (comInitialized) CoUninitialize();
    return 0;
}

static bool TryRunSdkHostFromCommandLine(int& exitCode) {
    int argc = 0;
    LPWSTR* argv = CommandLineToArgvW(GetCommandLineW(), &argc);
    if (!argv) return false;

    bool isHost = argc == 4 && wcscmp(argv[1], L"--sdk-host") == 0;
    if (isHost) {
        uintptr_t requestHandle = static_cast<uintptr_t>(_wcstoui64(argv[2], NULL, 10));
        uintptr_t responseHandle = static_cast<uintptr_t>(_wcstoui64(argv[3], NULL, 10));
        HANDLE requestRead = reinterpret_cast<HANDLE>(requestHandle);
        HANDLE responseWrite = reinterpret_cast<HANDLE>(responseHandle);
        LocalFree(argv);
        exitCode = SdkHostMain(requestRead, responseWrite);
        return true;
    }

    LocalFree(argv);
    return false;
}
static int SdkSetStyle(const wchar_t* device, DWORD ledIndex, const wchar_t* style,
    SdkCallPhase phase = SdkCallPhase::Runtime) {
    SdkIpcRequest request = {};
    request.command = SdkCommand::SetStyle;
    wcsncpy_s(request.device, device, _TRUNCATE);
    wcsncpy_s(request.style, style, _TRUNCATE);
    request.ledIndex = ledIndex;
    const DWORD timeout = phase == SdkCallPhase::Shutdown
        ? SDK_SHUTDOWN_TIMEOUT_MS : SDK_RENDER_TIMEOUT_MS;
    return SendSdkCommand(request, nullptr, timeout, phase);
}

static int SdkSetColor(const wchar_t* device, DWORD ledIndex, DWORD r, DWORD g, DWORD b,
    DWORD timeout = SDK_RENDER_TIMEOUT_MS) {
    SdkIpcRequest request = {};
    request.command = SdkCommand::SetColor;
    wcsncpy_s(request.device, device, _TRUNCATE);
    request.ledIndex = ledIndex;
    request.r = r;
    request.g = g;
    request.b = b;
    return SendSdkCommand(request, nullptr, timeout);
}

static int SdkHeartbeat() {
    SdkIpcRequest request = {};
    request.command = SdkCommand::Heartbeat;
    return SendSdkCommand(request, nullptr, SDK_HEARTBEAT_TIMEOUT_MS);
}

static std::vector<std::wstring> ParseMsiStyleInventory(const wchar_t* serialized) {
    std::vector<std::wstring> styles;
    if (!serialized || !*serialized) return styles;

    const std::wstring input(serialized);
    size_t start = 0;
    while (start <= input.size()) {
        const size_t end = input.find(L'\x1f', start);
        std::wstring style = input.substr(start,
            end == std::wstring::npos ? std::wstring::npos : end - start);
        if (!style.empty()) styles.push_back(std::move(style));
        if (end == std::wstring::npos) break;
        start = end + 1;
    }
    return styles;
}

static void PublishHardwareSnapshot(const SdkIpcResponse& response) {
    std::vector<HwDevice> snapshot;
    DWORD deviceCount = min(response.deviceCount, SDK_IPC_MAX_DEVICES);
    snapshot.reserve(deviceCount);
    for (DWORD i = 0; i < deviceCount; ++i) {
        HwDevice device;
        device.type = response.devices[i].type;
        device.friendly = response.devices[i].friendly;
        DWORD areaCount = min(response.devices[i].areaCount, SDK_IPC_MAX_AREAS);
        for (DWORD j = 0; j < areaCount; ++j) {
            HwArea area;
            area.index = response.devices[i].areas[j].index;
            area.name = response.devices[i].areas[j].name;
            area.animatedReleaseStyle = response.devices[i].areas[j].animatedReleaseStyle;
            area.supportedStyles = ParseMsiStyleInventory(
                response.devices[i].areas[j].supportedStyles);
            device.areas.push_back(std::move(area));
        }
        snapshot.push_back(std::move(device));
    }

    {
        std::lock_guard<std::mutex> lock(g_hwMutex);
        g_hwSnapshot = std::move(snapshot);
    }

    char message[160];
    snprintf(message, sizeof(message), "[SDK Supervisor] Hardware snapshot published: %lu device(s)",
        response.deviceCount);
    Log(message);
    for (DWORD i = 0; i < deviceCount; ++i) {
        char deviceMessage[LOG_BUFFER_SIZE];
        snprintf(deviceMessage, sizeof(deviceMessage),
            "[SDK Supervisor] Device %lu: %ls (type=%ls, areas=%lu)", i,
            response.devices[i].friendly, response.devices[i].type,
            response.devices[i].areaCount);
        Log(deviceMessage);
        const DWORD loggedAreaCount = min(response.devices[i].areaCount, SDK_IPC_MAX_AREAS);
        for (DWORD j = 0; j < loggedAreaCount; ++j) {
            char areaMessage[LOG_BUFFER_SIZE];
            const wchar_t* style = response.devices[i].areas[j].animatedReleaseStyle[0] == L'\0'
                ? L"<none; will fall back to Off>"
                : response.devices[i].areas[j].animatedReleaseStyle;
            std::wstring supported;
            for (const auto& supportedStyle : ParseMsiStyleInventory(
                response.devices[i].areas[j].supportedStyles)) {
                if (!supported.empty()) supported.append(L", ");
                supported.append(supportedStyle);
            }
            if (supported.empty()) supported = L"<empty>";
            snprintf(areaMessage, sizeof(areaMessage),
                "[SDK Supervisor] Area %lu styles: %ls | release animation candidate: %ls",
                response.devices[i].areas[j].index, supported.c_str(), style);
            Log(areaMessage);
        }
    }
}

static std::wstring FindMsiReleaseStyle(const std::wstring& deviceType,
    const DWORD ledIndex, const std::wstring& preferredStyle) {
    std::lock_guard<std::mutex> lock(g_hwMutex);
    for (const auto& device : g_hwSnapshot) {
        if (device.type != deviceType) continue;
        for (const auto& area : device.areas) {
            if (area.index != ledIndex) continue;
            if (preferredStyle.empty()) return area.animatedReleaseStyle;

            const std::wstring normalizedPreferred = NormalizeMsiStyleName(preferredStyle);
            for (const auto& supported : area.supportedStyles) {
                if (NormalizeMsiStyleName(supported) == normalizedPreferred) return supported;
            }
            return {};
        }
        break;
    }
    return {};
}

static bool StartAndValidateSdk() {
    if (!g_Running || !StartSdkHost()) return false;

    SdkIpcRequest request = {};
    request.command = SdkCommand::Initialize;
    auto response = std::make_unique<SdkIpcResponse>();
    ZeroMemory(response.get(), sizeof(*response));
    int result = SendSdkCommand(request, response.get(), SDK_INIT_TIMEOUT_MS);
    if (result == SDK_IPC_CANCELLED) return false;
    if (result != MLAPI_OK) {
        if (result <= SDK_IPC_TIMEOUT) {
            LogSDKError("SDK host transport/startup", result);
        }
        else if (response->initializeResult != MLAPI_OK) {
            LogSDKError("MLAPI_Initialize (isolated host)", response->initializeResult);
        }
        else if (response->deviceInfoResult != MLAPI_OK) {
            LogSDKError("MLAPI_GetDeviceInfo (isolated host)", response->deviceInfoResult);
        }
        else {
            LogSDKError("SDK host initialize/enumerate", result);
        }
        TerminateSdkHost("initialization or enumeration failed");
        return false;
    }

    PublishHardwareSnapshot(*response);
    g_lastSdkHeartbeatLog = GetTickCount64();
    // Do not issue a provisional lighting command here. The render loop owns
    // every output write and applies only a real sensor-derived state.
    Log("[SDK Supervisor] SDK Online; initialization and enumeration validated.");
    return true;
}

static void ShutdownSdkHost() {
    if (!g_hSdkHostProcess) return;

    SdkIpcRequest request = {};
    request.command = SdkCommand::Shutdown;
    int result = SendSdkCommand(request, nullptr, SDK_SHUTDOWN_TIMEOUT_MS, SdkCallPhase::Shutdown);
    if (result == MLAPI_OK && g_hSdkHostProcess) {
        if (WaitForSingleObject(g_hSdkHostProcess, SDK_SHUTDOWN_TIMEOUT_MS) == WAIT_OBJECT_0) {
            Log("[SDK Supervisor] SDK host stopped cleanly.");
            CloseSdkHostHandles();
            return;
        }
    }
    if (g_hSdkHostProcess) TerminateSdkHost("shutdown deadline exceeded");
}

static void BeginSdkRecovery(const char* reason) {
    if (g_Resetting_sdk.exchange(true)) return;

    char message[256];
    snprintf(message, sizeof(message), "[SDK Supervisor] Recovery requested: %s",
        reason ? reason : "SDK failure threshold reached");
    Log(message);
    g_ResetStage = SdkRecoveryStage::ConnectHost;
    g_ResetTimer = GetTickCount64();
}

/**
 * Tracks SDK health without letting one successful frame erase an unstable
 * sequence. Transport failures enter recovery immediately. A timeout returned
 * by the MSI API can be retried on the same host for a lighting operation.
 */
static bool SafeSDKCall(int result, const char* funcName, bool lightingCall = false) {
    if (result == MLAPI_OK) {
        if (g_sdkSuccessStreak < 10) ++g_sdkSuccessStreak;
        if (g_sdkSuccessStreak >= 10) g_sdkFailCount = 0;
        return true;
    }

    if (result == SDK_IPC_CANCELLED) return false;
    LogSDKError(funcName, result);
    g_sdkSuccessStreak = 0;

    const bool immediateRecovery = (!lightingCall && result == MLAPI_TIMEOUT) ||
        result == MLAPI_NOT_INITIALIZED ||
        result == SDK_IPC_TIMEOUT || result == SDK_IPC_BROKEN ||
        result == SDK_HOST_LOAD_FAILED || result == SDK_HOST_PROTOCOL_ERROR ||
        result == SDK_HOST_COM_FAILED;
    if (immediateRecovery) g_sdkFailCount = MAX_SDK_FAILURES;
    else if (g_sdkFailCount < MAX_SDK_FAILURES) ++g_sdkFailCount;

    if (g_Running && g_sdkFailCount >= MAX_SDK_FAILURES) BeginSdkRecovery(funcName);
    return false;
}

static void LogTaskControlFailure(const char* operation, HRESULT hr) {
    if (SUCCEEDED(hr)) return;
    char message[192];
    snprintf(message, sizeof(message), "[SDK Supervisor] Scheduled-task %s failed: HRESULT=0x%08lX",
        operation, static_cast<unsigned long>(hr));
    Log(message);
}

struct LedRequestSnapshot {
    ULONGLONG generation;
    bool enabled;
};

static LedRequestSnapshot CaptureLedRequest() {
    std::lock_guard<std::mutex> lock(g_ledRequestMutex);
    return { g_ledCommandGeneration, g_LedsEnabled.load() };
}

static bool IsLedRequestCurrent(const LedRequestSnapshot& request) {
    std::lock_guard<std::mutex> lock(g_ledRequestMutex);
    return request.generation == g_ledCommandGeneration &&
        request.enabled == g_LedsEnabled.load();
}

static bool AcknowledgeMsiLedRequest(ULONGLONG& lastAcknowledgedGeneration,
    const LedRequestSnapshot& appliedRequest) {
    if (!IsLedRequestCurrent(appliedRequest)) return false;
    if (appliedRequest.generation <= lastAcknowledgedGeneration) return true;

    lastAcknowledgedGeneration = appliedRequest.generation;
    char trace[160];
    snprintf(trace, sizeof(trace), "[MSI SDK] APPLIED generation=%llu state=%s",
        appliedRequest.generation, appliedRequest.enabled ? "ON" : "OFF");
    Log(trace);
    return true;
}

static void ShowLetsDanceNotification(HWND hWnd) {
    wchar_t startTitle[128];
    swprintf_s(startTitle, L"MysticFight %ls (by tonikelope)", APP_VERSION);
    ShowNotification(hWnd, startTitle, T(STR_NOTIF_LETSDANCE));
}

// Shared thermal color engine used by every lighting controller. Controllers
// keep independent cadence/state, but temperature mapping and smoothing math
// live in one place so MSI and Razer cannot drift algorithmically.
static void CalculateThermalTargetColor(const ThermalScheme& scheme, float temperature,
    DWORD& red, DWORD& green, DWORD& blue) {
    float ratio = 0.0f;
    COLORREF first = 0, second = 0;
    bool interpolate = false;

    if (temperature <= static_cast<float>(scheme.tempLow)) {
        red = GetRValue(scheme.colorLow);
        green = GetGValue(scheme.colorLow);
        blue = GetBValue(scheme.colorLow);
    }
    else if (temperature < static_cast<float>(scheme.tempMed)) {
        const float range = static_cast<float>(scheme.tempMed - scheme.tempLow);
        ratio = range > 0.0f ? (temperature - static_cast<float>(scheme.tempLow)) / range : 0.0f;
        first = scheme.colorLow;
        second = scheme.colorMed;
        interpolate = true;
    }
    else if (temperature < static_cast<float>(scheme.tempHigh)) {
        const float range = static_cast<float>(scheme.tempHigh - scheme.tempMed);
        ratio = range > 0.0f ? (temperature - static_cast<float>(scheme.tempMed)) / range : 0.0f;
        first = scheme.colorMed;
        second = scheme.colorHigh;
        interpolate = true;
    }
    else {
        red = GetRValue(scheme.colorHigh);
        green = GetGValue(scheme.colorHigh);
        blue = GetBValue(scheme.colorHigh);
    }

    if (interpolate) {
        const double r1 = static_cast<double>(GetRValue(first));
        const double g1 = static_cast<double>(GetGValue(first));
        const double b1 = static_cast<double>(GetBValue(first));
        const double r2 = static_cast<double>(GetRValue(second));
        const double g2 = static_cast<double>(GetGValue(second));
        const double b2 = static_cast<double>(GetBValue(second));
        red = static_cast<DWORD>(sqrt(r1 * r1 * (1.0 - ratio) + r2 * r2 * ratio));
        green = static_cast<DWORD>(sqrt(g1 * g1 * (1.0 - ratio) + g2 * g2 * ratio));
        blue = static_cast<DWORD>(sqrt(b1 * b1 * (1.0 - ratio) + b2 * b2 * ratio));
    }
}

static float AdjustedSmoothingFactor(float smoothingFactor, int refreshFPS) {
    float adjusted = smoothingFactor * (25.0f / static_cast<float>(refreshFPS));
    return min(adjusted, 1.0f);
}

static float SmoothColorChannel(float current, DWORD target, float adjustedFactor) {
    return current + (static_cast<float>(target) - current) * adjustedFactor;
}

// ============================================================================
// LED ENGINE THREAD  — sole owner of the MSI SDK
// ============================================================================

// Waits up to `ms` for the engine wake event while draining this thread's message
// queue, so STA COM (Task Scheduler) keeps working. The engine owns no window;
// window messages go to the UI thread.
static void EngineWait(DWORD ms) {
    MsgWaitForMultipleObjectsEx(1, &g_hEngineEvent, ms, QS_ALLINPUT, MWMO_INPUTAVAILABLE);
    MSG m;
    while (PeekMessage(&m, NULL, 0, 0, PM_REMOVE)) { TranslateMessage(&m); DispatchMessage(&m); }
}

static void EngineWaitUntil(const ULONGLONG deadline) {
    const ULONGLONG now = GetTickCount64();
    const DWORD waitMs = deadline <= now ? 1 : static_cast<DWORD>(
        (std::min<ULONGLONG>)(MAXDWORD - 1, deadline - now));
    EngineWait(waitMs);
}

static Config CopyMsiRuntimeConfig(const Config& source) {
    // The MSI render loop can wake at 25 FPS during a transition. Copy only the
    // fields it consumes; per-Razer maps belong to the independent Razer worker.
    Config copy;
    wcscpy_s(copy.targetDevice, source.targetDevice);
    copy.targetLedIndex = source.targetLedIndex;
    copy.controlMsi = source.controlMsi;
    copy.useGeneralThermal = source.useGeneralThermal;
    copy.generalThermal = source.generalThermal;
    copy.msiThermal = source.msiThermal;
    return copy;
}

static bool SameMsiOutputConfig(const Config& left, const Config& right) {
    if (left.controlMsi != right.controlMsi) return false;
    if (!left.controlMsi) return true;
    return wcscmp(left.targetDevice, right.targetDevice) == 0 &&
        left.targetLedIndex == right.targetLedIndex &&
        SameThermalScheme(MsiRuntimeScheme(left), MsiRuntimeScheme(right));
}

static bool SameMsiTargetSelection(const Config& left, const Config& right) {
    if (left.controlMsi != right.controlMsi) return false;
    if (!left.controlMsi) return true;
    return wcscmp(left.targetDevice, right.targetDevice) == 0 &&
        left.targetLedIndex == right.targetLedIndex;
}

static std::wstring MsiScheduleDeviceName(const Config& config) {
    std::lock_guard<std::mutex> lock(g_hwMutex);
    for (const auto& device : g_hwSnapshot) {
        if (device.type == config.targetDevice) {
            return device.friendly.empty() ? device.type : device.friendly;
        }
    }
    return config.targetDevice;
}

static void LogMsiDeviceSchedule(const Config& config, const int refreshFPS,
    const float smoothingFactor, const ReleaseEffect releaseEffect,
    const std::wstring& configuredReleaseStyle) {
    if (!config.controlMsi) {
        Log("[MSI SDK] Schedule: disabled for active profile");
        return;
    }

    std::wstring releaseStyle = L"lights off";
    if (releaseEffect == ReleaseEffect::Animated) {
        const std::wstring resolved = FindMsiReleaseStyle(config.targetDevice,
            static_cast<DWORD>(config.targetLedIndex), configuredReleaseStyle);
        releaseStyle = resolved.empty() ? L"lights off (fallback)" : resolved;
    }
    const std::wstring displayName = MsiScheduleDeviceName(config);
    char message[768] = {};
    snprintf(message, sizeof(message),
        "[MSI SDK] Schedule %ls [%ls; area %d]: %d FPS, smoothing=%.3f, release=%ls",
        displayName.c_str(), config.targetDevice, config.targetLedIndex,
        refreshFPS, smoothingFactor, releaseStyle.c_str());
    Log(message);
}

// The engine owns the supervisor and IPC channel. The vendor SDK itself runs in
// a killable child process, so a permanently blocked MSI call cannot strand the
// UI or prevent bounded recovery.
static void EngineThread(HWND hWnd) {
    HRESULT coHr = CoInitializeEx(NULL, COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE);
    const bool comInitialized = SUCCEEDED(coHr);
    const bool canRestartMsiService = comInitialized || coHr == RPC_E_CHANGED_MODE;
    if (!canRestartMsiService) {
        char message[160];
        snprintf(message, sizeof(message),
            "[SDK Supervisor] Engine COM unavailable (HRESULT=0x%08lX); recovery will retry the isolated host only.",
            static_cast<unsigned long>(coHr));
        Log(message);
    }

    bool msiControlledSinceRelease = false;
    std::wstring msiControlledDevice;
    DWORD msiControlledLedIndex = 0;
    bool msiReleaseFallbackLogged = false;
    enum class MsiOutputMode { Unknown, Off, Search, Steady };
    MsiOutputMode msiOutputMode = MsiOutputMode::Unknown;
    auto markMsiControlled = [&](const Config& config) {
        msiControlledSinceRelease = true;
        msiControlledDevice = config.targetDevice;
        msiControlledLedIndex = static_cast<DWORD>(config.targetLedIndex);
        msiReleaseFallbackLogged = false;
    };

    bool sdkReady = StartAndValidateSdk();
    if (sdkReady && g_Running) {
        g_sdkFailCount = 0;
        g_sdkSuccessStreak = 0;
        SetEvent(g_hHwReadyEvent);
        PostMessage(hWnd, WM_APP_HWREADY, 0, 0);
        PostMessage(hWnd, WM_APP_STATUS, 0, 0);
        PostMessage(hWnd, WM_APP_LETSDANCE, 0, 0);
    }
    else if (g_Running) {
        SetEvent(g_hHwReadyEvent); // unblock first-run settings while recovery proceeds
        BeginSdkRecovery("startup initialization or enumeration failed");
    }

    ULONGLONG nextServiceRestart = 0;
    int lastProcessedVersion = -1;
    bool haveMsiSchedule = false;
    Config previousMsiConfig = {};
    int previousLedRefreshFPS = -1;
    float previousSmoothingFactor = -1.0f;
    ReleaseEffect previousMsiReleaseEffect = ReleaseEffect::Off;
    std::wstring previousMsiReleaseStyle;
    ULONGLONG nextFrameTime = 0;
    ULONGLONG lastAcknowledgedGeneration = 0;
    DWORD targetR = 0, targetG = 0, targetB = 0;
    // A full output refresh (startup, OFF -> ON, profile/target change or SDK
    // recovery) must begin at the current thermal colour. Smoothing is only for
    // subsequent temperature changes; otherwise MSI visibly fades up from black
    // while Razer already applies its first thermal frame directly.
    bool firstThermalFrame = true;
    bool colorTransitionActive = true;

    while (g_Running) {
        Config cfgLocal;
        int configVersion;
        int ledRefreshFPS;
        float smoothingFactor;
        ReleaseEffect msiReleaseEffect;
        std::wstring msiReleaseStyle;
        {
            std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
            cfgLocal = CopyMsiRuntimeConfig(GetRuntimeCfgSafe());
            configVersion = g_ConfigVersion.load();
            ledRefreshFPS = g_RuntimeGlobal.ledRefreshFPS;
            smoothingFactor = g_RuntimeGlobal.smoothingFactor;
            msiReleaseEffect = g_RuntimeGlobal.msiReleaseEffect;
            msiReleaseStyle = g_RuntimeGlobal.msiReleaseStyle;
        }

        if (configVersion != lastProcessedVersion) {
            lastProcessedVersion = configVersion;
            const bool outputChanged = !haveMsiSchedule ||
                !SameMsiOutputConfig(previousMsiConfig, cfgLocal);
            const bool scheduleChanged = outputChanged || !haveMsiSchedule ||
                ledRefreshFPS != previousLedRefreshFPS ||
                smoothingFactor != previousSmoothingFactor ||
                msiReleaseEffect != previousMsiReleaseEffect ||
                msiReleaseStyle != previousMsiReleaseStyle;

            const bool targetSelectionChanged = !haveMsiSchedule ||
                !SameMsiTargetSelection(previousMsiConfig, cfgLocal);
            if (outputChanged && (g_LedsEnabled.load() ||
                targetSelectionChanged)) {
                forceLEDRefresh();
                colorTransitionActive = true;
                nextFrameTime = 0;
                g_pendingStyleChange = true;
            }
            if (scheduleChanged) {
                LogMsiDeviceSchedule(cfgLocal, ledRefreshFPS, smoothingFactor,
                    msiReleaseEffect, msiReleaseStyle);
            }

            previousMsiConfig = cfgLocal;
            previousLedRefreshFPS = ledRefreshFPS;
            previousSmoothingFactor = smoothingFactor;
            previousMsiReleaseEffect = msiReleaseEffect;
            previousMsiReleaseStyle = std::move(msiReleaseStyle);
            haveMsiSchedule = true;
        }

        ULONGLONG currentTime = GetTickCount64();

        if (g_Resetting_sdk) {
            if (currentTime >= g_ResetTimer) {
                switch (g_ResetStage) {
                case SdkRecoveryStage::StopService: {
                    sdkReady = false;
                    TerminateSdkHost("MSI service restart");
                    Log("[SDK Supervisor] Restarting MSI service after an unsuccessful host reconnect.");
                    PostMessage(hWnd, WM_APP_STATUS, 1, 0);
                    HRESULT hrTask = ControlScheduledTask(L"MSI Task Host - LEDKeeper2_Host", false);
                    LogTaskControlFailure("stop", hrTask);
                    KillProcessByName(L"LEDKeeper2.exe");
                    g_ResetTimer = GetTickCount64() + KILL_LEDKEEPER_TASK_WAIT_MS;
                    g_ResetStage = SdkRecoveryStage::StartService;
                    break;
                }
                case SdkRecoveryStage::StartService: {
                    HRESULT hrTask = ControlScheduledTask(L"MSI Task Host - LEDKeeper2_Host", true);
                    LogTaskControlFailure("start", hrTask);
                    const ULONGLONG restartedAt = GetTickCount64();
                    nextServiceRestart = restartedAt + MSI_SERVICE_RESTART_COOLDOWN_MS;
                    g_ResetTimer = restartedAt + RESET_LEDKEEPER_TASK_DELAY_MS;
                    g_ResetStage = SdkRecoveryStage::ConnectHost;
                    break;
                }
                case SdkRecoveryStage::ConnectHost:
                    Log("[SDK Supervisor] Connecting isolated SDK host...");
                    PostMessage(hWnd, WM_APP_STATUS, 2, 0);

                    // Reconnect and enumerate without touching the LEDs. The
                    // normal loop first releases any previous target and then
                    // applies the current requested state through its usual path.
                    sdkReady = StartAndValidateSdk();
                    if (!g_Running) break;
                    if (sdkReady) {
                        g_Resetting_sdk = false;
                        g_sdkFailCount = 0;
                        g_sdkSuccessStreak = 0;
                        msiOutputMode = MsiOutputMode::Unknown;
                        g_pendingStyleChange = true;
                        forceLEDRefresh();
                        colorTransitionActive = true;
                        nextFrameTime = 0;
                        SetEvent(g_hHwReadyEvent);
                        PostMessage(hWnd, WM_APP_HWREADY, 0, 0);
                        PostMessage(hWnd, WM_APP_STATUS, 0, 0);
                        PostMessage(hWnd, WM_APP_LETSDANCE, 0, 0);
                    }
                    else {
                        g_ResetTimer = GetTickCount64();
                        const bool restartService = canRestartMsiService && g_ResetTimer >= nextServiceRestart;
                        g_ResetStage = restartService ? SdkRecoveryStage::StopService
                                                      : SdkRecoveryStage::ConnectHost;
                        Log(restartService
                            ? "[SDK Supervisor] MSI unavailable; restarting service."
                            : "[SDK Supervisor] MSI unavailable; reconnecting isolated host immediately.");
                        PostMessage(hWnd, WM_APP_STATUS, 3, 0);
                    }
                    break;
                }
            }
            if (g_Running && g_Resetting_sdk) {
                if (g_ResetTimer > GetTickCount64()) EngineWaitUntil(g_ResetTimer);
                else EngineWait(0);
            }
            continue;
        }

        bool retryMsiOutput = false;
        const auto applyMsiOutput = [&](int result, const char* operation) {
            const bool applied = SafeSDKCall(result, operation, true);
            retryMsiOutput = !applied;
            return applied;
        };

        const bool controlledTargetStillSelected = cfgLocal.controlMsi &&
            msiControlledDevice == cfgLocal.targetDevice &&
            msiControlledLedIndex == static_cast<DWORD>(cfgLocal.targetLedIndex);
        if (msiControlledSinceRelease && !controlledTargetStillSelected) {
            ReleaseEffect msiReleaseEffect;
            std::wstring msiReleaseStyle;
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                msiReleaseEffect = g_RuntimeGlobal.msiReleaseEffect;
                msiReleaseStyle = g_RuntimeGlobal.msiReleaseStyle;
            }
            std::wstring releaseStyle = L"Off";
            if (msiReleaseEffect == ReleaseEffect::Animated) {
                releaseStyle = FindMsiReleaseStyle(
                    msiControlledDevice, msiControlledLedIndex, msiReleaseStyle);
                if (releaseStyle.empty()) {
                    releaseStyle = L"Off";
                    if (!msiReleaseFallbackLogged) {
                        if (msiReleaseStyle.empty()) {
                            Log("[MysticFight] MSI target exposes no supported automatic color animation; releasing to Off.");
                        }
                        else {
                            char message[256] = {};
                            snprintf(message, sizeof(message),
                                "[MysticFight] MSI target does not expose configured release style %ls; releasing to Off.",
                                msiReleaseStyle.c_str());
                            Log(message);
                        }
                        msiReleaseFallbackLogged = true;
                    }
                }
            }

            const bool released = applyMsiOutput(SdkSetStyle(
                msiControlledDevice.c_str(), msiControlledLedIndex, releaseStyle.c_str()),
                "Apply MSI release style");
            if (released) {
                char message[256] = {};
                snprintf(message, sizeof(message),
                    "[MysticFight] MSI target released with style %ls", releaseStyle.c_str());
                Log(message);
                msiControlledSinceRelease = false;
                msiControlledDevice.clear();
                msiOutputMode = MsiOutputMode::Unknown;
                forceLEDRefresh();
                g_pendingStyleChange = true;
            }

            // Never overwrite ownership with a new target until the previous
            // one has either been released or recovery has re-established IPC.
            if (msiControlledSinceRelease) {
                continue;
            }
        }

        // Per-profile output ownership: keep MSI enumeration/health available
        // for Settings, but issue no lighting command while MSI control is off.
        if (!cfgLocal.controlMsi) {
            currentTime = GetTickCount64();
            if (currentTime - g_lastSdkProgress >= SDK_HEARTBEAT_OFF_INTERVAL_MS) {
                if (SafeSDKCall(SdkHeartbeat(), "SDK heartbeat (MSI output disabled)") &&
                    currentTime - g_lastSdkHeartbeatLog >= SDK_HEARTBEAT_LOG_INTERVAL_MS) {
                    char message[160];
                    snprintf(message, sizeof(message),
                        "[SDK Supervisor] HEARTBEAT ok pid=%lu (MSI output disabled)",
                        g_sdkHostProcessId);
                    Log(message);
                    g_lastSdkHeartbeatLog = currentTime;
                }
            }
            if (!g_Resetting_sdk) EngineWaitUntil(g_lastSdkProgress + SDK_HEARTBEAT_OFF_INTERVAL_MS);
            continue;
        }

        // OFF is an explicit user command and must win even while LHM is being
        // rediscovered. Previously the Searching branch masked it indefinitely.
        if (!g_LedsEnabled) {
            g_pendingStyleChange.exchange(false);
            if (lastR != RGB_LEDS_OFF ||
                msiOutputMode != MsiOutputMode::Off) {
                LedRequestSnapshot request = CaptureLedRequest();
                if (request.enabled) {
                    g_pendingStyleChange = true;
                }
                else {
                    const bool acquiringOutput = !msiControlledSinceRelease;
                    if (applyMsiOutput(
                    SdkSetStyle(
                        cfgLocal.targetDevice, cfgLocal.targetLedIndex, L"Off"),
                        "Apply MSI Off")) {
                        markMsiControlled(cfgLocal);
                        msiOutputMode = MsiOutputMode::Off;
                        lastR = RGB_LEDS_OFF;
                        if (acquiringOutput) {
                            char message[320] = {};
                            snprintf(message, sizeof(message),
                                "[MSI SDK] Output acquired %ls [area %d]: state=OFF",
                                cfgLocal.targetDevice, cfgLocal.targetLedIndex);
                            Log(message);
                        }
                        if (!AcknowledgeMsiLedRequest(lastAcknowledgedGeneration, request)) {
                            g_pendingStyleChange = true;
                        }
                    }
                    else if (!g_Resetting_sdk) {
                        g_pendingStyleChange = true;
                    }
                }
            }
        }
        else if (g_activeSource == DataSource::Searching) {
            if (!g_msiSearchFallbackActive.load()) {
                // Startup discovery is not a lighting command. Hold the
                // existing hardware state until the first valid sample rather
                // than flashing a provisional white frame.
                g_pendingStyleChange.exchange(false);
            }
            else if (g_pendingStyleChange.exchange(false)) {
                LedRequestSnapshot request = CaptureLedRequest();
                if (!request.enabled) {
                    g_pendingStyleChange = true;
                }
                else {
                    bool applied = true;
                    bool styleChanged = false;
                    if (msiOutputMode != MsiOutputMode::Search) {
                        applied = applyMsiOutput(
                            SdkSetStyle(cfgLocal.targetDevice,
                                cfgLocal.targetLedIndex, L"Breath"),
                            "SetLedStyle (Search)");
                        if (applied) {
                            markMsiControlled(cfgLocal);
                            msiOutputMode = MsiOutputMode::Search;
                            styleChanged = true;
                        }
                    }
                    if (applied && (styleChanged || lastR != 255 ||
                        lastG != 255 || lastB != 255)) {
                        if (styleChanged && (!IsLedRequestCurrent(request) ||
                            g_ConfigVersion.load() != configVersion)) {
                            lastR = RGB_LED_REFRESH;
                            g_pendingStyleChange = true;
                            continue;
                        }
                        applied = applyMsiOutput(
                            SdkSetColor(cfgLocal.targetDevice, cfgLocal.targetLedIndex, 255, 255, 255),
                            "SetLedColor (Search)");
                        if (applied) markMsiControlled(cfgLocal);
                    }
                    if (applied) {
                        lastR = 255; lastG = 255; lastB = 255;
                        if (!AcknowledgeMsiLedRequest(lastAcknowledgedGeneration, request)) {
                            g_pendingStyleChange = true;
                        }
                    }
                    else if (!g_Resetting_sdk) {
                        g_pendingStyleChange = true;
                    }
                }
            }
        }
        else if (currentTime >= nextFrameTime || g_pendingStyleChange.load()) {
            const ULONGLONG frameIntervalMs = 1000 / ledRefreshFPS;
            nextFrameTime = currentTime + frameIntervalMs;
            const ThermalScheme& msiScheme = cfgLocal.useGeneralThermal
                ? cfgLocal.generalThermal : cfgLocal.msiThermal;
            const float rawTemp = TemperatureForSensor(msiScheme.sensorId);

            if (rawTemp >= 0.0f) {
                if (g_pendingStyleChange.exchange(false)) {
                    forceLEDRefresh();
                    firstThermalFrame = true;
                    colorTransitionActive = true;
                }

                float temp = floorf(rawTemp * 2.0f + 0.5f) / 2.0f;
                if (temp != lastTemp) {
                    lastTemp = temp;
                    CalculateThermalTargetColor(msiScheme, temp,
                        targetR, targetG, targetB);
                    colorTransitionActive = true;

                    if (firstThermalFrame) {
                        currR = (float)targetR; currG = (float)targetG; currB = (float)targetB;
                        firstThermalFrame = false;
                    }
                }

                if (colorTransitionActive) {
                    const float adjustedFactor = AdjustedSmoothingFactor(
                        smoothingFactor, ledRefreshFPS);
                    currR = SmoothColorChannel(currR.load(), targetR, adjustedFactor);
                    currG = SmoothColorChannel(currG.load(), targetG, adjustedFactor);
                    currB = SmoothColorChannel(currB.load(), targetB, adjustedFactor);
                }

                DWORD sendR = (DWORD)roundf(currR);
                DWORD sendG = (DWORD)roundf(currG);
                DWORD sendB = (DWORD)roundf(currB);
                if (sendR == targetR && sendG == targetG && sendB == targetB) {
                    // Stop the animation clock at the exact visible colour.
                    // Further work is driven by sensor/configuration events.
                    currR = static_cast<float>(targetR);
                    currG = static_cast<float>(targetG);
                    currB = static_cast<float>(targetB);
                    colorTransitionActive = false;
                }
                const bool steadyStyleRequired =
                    msiOutputMode != MsiOutputMode::Steady;
                if (steadyStyleRequired || sendR != lastR ||
                    sendG != lastG || sendB != lastB) {
                    LedRequestSnapshot request = CaptureLedRequest();
                    if (!request.enabled) {
                        g_pendingStyleChange = true;
                    }
                    else {
                        bool applied = true;
                        const bool acquiringOutput = !msiControlledSinceRelease;
                        if (steadyStyleRequired) {
                            applied = applyMsiOutput(
                                SdkSetStyle(cfgLocal.targetDevice, cfgLocal.targetLedIndex, L"Steady"),
                                "SetLedStyle (Steady)");
                            if (applied) {
                                markMsiControlled(cfgLocal);
                                msiOutputMode = MsiOutputMode::Steady;
                            }
                        }
                        if (applied) {
                            if (steadyStyleRequired && (!IsLedRequestCurrent(request) ||
                                g_ConfigVersion.load() != configVersion)) {
                                g_pendingStyleChange = true;
                                continue;
                            }
                            applied = applyMsiOutput(
                                SdkSetColor(cfgLocal.targetDevice, cfgLocal.targetLedIndex, sendR, sendG, sendB),
                                "SetLedColor");
                            if (applied) markMsiControlled(cfgLocal);
                        }
                        if (applied) {
                            if (acquiringOutput) {
                                char message[320] = {};
                                snprintf(message, sizeof(message),
                                    "[MSI SDK] Output acquired %ls [area %d]: "
                                    "style=Steady color=#%02lX%02lX%02lX",
                                    cfgLocal.targetDevice, cfgLocal.targetLedIndex,
                                    sendR, sendG, sendB);
                                Log(message);
                            }
                            lastR = sendR; lastG = sendG; lastB = sendB;
                            if (!AcknowledgeMsiLedRequest(lastAcknowledgedGeneration, request)) {
                                g_pendingStyleChange = true;
                            }
                        }
                    }
                }

                const bool outputPending = sendR != lastR || sendG != lastG ||
                    sendB != lastB;
                if (!colorTransitionActive && !outputPending) nextFrameTime = 0;
            }
            else nextFrameTime = 0;
        }

        if (g_Resetting_sdk) continue;
        if (retryMsiOutput) {
            // Re-read the requested state before sending again. A profile or
            // on/off change can supersede the failed command while IPC is busy.
            nextFrameTime = 0;
            continue;
        }

        currentTime = GetTickCount64();
        // Active render/style traffic already proves the host is responsive.
        // Probe only after a genuinely idle interval, and much less frequently
        // while lights are off because the next real toggle also probes at once.
        ULONGLONG heartbeatInterval = g_LedsEnabled.load()
            ? SDK_HEARTBEAT_ACTIVE_INTERVAL_MS
            : SDK_HEARTBEAT_OFF_INTERVAL_MS;
        if (!g_Resetting_sdk && currentTime - g_lastSdkProgress >= heartbeatInterval) {
            if (SafeSDKCall(SdkHeartbeat(), "SDK heartbeat") &&
                currentTime - g_lastSdkHeartbeatLog >= SDK_HEARTBEAT_LOG_INTERVAL_MS) {
                char message[160];
                snprintf(message, sizeof(message), "[SDK Supervisor] HEARTBEAT ok pid=%lu",
                    g_sdkHostProcessId);
                Log(message);
                g_lastSdkHeartbeatLog = currentTime;
            }
        }

        if (g_Resetting_sdk) continue;

        currentTime = GetTickCount64();
        ULONGLONG nextWake = g_lastSdkProgress + heartbeatInterval;
        const bool lightsEnabled = g_LedsEnabled.load();
        const DataSource activeSource = g_activeSource.load();
        const ThermalScheme& msiScheme = cfgLocal.useGeneralThermal
            ? cfgLocal.generalThermal : cfgLocal.msiThermal;
        const float latestTemperature = TemperatureForSensor(msiScheme.sensorId);
        if (lightsEnabled && activeSource != DataSource::Searching &&
            latestTemperature >= 0.0f) {
            const DWORD desiredR = static_cast<DWORD>(roundf(currR.load()));
            const DWORD desiredG = static_cast<DWORD>(roundf(currG.load()));
            const DWORD desiredB = static_cast<DWORD>(roundf(currB.load()));
            const bool outputPending = desiredR != lastR || desiredG != lastG ||
                desiredB != lastB;
            if (colorTransitionActive || outputPending) {
                if (nextFrameTime == 0) nextFrameTime = currentTime;
                nextWake = (std::min)(nextWake, nextFrameTime);
            }
        }
        if (g_pendingStyleChange.load()) {
            if (!lightsEnabled) {
                nextWake = (std::min)(nextWake,
                    currentTime + MAIN_LOOP_OFF_DELAY_MS);
            }
            else if (activeSource == DataSource::Searching) {
                nextWake = (std::min)(nextWake, currentTime + 100);
            }
            else if (latestTemperature >= 0.0f) {
                nextWake = (std::min)(nextWake,
                    currentTime + (1000 / ledRefreshFPS));
            }
            // With a responsive source but a missing per-device sensor, keep
            // the pending style request intact and sleep until SensorThread
            // publishes a value/config event (or the SDK heartbeat is due).
            // Polling this state at the renderer FPS would only burn CPU.
        }
        EngineWaitUntil(nextWake);
    }

    if (sdkReady && g_hSdkHostProcess && msiControlledSinceRelease) {
        ReleaseEffect releaseEffect;
        std::wstring configuredReleaseStyle;
        {
            std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
            releaseEffect = g_RuntimeGlobal.msiReleaseEffect;
            configuredReleaseStyle = g_RuntimeGlobal.msiReleaseStyle;
        }

        std::wstring releaseStyle = L"Off";
        if (releaseEffect == ReleaseEffect::Animated) {
            releaseStyle = FindMsiReleaseStyle(msiControlledDevice,
                msiControlledLedIndex, configuredReleaseStyle);
            if (releaseStyle.empty()) {
                releaseStyle = L"Off";
                if (configuredReleaseStyle.empty()) {
                    Log("[MysticFight] MSI target exposes no supported automatic color animation; releasing to Off.");
                }
                else {
                    char message[256] = {};
                    snprintf(message, sizeof(message),
                        "[MysticFight] MSI target does not expose configured release style %ls; releasing to Off.",
                        configuredReleaseStyle.c_str());
                    Log(message);
                }
            }
        }
        const int result = SdkSetStyle(msiControlledDevice.c_str(),
            msiControlledLedIndex, releaseStyle.c_str(), SdkCallPhase::Shutdown);
        if (result == MLAPI_OK) {
            char message[256] = {};
            snprintf(message, sizeof(message),
                "[MysticFight] MSI target released on exit with style %ls",
                releaseStyle.c_str());
            Log(message);
        }
        else LogSDKError("Apply MSI release style on exit", result);
    }
    // MLAPI_Release is part of an orderly device hand-off. Do not let
    // WM_ENDSESSION return while the bounded SDK-host shutdown is still in
    // flight, otherwise Windows may terminate us between BEGIN and END.
    ShutdownSdkHost();
    if (g_ResetStage == SdkRecoveryStage::StartService && !g_windows_shutdown) {
        // Finish a service restart interrupted by Exit from the tray.
        LogTaskControlFailure("start on exit", ControlScheduledTask(L"MSI Task Host - LEDKeeper2_Host", true));
    }
    if (g_hMsiReleaseDoneEvent) SetEvent(g_hMsiReleaseDoneEvent);

    Log("[MysticFight] Engine thread BYE BYE");
    if (comInitialized) CoUninitialize();
}

// ============================================================================
// RAZER HID WORKER — independent from the MSI SDK supervisor
// ============================================================================

static bool SameRazerDetection(const RazerOrnataController::DetectionResult& left,
    const RazerOrnataController::DetectionResult& right) {
    return left.detected == right.detected && left.productId == right.productId &&
        left.devicePath == right.devicePath && left.devices == right.devices;
}

static void PublishRazerDetection(HWND hWnd,
    const RazerOrnataController::DetectionResult& detection, const bool forcePublish = false) {
    EnsureRazerDeviceSettings(detection.devices);
    bool changed = false;
    {
        std::lock_guard<std::mutex> lock(g_razerDetectionMutex);
        changed = forcePublish || !SameRazerDetection(g_razerDetection, detection);
        g_razerDetection = detection;
    }
    g_razerDetected = detection.detected;
    g_razerAnyDetected = !detection.devices.empty();
    if (!changed) return;

    if (!detection.devices.empty()) {
        char message[192] = {};
        snprintf(message, sizeof(message),
            "[Razer HID] Read-only detection: %zu compatible physical device(s).",
            detection.devices.size());
        Log(message);
    }
    else if (!forcePublish) {
        Log("[Razer HID] All Razer devices disconnected.");
    }
    PostMessageW(hWnd, WM_APP_RAZERREADY, 0, 0);
}

static bool SendRazerUniformFrame(RazerOrnataController& controller,
    BYTE red, BYTE green, BYTE blue, DWORD frameBudgetMs, const char* operation) {
    const ULONGLONG started = GetTickCount64();
    const bool success = controller.SetUniformColor(red, green, blue);
    const ULONGLONG elapsed = GetTickCount64() - started;

    if (elapsed > frameBudgetMs) {
        char message[192] = {};
        snprintf(message, sizeof(message),
            "[Razer HID] Slow %s transfer: elapsed=%llums budget=%lums",
            operation, elapsed, static_cast<unsigned long>(frameBudgetMs));
        Log(message);
    }
    return success;
}

struct RazerDeviceRuntime {
    RazerOrnataController::DetectedDevice device;
    RazerOrnataController controller;
    bool present = false;
    bool controlledSinceRelease = false;
    bool hasAppliedFrame = false;
    bool lastAppliedEnabled = false;
    BYTE lastAppliedRed = 0;
    BYTE lastAppliedGreen = 0;
    BYTE lastAppliedBlue = 0;
    ULONGLONG lastAppliedGeneration = 0;
    ULONGLONG nextFrame = 0;
    ULONGLONG nextReleaseAttempt = 0;
    ULONGLONG nextOpenAttempt = 0;
    bool firstThermalFrame = true;
    bool colorTransitionActive = true;
    float currentRed = 0.0f;
    float currentGreen = 0.0f;
    float currentBlue = 0.0f;
    DWORD targetRed = 0;
    DWORD targetGreen = 0;
    DWORD targetBlue = 0;
    float lastTemperature = -1.0f;
    ULONGLONG nextColorFrame = 0;
};

static void ResetRazerThermalState(RazerDeviceRuntime& runtime) {
    runtime.firstThermalFrame = true;
    runtime.colorTransitionActive = true;
    runtime.lastTemperature = -1.0f;
    runtime.nextColorFrame = 0;
    runtime.nextFrame = 0;
}

static bool IsRazerRequestPending(const RazerDeviceRuntime& runtime,
    const LedRequestSnapshot& request) {
    return !runtime.hasAppliedFrame ||
        runtime.lastAppliedGeneration < request.generation ||
        runtime.lastAppliedEnabled != request.enabled;
}

static bool IsRazerColorChanged(const RazerDeviceRuntime& runtime,
    const BYTE red, const BYTE green, const BYTE blue) {
    return !runtime.hasAppliedFrame || runtime.lastAppliedRed != red ||
        runtime.lastAppliedGreen != green || runtime.lastAppliedBlue != blue;
}

static std::set<std::wstring> SelectedRazerDeviceKeys(const Config& config,
    const RazerOrnataController::DetectionResult& detection) {
    std::set<std::wstring> selected;
    if (!config.controlRazer) return selected;

    const auto stored = ParseRazerDeviceIds(config.razerDeviceIds.c_str());
    for (const auto& device : detection.devices) {
        if (device.controllable && stored.contains(device.deviceKey)) {
            selected.insert(device.deviceKey);
        }
    }

    // Migrate the old single explicit ControlRazer toggle without ever enabling
    // a new profile by detection alone.
    if (stored.empty()) {
        const auto first = std::find_if(detection.devices.begin(), detection.devices.end(),
            [](const RazerOrnataController::DetectedDevice& device) {
                return device.controllable;
            });
        if (first != detection.devices.end()) selected.insert(first->deviceKey);
    }
    return selected;
}

static bool ApplyRazerReleaseEffect(RazerDeviceRuntime& runtime,
    const ReleaseEffect effect, const bool forceRetry) {
    if (!runtime.controlledSinceRelease || !runtime.present) {
        runtime.controller.Close();
        return !runtime.controlledSinceRelease;
    }
    const ULONGLONG now = GetTickCount64();
    if (!forceRetry && now < runtime.nextReleaseAttempt) {
        runtime.controller.Close();
        return false;
    }
    runtime.nextReleaseAttempt = now + 5000;

    if (!runtime.controller.IsOpen() && !runtime.controller.Open(runtime.device)) {
        char message[512] = {};
        snprintf(message, sizeof(message),
            "[Razer HID] Could not reopen %ls to apply release effect: %ls",
            runtime.device.productName.c_str(), runtime.controller.LastError().c_str());
        Log(message);
        return false;
    }
    const bool released = effect == ReleaseEffect::Animated
        ? runtime.controller.SetSpectrumCycling()
        : runtime.controller.SetLightsOff();
    if (!released) {
        char message[512] = {};
        snprintf(message, sizeof(message),
            "[Razer HID] Could not apply release effect on %ls: %ls",
            runtime.device.productName.c_str(), runtime.controller.LastError().c_str());
        Log(message);
        runtime.controller.Close();
        return false;
    }

    runtime.controlledSinceRelease = false;
    runtime.hasAppliedFrame = false;
    runtime.lastAppliedGeneration = 0;
    runtime.nextFrame = 0;
    runtime.nextReleaseAttempt = 0;
    char message[256] = {};
    snprintf(message, sizeof(message), "[Razer HID] Released %ls with %s",
        runtime.device.productName.c_str(),
        effect == ReleaseEffect::Animated ? "Spectrum Cycling" : "lights off");
    Log(message);
    runtime.controller.Close();
    return true;
}

static bool EnsureRazerOpen(RazerDeviceRuntime& runtime, const ULONGLONG now,
    const ULONGLONG retryDelayMs) {
    if (runtime.controller.IsOpen()) return true;
    // Opening a new HID handle resets the controller-side frame cache. The
    // worker must therefore reapply the desired frame even if its RGB is
    // unchanged from the handle that disappeared.
    runtime.hasAppliedFrame = false;
    if (now < runtime.nextOpenAttempt) return false;
    if (runtime.controller.Open(runtime.device)) {
        runtime.nextOpenAttempt = 0;
        runtime.nextFrame = 0;
        return true;
    }

    char message[512] = {};
    snprintf(message, sizeof(message), "[Razer HID] Cannot open %ls: %ls",
        runtime.device.productName.c_str(), runtime.controller.LastError().c_str());
    Log(message);
    runtime.nextOpenAttempt = now + retryDelayMs;
    return false;
}

static RazerDeviceSettings SettingsForRazerDevice(
    const std::map<std::wstring, RazerDeviceSettings>& settingsByDevice,
    const std::wstring& deviceKey) {
    const auto settings = settingsByDevice.find(deviceKey);
    return settings != settingsByDevice.end() ? settings->second : RazerDeviceSettings{};
}

static const ThermalScheme& ThermalSchemeForRazerDevice(const Config& config,
    const std::wstring& deviceKey) {
    if (config.useGeneralThermal) return config.generalThermal;
    const auto scheme = config.razerThermals.find(deviceKey);
    return scheme != config.razerThermals.end()
        ? scheme->second : config.generalThermal;
}

static bool SameRazerOutputConfig(const Config& left, const Config& right) {
    if (left.controlRazer != right.controlRazer) return false;
    if (!left.controlRazer) return true;

    const auto leftSelected = ParseRazerDeviceIds(left.razerDeviceIds.c_str());
    const auto rightSelected = ParseRazerDeviceIds(right.razerDeviceIds.c_str());
    if (leftSelected != rightSelected) return false;
    if (leftSelected.empty()) {
        return SameThermalScheme(left.generalThermal, right.generalThermal);
    }
    for (const auto& deviceKey : leftSelected) {
        if (!SameThermalScheme(ThermalSchemeForRazerDevice(left, deviceKey),
            ThermalSchemeForRazerDevice(right, deviceKey))) {
            return false;
        }
    }
    return true;
}

static bool SameSelectedRazerSettings(const Config& config,
    const std::map<std::wstring, RazerDeviceSettings>& left,
    const std::map<std::wstring, RazerDeviceSettings>& right) {
    if (!config.controlRazer) return true;
    const auto selected = ParseRazerDeviceIds(config.razerDeviceIds.c_str());
    if (selected.empty()) return SameRazerSettingsMaps(left, right);
    for (const auto& deviceKey : selected) {
        if (!SameRazerDeviceSettings(
            SettingsForRazerDevice(left, deviceKey),
            SettingsForRazerDevice(right, deviceKey))) {
            return false;
        }
    }
    return true;
}

static void LogRazerDeviceSchedule(const RazerDeviceRuntime& runtime,
    const RazerDeviceSettings& settings, const float smoothingFactor) {
    char message[768] = {};
    snprintf(message, sizeof(message),
        "[Razer HID] Schedule %ls [PID 0x%04X]: %d FPS, smoothing=%.3f, release=%s",
        runtime.device.productName.c_str(), runtime.device.productId,
        settings.refreshFPS, smoothingFactor,
        settings.releaseEffect == ReleaseEffect::Animated
        ? "Spectrum Cycling" : "lights off");
    Log(message);
}

static void LogRazerScheduleState(const Config& config,
    const std::set<std::wstring>& availableSelectedKeys,
    const std::map<std::wstring, std::unique_ptr<RazerDeviceRuntime>>& runtimes,
    const std::map<std::wstring, RazerDeviceSettings>& settingsByDevice,
    const float smoothingFactor) {
    const auto configuredKeys = ParseRazerDeviceIds(config.razerDeviceIds.c_str());
    if (!config.controlRazer) {
        Log("[Razer HID] Schedule: disabled for active profile");
        return;
    }

    for (const auto& deviceKey : availableSelectedKeys) {
        const auto runtime = runtimes.find(deviceKey);
        if (runtime == runtimes.end() || !runtime->second->present) continue;
        LogRazerDeviceSchedule(*runtime->second,
            SettingsForRazerDevice(settingsByDevice, deviceKey), smoothingFactor);
    }
    const size_t expectedDevices = configuredKeys.empty() ? 1 : configuredKeys.size();
    if (availableSelectedKeys.size() < expectedDevices) {
        char message[192] = {};
        snprintf(message, sizeof(message),
            "[Razer HID] Schedule: waiting for %zu of %zu selected device(s)",
            expectedDevices - availableSelectedKeys.size(), expectedDevices);
        Log(message);
    }
}

static void LogRazerOutputAcquired(const RazerDeviceRuntime& runtime,
    const bool enabled, const BYTE red, const BYTE green, const BYTE blue) {
    char message[384] = {};
    if (enabled) {
        snprintf(message, sizeof(message),
            "[Razer HID] Output acquired %ls [PID 0x%04X]: color=#%02X%02X%02X",
            runtime.device.productName.c_str(), runtime.device.productId,
            red, green, blue);
    }
    else {
        snprintf(message, sizeof(message),
            "[Razer HID] Output acquired %ls [PID 0x%04X]: state=OFF",
            runtime.device.productName.c_str(), runtime.device.productId);
    }
    Log(message);
}

static void RazerThread(HWND hWnd) {
    constexpr ULONGLONG detectionIntervalMs = 5000;
    std::map<std::wstring, std::unique_ptr<RazerDeviceRuntime>> runtimes;
    std::map<std::wstring, RazerDeviceSettings> deviceSettings;
    RazerOrnataController::DetectionResult detection;
    Config config = {};
    int lastConfigVersion = -1;
    float smoothingFactor = DEF_SMOOTHING_FACTOR;
    bool previousLightsEnabled = g_LedsEnabled.load();
    ULONGLONG nextDetection = 0;
    ULONGLONG lastAcknowledgedLedGeneration = 0;
    bool detectionPublished = false;
    bool haveRazerSchedule = false;
    bool scheduleRefreshPending = false;
    std::set<std::wstring> lastAvailableSelectedKeys;

    while (g_Running) {
        const int configVersion = g_ConfigVersion.load();
        if (configVersion != lastConfigVersion) {
            Config nextConfig;
            float nextSmoothingFactor;
            std::map<std::wstring, RazerDeviceSettings> nextDeviceSettings;
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                nextConfig = GetRuntimeCfgSafe();
                nextSmoothingFactor = g_RuntimeGlobal.smoothingFactor;
                nextDeviceSettings = g_RuntimeGlobal.razerDeviceSettings;
            }
            const bool outputChanged = !haveRazerSchedule ||
                !SameRazerOutputConfig(config, nextConfig);
            const bool smoothingChanged = !haveRazerSchedule ||
                smoothingFactor != nextSmoothingFactor;
            const bool settingsChanged = !haveRazerSchedule ||
                !SameSelectedRazerSettings(nextConfig,
                    deviceSettings, nextDeviceSettings);

            config = std::move(nextConfig);
            smoothingFactor = nextSmoothingFactor;
            deviceSettings = std::move(nextDeviceSettings);
            lastConfigVersion = configVersion;
            if (outputChanged) {
                for (auto& [key, runtime] : runtimes) {
                    ResetRazerThermalState(*runtime);
                }
            }
            else if (settingsChanged) {
                const auto selected = ParseRazerDeviceIds(
                    config.razerDeviceIds.c_str());
                for (auto& [key, runtime] : runtimes) {
                    if (selected.contains(key)) runtime->nextFrame = 0;
                }
            }
            scheduleRefreshPending = scheduleRefreshPending || outputChanged ||
                smoothingChanged || settingsChanged;
        }

        ULONGLONG now = GetTickCount64();
        if (now >= nextDetection) {
            auto currentDetection = RazerOrnataController::Detect();
            PublishRazerDetection(hWnd, currentDetection, !detectionPublished);
            detectionPublished = true;

            std::set<std::wstring> previouslyPresent;
            for (auto& [key, runtime] : runtimes) {
                if (runtime->present) previouslyPresent.insert(key);
                runtime->present = false;
            }
            for (const auto& device : currentDetection.devices) {
                if (!device.controllable) continue;
                auto [it, inserted] = runtimes.try_emplace(device.deviceKey,
                    std::make_unique<RazerDeviceRuntime>());
                RazerDeviceRuntime& runtime = *it->second;
                if (!inserted && (runtime.device.controlPath != device.controlPath ||
                    runtime.device.productId != device.productId)) {
                    runtime.controller.Close();
                    runtime.nextOpenAttempt = now;
                    runtime.hasAppliedFrame = false;
                    runtime.nextFrame = 0;
                }
                runtime.device = device;
                runtime.present = true;
                if (inserted || !previouslyPresent.contains(device.deviceKey)) {
                    runtime.nextFrame = 0;
                    runtime.hasAppliedFrame = false;
                }
            }
            for (auto& [key, runtime] : runtimes) {
                if (!runtime->present) {
                    runtime->controller.Close();
                    runtime->hasAppliedFrame = false;
                    runtime->nextFrame = 0;
                }
            }

            detection = std::move(currentDetection);
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                deviceSettings = g_RuntimeGlobal.razerDeviceSettings;
            }
            nextDetection = now + detectionIntervalMs;
        }

        const auto settingsForKey = [&](const std::wstring& key) {
            return SettingsForRazerDevice(deviceSettings, key);
        };
        const auto selectedKeys = SelectedRazerDeviceKeys(config, detection);
        if (!haveRazerSchedule || selectedKeys != lastAvailableSelectedKeys) {
            scheduleRefreshPending = true;
        }
        if (scheduleRefreshPending) {
            LogRazerScheduleState(config, selectedKeys, runtimes,
                deviceSettings, smoothingFactor);
            scheduleRefreshPending = false;
            lastAvailableSelectedKeys = selectedKeys;
            haveRazerSchedule = true;
        }
        const auto waitForIdleWork = [&]() {
            const ULONGLONG waitNow = GetTickCount64();
            ULONGLONG nextWake = nextDetection;
            for (const auto& [key, runtime] : runtimes) {
                if (runtime->controlledSinceRelease &&
                    runtime->nextReleaseAttempt > waitNow) {
                    nextWake = (std::min)(nextWake, runtime->nextReleaseAttempt);
                }
                if (runtime->present && selectedKeys.contains(key) &&
                    !runtime->controller.IsOpen() &&
                    runtime->nextOpenAttempt > waitNow) {
                    nextWake = (std::min)(nextWake, runtime->nextOpenAttempt);
                }
            }
            const DWORD waitMs = nextWake <= waitNow ? 1 : static_cast<DWORD>(
                (std::min<ULONGLONG>)(detectionIntervalMs, nextWake - waitNow));
            WaitForSingleObject(g_hRazerEvent, waitMs);
        };
        for (auto& [key, runtime] : runtimes) {
            const bool selected = selectedKeys.contains(key);
            if (!runtime->present) {
                runtime->controller.Close();
            }
            else if (!selected) {
                if (runtime->controlledSinceRelease) {
                    ApplyRazerReleaseEffect(*runtime,
                        settingsForKey(key).releaseEffect, false);
                }
                else runtime->controller.Close();
            }
        }

        if (selectedKeys.empty()) {
            waitForIdleWork();
            continue;
        }

        bool anyOpen = false;
        now = GetTickCount64();
        for (const auto& key : selectedKeys) {
            const auto it = runtimes.find(key);
            if (it != runtimes.end() && it->second->present &&
                EnsureRazerOpen(*it->second, now, detectionIntervalMs)) {
                anyOpen = true;
            }
        }
        if (!anyOpen) {
            // A missing KVM-routed device must not turn the worker into a poll
            // loop. Config, sensor and shutdown events still wake it immediately.
            waitForIdleWork();
            continue;
        }

        const bool lightsEnabled = g_LedsEnabled.load();
        if (lightsEnabled != previousLightsEnabled) {
            previousLightsEnabled = lightsEnabled;
            if (lightsEnabled) {
                for (const auto& key : selectedKeys) {
                    const auto runtime = runtimes.find(key);
                    if (runtime != runtimes.end()) ResetRazerThermalState(*runtime->second);
                }
            }
        }

        auto sendToSelected = [&](const BYTE red, const BYTE green, const BYTE blue,
            const char* operation, const LedRequestSnapshot& request) {
            bool anyApplied = false;
            const ULONGLONG sendNow = GetTickCount64();
            for (const auto& key : selectedKeys) {
                const auto it = runtimes.find(key);
                if (it == runtimes.end() || !it->second->present) continue;

                RazerDeviceRuntime& runtime = *it->second;
                const bool requestPending = IsRazerRequestPending(runtime, request);
                const bool colorChanged = IsRazerColorChanged(runtime, red, green, blue);
                if (!requestPending && !colorChanged) continue;
                if (!requestPending && runtime.nextFrame != 0 &&
                    sendNow < runtime.nextFrame) continue;
                if (!EnsureRazerOpen(runtime, sendNow, detectionIntervalMs)) continue;

                const RazerDeviceSettings settings = settingsForKey(key);
                runtime.nextFrame = sendNow + (1000 / settings.refreshFPS);
                const bool firstFrameForHandle = !runtime.hasAppliedFrame;
                if (!SendRazerUniformFrame(runtime.controller, red, green, blue,
                    1000 / settings.refreshFPS, operation)) {
                    char message[512] = {};
                    snprintf(message, sizeof(message), "[Razer HID] %ls %s failed: %ls",
                        runtime.device.productName.c_str(), operation,
                        runtime.controller.LastError().c_str());
                    Log(message);
                    runtime.controller.Close();
                    runtime.hasAppliedFrame = false;
                    runtime.nextOpenAttempt = GetTickCount64() + detectionIntervalMs;
                    continue;
                }

                runtime.controlledSinceRelease = true;
                runtime.nextReleaseAttempt = 0;
                runtime.hasAppliedFrame = true;
                runtime.lastAppliedEnabled = request.enabled;
                runtime.lastAppliedRed = red;
                runtime.lastAppliedGreen = green;
                runtime.lastAppliedBlue = blue;
                runtime.lastAppliedGeneration = request.generation;
                if (firstFrameForHandle) {
                    LogRazerOutputAcquired(runtime, request.enabled, red, green, blue);
                }
                anyApplied = true;
            }

            bool allApplied = true;
            for (const auto& key : selectedKeys) {
                const auto it = runtimes.find(key);
                if (it == runtimes.end() || !it->second->present ||
                    !it->second->hasAppliedFrame ||
                    it->second->lastAppliedGeneration < request.generation ||
                    it->second->lastAppliedEnabled != request.enabled) {
                    allApplied = false;
                    break;
                }
            }
            return std::make_pair(anyApplied, allApplied);
        };

        if (!lightsEnabled) {
            const LedRequestSnapshot request = CaptureLedRequest();
            const auto [anyApplied, allApplied] = sendToSelected(
                0, 0, 0, "OFF frame", request);
            if (anyApplied && allApplied && IsLedRequestCurrent(request) &&
                request.generation > lastAcknowledgedLedGeneration) {
                lastAcknowledgedLedGeneration = request.generation;
                char message[160] = {};
                snprintf(message, sizeof(message),
                    "[Razer HID] APPLIED generation=%llu state=OFF devices=%zu",
                    request.generation, selectedKeys.size());
                Log(message);
            }
            waitForIdleWork();
            continue;
        }

        if (g_activeSource.load() == DataSource::Searching) {
            waitForIdleWork();
            continue;
        }

        const LedRequestSnapshot request = CaptureLedRequest();
        bool anyApplied = false;
        std::set<std::wstring> temperatureReadyKeys;
        const TemperatureSnapshot temperatures = CaptureTemperatureSnapshot();
        now = GetTickCount64();
        for (const auto& key : selectedKeys) {
            const auto it = runtimes.find(key);
            if (it == runtimes.end() || !it->second->present) continue;
            RazerDeviceRuntime& runtime = *it->second;
            const RazerDeviceSettings settings = settingsForKey(key);
            const DWORD frameInterval = 1000 / settings.refreshFPS;
            const ThermalScheme& scheme = ThermalSchemeForRazerDevice(config, key);
            const float rawTemperature = TemperatureFromSnapshot(
                temperatures, scheme.sensorId);
            if (rawTemperature < 0.0f) {
                // Do not spin at the device FPS while only this controller's
                // selected sensor is unavailable. A sensor/config event resumes
                // its pending transition immediately.
                runtime.nextColorFrame = 0;
                continue;
            }
            temperatureReadyKeys.insert(key);
            const float temperature = floorf(rawTemperature * 2.0f + 0.5f) / 2.0f;

            if (runtime.nextColorFrame == 0 || now >= runtime.nextColorFrame) {
                if (temperature != runtime.lastTemperature) {
                    runtime.lastTemperature = temperature;
                    CalculateThermalTargetColor(scheme, temperature,
                        runtime.targetRed, runtime.targetGreen, runtime.targetBlue);
                    runtime.colorTransitionActive = true;
                }

                if (runtime.firstThermalFrame) {
                    runtime.currentRed = static_cast<float>(runtime.targetRed);
                    runtime.currentGreen = static_cast<float>(runtime.targetGreen);
                    runtime.currentBlue = static_cast<float>(runtime.targetBlue);
                    runtime.firstThermalFrame = false;
                }
                else if (runtime.colorTransitionActive) {
                    const float adjustedFactor = AdjustedSmoothingFactor(
                        smoothingFactor, settings.refreshFPS);
                    runtime.currentRed = SmoothColorChannel(runtime.currentRed,
                        runtime.targetRed, adjustedFactor);
                    runtime.currentGreen = SmoothColorChannel(runtime.currentGreen,
                        runtime.targetGreen, adjustedFactor);
                    runtime.currentBlue = SmoothColorChannel(runtime.currentBlue,
                        runtime.targetBlue, adjustedFactor);
                }

                const bool settled =
                    static_cast<DWORD>(roundf(runtime.currentRed)) == runtime.targetRed &&
                    static_cast<DWORD>(roundf(runtime.currentGreen)) == runtime.targetGreen &&
                    static_cast<DWORD>(roundf(runtime.currentBlue)) == runtime.targetBlue;
                if (settled) {
                    runtime.currentRed = static_cast<float>(runtime.targetRed);
                    runtime.currentGreen = static_cast<float>(runtime.targetGreen);
                    runtime.currentBlue = static_cast<float>(runtime.targetBlue);
                    runtime.colorTransitionActive = false;
                    runtime.nextColorFrame = 0;
                }
                else {
                    runtime.colorTransitionActive = true;
                    runtime.nextColorFrame = now + frameInterval;
                }
            }

            const BYTE outputRed = static_cast<BYTE>(roundf(runtime.currentRed));
            const BYTE outputGreen = static_cast<BYTE>(roundf(runtime.currentGreen));
            const BYTE outputBlue = static_cast<BYTE>(roundf(runtime.currentBlue));
            const bool requestPending = IsRazerRequestPending(runtime, request);
            const bool colorChanged = IsRazerColorChanged(
                runtime, outputRed, outputGreen, outputBlue);
            if (!requestPending && !colorChanged) continue;
            if (!requestPending && runtime.nextFrame != 0 && now < runtime.nextFrame) continue;
            if (!EnsureRazerOpen(runtime, now, detectionIntervalMs)) continue;

            runtime.nextFrame = now + frameInterval;
            const bool firstFrameForHandle = !runtime.hasAppliedFrame;
            if (!SendRazerUniformFrame(runtime.controller, outputRed, outputGreen,
                outputBlue, frameInterval, "RGB frame")) {
                char message[512] = {};
                snprintf(message, sizeof(message), "[Razer HID] %ls RGB frame failed: %ls",
                    runtime.device.productName.c_str(), runtime.controller.LastError().c_str());
                Log(message);
                runtime.controller.Close();
                runtime.hasAppliedFrame = false;
                runtime.nextOpenAttempt = GetTickCount64() + detectionIntervalMs;
                continue;
            }

            runtime.controlledSinceRelease = true;
            runtime.nextReleaseAttempt = 0;
            runtime.hasAppliedFrame = true;
            runtime.lastAppliedEnabled = request.enabled;
            runtime.lastAppliedRed = outputRed;
            runtime.lastAppliedGreen = outputGreen;
            runtime.lastAppliedBlue = outputBlue;
            runtime.lastAppliedGeneration = request.generation;
            if (firstFrameForHandle) {
                LogRazerOutputAcquired(runtime, request.enabled,
                    outputRed, outputGreen, outputBlue);
            }
            anyApplied = true;
        }

        bool allApplied = true;
        for (const auto& key : selectedKeys) {
            const auto it = runtimes.find(key);
            if (it == runtimes.end() || !it->second->present ||
                !it->second->hasAppliedFrame ||
                it->second->lastAppliedGeneration < request.generation ||
                it->second->lastAppliedEnabled != request.enabled) {
                allApplied = false;
                break;
            }
        }
        if (anyApplied && allApplied && IsLedRequestCurrent(request) &&
            request.generation > lastAcknowledgedLedGeneration) {
            lastAcknowledgedLedGeneration = request.generation;
            char message[160] = {};
            snprintf(message, sizeof(message),
                "[Razer HID] APPLIED generation=%llu state=ON devices=%zu",
                request.generation, selectedKeys.size());
            Log(message);
        }

        // Every physical device owns both its colour-transition deadline and
        // its HID write deadline. Different schemes and FPS values therefore
        // remain independent without turning stable colours into polling.
        now = GetTickCount64();
        ULONGLONG nextWake = nextDetection;
        for (const auto& key : selectedKeys) {
            const auto it = runtimes.find(key);
            if (it == runtimes.end() || !it->second->present ||
                !temperatureReadyKeys.contains(key)) continue;
            const RazerDeviceRuntime& runtime = *it->second;
            if (runtime.colorTransitionActive && runtime.nextColorFrame != 0) {
                nextWake = (std::min)(nextWake, runtime.nextColorFrame);
            }
            const BYTE outputRed = static_cast<BYTE>(roundf(runtime.currentRed));
            const BYTE outputGreen = static_cast<BYTE>(roundf(runtime.currentGreen));
            const BYTE outputBlue = static_cast<BYTE>(roundf(runtime.currentBlue));
            const bool requestPending = IsRazerRequestPending(runtime, request);
            const bool colorChanged = IsRazerColorChanged(
                runtime, outputRed, outputGreen, outputBlue);
            ULONGLONG deviceWake = 0;
            if (!runtime.controller.IsOpen() && runtime.nextOpenAttempt > now) {
                deviceWake = runtime.nextOpenAttempt;
            }
            else if (requestPending) deviceWake = now;
            else if (colorChanged) {
                deviceWake = runtime.nextFrame > now ? runtime.nextFrame : now;
            }
            if (deviceWake != 0) nextWake = (std::min)(nextWake, deviceWake);
        }
        const DWORD waitMs = nextWake <= now ? 1 : static_cast<DWORD>(
            (std::min<ULONGLONG>)(detectionIntervalMs, nextWake - now));
        WaitForSingleObject(g_hRazerEvent, waitMs);
    }

    for (auto& [key, runtime] : runtimes) {
        if (runtime->controlledSinceRelease) {
            ApplyRazerReleaseEffect(*runtime,
                SettingsForRazerDevice(deviceSettings, key).releaseEffect, true);
        }
    }
    for (auto& [key, runtime] : runtimes) runtime->controller.Close();
    if (g_hRazerReleaseDoneEvent) SetEvent(g_hRazerReleaseDoneEvent);
}
// ============================================================================
// MAIN ENTRY POINT
// ============================================================================

int WINAPI WinMain(_In_ HINSTANCE hInstance, _In_opt_ HINSTANCE hPrevInstance,
    _In_ LPSTR lpCmdLine, _In_ int nCmdShow) {
    // The SDK helper must bypass the UI, mutex, tray and priority setup. It owns
    // the vendor DLL and communicates only through inherited anonymous pipes.
    int sdkHostExit = 0;
    if (TryRunSdkHostFromCommandLine(sdkHostExit)) return sdkHostExit;

    // Basic Process Initialization
    INITCOMMONCONTROLSEX icce = { sizeof(icce),
        ICC_STANDARD_CLASSES | ICC_WIN95_CLASSES | ICC_LISTVIEW_CLASSES };
    InitCommonControlsEx(&icce);
    SetPriorityClass(GetCurrentProcess(), HIGH_PRIORITY_CLASS);
    SetThreadPriority(GetCurrentThread(), THREAD_PRIORITY_TIME_CRITICAL);

    if (FAILED(CoInitializeEx(NULL, COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE))) return 1;

    // Instance Check
    g_hMutex = CreateMutexW(NULL, TRUE, L"Global\\MysticFight_Unique_Mutex");
    if (g_hMutex == NULL || GetLastError() == ERROR_ALREADY_EXISTS) {
        if (g_hMutex) {
            MessageBoxW(NULL, T(STR_MSG_ALREADY_RUNNING), T(STR_MSG_INFO_TITLE), MB_OK | MB_ICONINFORMATION);
            CloseHandle(g_hMutex);
        }
        CoUninitialize();
        return 0;
    }

    HWND hWnd = NULL;
    std::thread sThread;
    std::thread eThread;
    std::thread rThread;

    try {
        {
            // Setup environment
            if (!ExtractMSIDLL()) throw std::runtime_error("DLL preparation failed");

            TrimLogFile();

            char versionMsg[128];
            snprintf(versionMsg, sizeof(versionMsg), "[MysticFight] MysticFight %ls started", APP_VERSION);
            Log(versionMsg);

            bool isFirstRun = (GetFileAttributesW(INI_FILE) == INVALID_FILE_ATTRIBUTES);
            // Restore once, before workers start. LoadSettings also runs when
            // opening the dialog and must not overwrite live lighting requests.
            g_LedsEnabled = GetPrivateProfileIntW(L"Global", L"LightsEnabled", 1, INI_FILE) != 0;
            Log(g_LedsEnabled ? "[LED] Startup state=ON" : "[LED] Startup state=OFF");
            LoadSettings();
            {
                std::lock_guard<std::recursive_mutex> lock(g_cfgMutex);
                g_RuntimeGlobal = g_Global;
            }

            // Register Window Class
            WNDCLASSW wc = { 0 };
            wc.lpfnWndProc = WndProc;
            wc.hInstance = hInstance;
            wc.lpszClassName = L"MysticFight_Class";

            g_hIconColor = (HICON)LoadImageW(hInstance, MAKEINTRESOURCEW(IDI_ICON1), IMAGE_ICON, 0, 0, LR_DEFAULTSIZE | LR_SHARED);
            g_hIconGray = CreateGrayscaleIcon(g_hIconColor);
            wc.hIcon = g_hIconColor;
            
            RegisterClassW(&wc);
            hWnd = CreateWindowExW(0, wc.lpszClassName, L"MysticFight", 0, 0, 0, 0, 0, NULL, NULL, hInstance, NULL);

            // Tray Icon Setup
            NOTIFYICONDATAW nid = { sizeof(NOTIFYICONDATAW), hWnd, 1, NIF_ICON | NIF_MESSAGE | NIF_TIP, WM_TRAYICON };
            nid.hIcon = g_LedsEnabled ? g_hIconColor : g_hIconGray;
            swprintf_s(nid.szTip, L"MysticFight %ls - %ls", APP_VERSION, T(STR_STATUS_INITIALIZING));
            Shell_NotifyIconW(NIM_ADD, &nid);

            Log("[MysticFight] Initializing MSI SDK and LHM HTTP Sensor Thread...");

            // Synchronization events + worker threads. The engine supervises the
            // isolated SDK host; the sensor thread polls LHM over HTTP. This UI
            // thread never blocks on the SDK or network, so the tray stays responsive.
            g_hSensorEvent  = CreateEventW(NULL, FALSE, FALSE, NULL); // auto-reset
            g_hEngineEvent  = CreateEventW(NULL, FALSE, FALSE, NULL); // auto-reset
            g_hRazerEvent   = CreateEventW(NULL, FALSE, FALSE, NULL); // auto-reset
            g_hHwReadyEvent = CreateEventW(NULL, TRUE,  FALSE, NULL); // manual-reset
            g_hMsiReleaseDoneEvent = CreateEventW(NULL, TRUE, FALSE, NULL); // manual-reset
            g_hRazerReleaseDoneEvent = CreateEventW(NULL, TRUE, FALSE, NULL); // manual-reset

            sThread = std::thread(SensorThread);
            eThread = std::thread(EngineThread, hWnd);
            rThread = std::thread(RazerThread, hWnd);

            Log("[MysticFight] Startup: Background LHM search initiated.");

            if (isFirstRun) {
                SaveSettings();
                // Let the engine enumerate the hardware first so the device list fills in.
                WaitForSingleObject(g_hHwReadyEvent, LHM_BOOT_TIMEOUT);
                DialogBoxParamW(hInstance, MAKEINTRESOURCEW(IDD_SETTINGS), hWnd, (DLGPROC)SettingsDlgProc, 0);
            }

            RegisterAppHotkeys(hWnd);
            if (g_RuntimeGlobal.checkForUpdates) StartUpdateCheck(hWnd, true);

            // ================================================================
            // UI MESSAGE LOOP (blocking; 0% CPU when idle)
            // ================================================================
            MSG msg;
            BOOL bRet;
            while (g_Running && (bRet = GetMessage(&msg, NULL, 0, 0)) != 0) {
                if (bRet == -1) break;
                TranslateMessage(&msg);
                DispatchMessage(&msg);
            }
        }
    }
    catch (const std::exception& e) {
        char errBuf[256];
        snprintf(errBuf, sizeof(errBuf), "[MysticFight] CRITICAL EXCEPTION: %s", e.what());
        Log(errBuf);
        MessageBoxA(NULL, errBuf, "MysticFight Crash", MB_OK | MB_ICONERROR);
    }
    catch (...) {
        Log("[MysticFight] CRITICAL UNKNOWN EXCEPTION occurred.");
        MessageBoxW(NULL, T(STR_MSG_UNKNOWN_ERROR), T(STR_MSG_CRASH_TITLE), MB_OK | MB_ICONERROR);
    }

    // ====================================================================
    // Termination — never block shutdown forever.
    // ====================================================================
    g_Running = false;
    if (g_hSensorEvent) SetEvent(g_hSensorEvent); // wake the sensor thread
    if (g_hEngineEvent) SetEvent(g_hEngineEvent); // wake the engine thread
    if (g_hRazerEvent) SetEvent(g_hRazerEvent);   // wake the Razer worker

    // Bounded wait for both workers. A wedged blocking call (SDK or WinHTTP)
    // cannot be cancelled from here, so if a worker does not stop in time we
    // force the process down rather than leaving an unkillable-from-tray app.
    bool cleanStop = true;

    if (eThread.joinable()) {
        if (WaitForSingleObject(eThread.native_handle(), 3000) == WAIT_OBJECT_0) eThread.join();
        else cleanStop = false;
    }
    if (sThread.joinable()) {
        if (WaitForSingleObject(sThread.native_handle(), 2000) == WAIT_OBJECT_0) sThread.join();
        else cleanStop = false;
    }
    if (rThread.joinable()) {
        if (WaitForSingleObject(rThread.native_handle(), 2000) == WAIT_OBJECT_0) rThread.join();
        else cleanStop = false;
    }
    if (g_updateThread.joinable()) {
        if (WaitForSingleObject(g_updateThread.native_handle(), 1000) == WAIT_OBJECT_0) g_updateThread.join();
        else cleanStop = false;
    }
    if (!g_updateHelperLaunched && !g_updateThread.joinable()) {
        AppUpdater::Discard(CurrentUpdateState().prepared);
    }

    // UI-side cleanup (tray icon, hotkeys, single-instance mutex, COM). The SDK
    // was already released by the engine thread.
    FinalCleanup(hWnd);

    Log(cleanStop ? "[MysticFight] Main thread BYE BYE"
                  : "[MysticFight] Worker stuck; forcing process exit");

    if (!cleanStop) {
        // A worker is wedged in a blocking call — force the whole process down
        // so "Exit" from the tray always works.
        TerminateProcess(GetCurrentProcess(), 0);
    }

    return 0;
}

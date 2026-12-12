#ifndef RESOURCE_H
#define RESOURCE_H

#ifndef IDC_STATIC
#define IDC_STATIC -1
#endif

// Main Resources
#define IDI_ICON1                       101
#define IDR_WAV_LIGHTS_ON               102
#define IDR_WAV_LIGHTS_OFF              103
#define IDR_MSI_DLL                     104

// Dialogs
#define IDD_SETTINGS                    105
#define IDD_ABOUT                       106

// Tray Menu
#define ID_TRAY_EXIT                    1001
#define ID_TRAY_CONFIG                  2001
#define ID_TRAY_LOG                     3001
#define ID_TRAY_ABOUT                   4001
#define ID_TRAY_TOGGLE_LEDS				4002

// --- SETTINGS DIALOG CONTROLS ---

// Tabs & Main Buttons
#define IDC_TAB_PROFILES                2000
#define IDC_CHK_STARTUP                 2001
#define IDC_BTN_RESET                   2002
#define IDC_BTN_RESET_ADVANCED          2003
#define IDC_CHK_NOTIFICATIONS           2004

// Profile Inputs
#define IDC_EDIT_LABEL                  2100
#define IDC_CHK_ACTIVE_PROFILE          2101
#define IDC_COMBO_DEVICE                2102
#define IDC_COMBO_AREA                  2103
#define IDC_SENSOR_ID                   2104
#define IDC_EDIT_LHM_SERVER             2105
#define IDC_TEMP_LOW                    2106
#define IDC_TEMP_MED                    2107
#define IDC_TEMP_HIGH                   2108
#define IDC_HEX_LOW                     2109
#define IDC_HEX_MED                     2110
#define IDC_HEX_HIGH                    2111
#define IDC_COMBO_SENSOR_UPDATE         2112
#define IDC_COMBO_LED_FPS               2113
#define IDC_COMBO_SMOOTHING             2114
#define IDC_COMBO_LANGUAGE              2115
#define IDC_COMBO_DATA_SOURCE           2116
#define IDC_CHK_CONTROL_MSI             2117
#define IDC_LIST_RAZER_DEVICES          2118
#define IDC_COMBO_RAZER_FPS             2119
#define IDC_COMBO_MSI_RELEASE           2120
#define IDC_COMBO_RAZER_RELEASE         2121
#define IDC_COMBO_RAZER_DEVICE          2122
#define IDC_TAB_THERMAL_DEVICES         2123
#define IDC_CHK_USE_GENERAL_THERMAL     2124
#define IDC_BTN_DELETE_PROFILE          2125
#define IDC_TAB_SETTINGS_ACTIONS        2126
#define IDC_CHK_UPDATE_STARTUP          2127
#define IDC_BTN_CHECK_UPDATE            2128
#define IDC_BTN_INSTALL_UPDATE          2129
#define IDC_LBL_UPDATE_STATUS           2130

// Profile Groups (CRITICAL: Added IDC_GRP_THRESHOLDS)
#define IDC_GRP_MSI                     2200
#define IDC_GRP_SOURCE                  2201
#define IDC_GRP_ADVANCED                2202
#define IDC_GRP_THRESHOLDS              2203
#define IDC_GRP_LANGUAGE                2204
#define IDC_GRP_DATA_SOURCES            2205
#define IDC_GRP_RAZER                   2206
#define IDC_GRP_LIGHTING_CONTROLLERS    2207
#define IDC_GRP_ADV_RAZER_CONTROLLER    2208
#define IDC_FRAME_THERMAL_CONTENT       2209
#define IDC_GRP_RGB_DEVICES             2210
#define IDC_SEPARATOR_PROFILE           2211

// Profile Labels (Static text needs IDs to be hidden)
#define IDC_LBL_PROFILE_NAME            2300
#define IDC_LBL_DEVICE                  2301
#define IDC_LBL_AREA                    2302
#define IDC_LBL_LOW                     2305
#define IDC_LBL_MED                     2306
#define IDC_LBL_HIGH                    2307
#define IDC_LBL_C1                      2308
#define IDC_LBL_C2                      2309
#define IDC_LBL_C3                      2310
#define IDC_LBL_HEX1                    2311
#define IDC_LBL_HEX2                    2312
#define IDC_LBL_HEX3                    2313
#define IDC_LBL_ADV_SENSOR              2314
#define IDC_LBL_ADV_LED                 2315
#define IDC_LBL_ADV_SMOOTH              2316
#define IDC_LBL_LANGUAGE                2317
#define IDC_LBL_LHM_SERVER              2318
#define IDC_LBL_ADV_RAZER               2320
#define IDC_LBL_ADV_MSI_RELEASE         2321
#define IDC_LBL_ADV_RAZER_RELEASE       2322
#define IDC_LBL_ADV_MSI_FPS             2323

// --- SHORTCUTS LAYER ---
#define IDC_GRP_SHORTCUTS               3000
#define IDC_LBL_TOGGLE                  3001
#define IDC_HK_TOGGLE                   3002
#define IDC_LBL_P1                      3003
#define IDC_HK_P1                       3004
#define IDC_LBL_P2                      3005
#define IDC_HK_P2                       3006
#define IDC_LBL_P3                      3007
#define IDC_HK_P3                       3008
#define IDC_LBL_P4                      3009
#define IDC_HK_P4                       3010
#define IDC_LBL_P5                      3011
#define IDC_HK_P5                       3012
#define IDC_BTN_RESET_SHORTCUTS         3013
#define IDC_SCROLL_HOTKEY_PROFILES      3014
#define IDC_LBL_HOTKEY_CAPTURE          3015

// About Dialog
#define IDC_ABOUT_ICON                  4001
#define IDC_ABOUT_VERSION               4002
#define IDC_GITHUB_LINK                 4003
#define IDC_ABOUT_BY                    4004
#define IDC_ABOUT_DESC                  4005

#endif // RESOURCE_H

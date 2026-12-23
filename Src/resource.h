//==============================================================================
//  File         resource.h
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      Resource ids
//
//  Description  IDB_AXCAD (106) is the toolbox bitmap. AxCADReg.cpp writes the same
//               number into the ToolboxBitmap32 registry value.
//
//  Used by      AxCAD.rc, AxCAD.h
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
#pragma once

#define IDB_AXCAD                106
#define IDD_CONFIG                110   // ScFc: the Config window
#define IDC_CFG_NOTE              1101
#define IDC_CFG_CAD1_CHK            1102
#define IDC_CFG_CAD1_PATH           1103
#define IDC_CFG_CAD1_BROWSE         1104
#define IDC_CFG_CAD2_CHK            1105
#define IDC_CFG_CAD2_PATH           1106
#define IDC_CFG_CAD2_BROWSE         1107
#define IDC_CFG_CAD3_CHK            1108   // Fusion: the ids of a row are CAD1 + 3 * row
#define IDC_CFG_CAD3_PATH           1109
#define IDC_CFG_CAD3_BROWSE         1110
#define IDC_CFG_STATS             1111  // ScFc: opens the CAD Statistics window
#define IDD_STATS                 111   // ScFc: the CAD Statistics window
#define IDC_STAT_TEXT             1120
#define IDC_STAT_CONFIG           1121  // ScFc: opens the Config window
#define IDD_STEPS                 112   // ScFc: the build instructions of a part or the assembly
#define IDC_STEPS_TEXT            1130
#define IDC_STEPS_CLEAR           1131
#define IDC_STEPS_IMPORT          1132
#define IDC_STEPS_EXPORT          1133

# SAFID Louver Free Area Calculator

Desktop application for calculating free area, velocity, and pressure drop for SAFID SSL & STL louvers.

## Quick Start

1. **First time only:** Double-click `INSTALL.bat` to install dependencies
2. **Run:** Double-click `START.bat` to launch the application

## Features

- **SSL (Stationary Louver)** — Fresh Air & Exhaust Air calculations
- **STL (Sand Trap Louver)** — Full pressure drop analysis
- Auto-lookup of free area from built-in SAFID charts (bilinear interpolation)
- Manual free area override when needed
- Pressure drop calculation with bird screen (AMCA rated)
- Neck velocity and 25mm filter PD calculation
- Multi-item schedule with real-time results
- Detail dialog on double-click
- Status indicator (PASS/FAIL at 50 Pa threshold)

## Inputs

| Field | Description |
|-------|-------------|
| Louver Type | STL (Sand Trap) or SSL (Stationary) |
| Application | FA (Fresh Air) or EA (Exhaust Air) — SSL only |
| Model Number | STL-100-Z, STL-110-Z, SSL-100-Z, SSL-110-Z |
| Width (mm) | Louver neck/wall opening width |
| Height (mm) | Louver neck/wall opening height |
| Airflow (LPS) | Air flow in liters per second |
| Free Area ft² | Optional — auto-calculated from chart if blank |
| Qty | Quantity |

## Outputs (per item)

- CFM, m³/s conversions
- Face Area (ft², m²)
- Free Area (ft², m²) — from chart or manual
- Face Velocity (FPM, m/s)
- Free Area Velocity (FPM, m/s)
- % Free Area
- Pressure Drop without Bird Screen (IN.WG, Pa)
- Bird Screen PD (Pa)
- **Total Resistance with Bird Screen (Pa)**
- Neck Velocity (FPM)
- 25mm Filter PD (Pa)

## Embedded Formulas

All formulas are extracted from the SAFID Free Area Excel sheets:
- `SSL-FA,EA` sheet — Free Area Chart (Sq. Ft.)
- `SSL FA VS PD` — Stationary Louver FPM vs Pressure Drop (Fresh Air)
- `SSL EA VS PD` — Stationary Louver FPM vs Pressure Drop (Exhaust Air)
- `STL-FA` sheet — Sand Trap Louver Free Area Chart
- `STL FPM vs PD` — Sand Trap Louver FPM vs Pressure Drop
- `filter FPM vs PD` — 25mm Filter Pressure Drop
- `CALCULATIONS` sheet — All derived formulas

## Key Formulas

```
CFM = LPS × 2.12
Width (inch) = Width (mm) / 25.4
Face Area (ft²) = ((W_mm + 100) × (H_mm + 100) / 1,000,000) × 10.76
Face Velocity (FPM) = CFM / Face Area (ft²)
Free Area Velocity (FPM) = CFM / Free Area (ft²)
PD (Pa) = PD (IN.WG) × 250
Bird Screen PD = (FA Vel m/s)² × 0.602 × 0.32
Total Resistance = PD (Pa) + Bird Screen PD
Neck Velocity (FPM) = (m³/s / (W_mm × H_mm / 1e6)) × 197
```

## Building Standalone .exe

Double-click `BUILD.bat` to create a standalone executable using PyInstaller.
The .exe will be in the `dist/` folder.

## Requirements

- Python 3.10+
- PyQt6

---
SAFID CO. LTD — P.O. Box 15300, Riyadh 11444, K.S.A.

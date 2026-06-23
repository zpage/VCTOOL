# VCTOOL — SAP VC Excel Add-in (VBA)

VBA tools for SAP Variant Configuration (VC) — config profile analysis, variant table management, and BOM operations.

Extracted from `VCE.xlam`, an Excel add-in used in daily VC consultant work.

## Modules

| File | Description |
|------|-------------|
| `src/M_VC_EDITOR.bas` | Main module — UI, config profile analysis, variant table upload/download, BOM reading, OD dependency check |
| `src/C_SAP_FUNC_MODULES.cls` | SAP RFC wrapper class — logon, BAPI/function module calls, result parsing |

## Features

- **SAP Connection** — log on to any SAP system via RFC (RFC_READ_TABLE, BAPI calls)
- **Config Profile Analysis** — read profile, get UI/characteristic groups, input/output analysis
- **Variant Table Tools** — download/upload variant table entries, multi-value support
- **BOM Operations** — read BOM via `CSAP_MAT_BOM_READ` (BOM header + items + sub-items)
- **Classification Data** — get class/characteristic assignments via `BAPI_OBJCL_GETCLASSES`
- **OD Dependency Check** — profile OD read, characteristic input/output classification

## Usage

1. Open the `.xlam` add-in in Excel (requires SAP NCo 3.x DLL registered)
2. The add-in adds a custom ribbon tab with tool buttons
3. Log on to SAP via the connection dialog (uses your SAP credentials — not stored)
4. Use the sheet-based UI to input material numbers and trigger analysis

### SAP Connection Configuration

The add-in uses a logon dialog at runtime — no credentials are hardcoded.  
Configured systems are defined in `systems.json` (not included — create your own based on `systems.template.json`).

## Requirements

- Microsoft Excel 2010+
- SAP .NET Connector (NCo) 3.x (`sapnco.dll` + `sapnco_utils.dll`)
- SAP system access with RFC-enabled function modules

## Key Function Modules Used

| Function Module | Purpose |
|----------------|---------|
| `CARD_CON_PROFILE_READ` | Read config profile |
| `CARD_TABLE_READ_ENTRIES` | Read variant table entries |
| `RFC_READ_TABLE` | Read SAP tables |
| `CSAP_MAT_BOM_READ` | Read material BOM (header + items) |
| `BAPI_OBJCL_GETCLASSES` | Get class assignments for material |
| `BAPI_CLASS_GETDETAIL` | Get class characteristics |
| `BAPI_MATERIAL_GET_DETAIL` | Get material master data |

## Data Privacy

- No SAP credentials, passwords, or connection secrets are stored in this repository
- The `systems.json` file is gitignored — each user provides their own
- Sample data and internal hostnames in commented code have been sanitized:
  - Hostnames → `sap.example.com`
  - Usernames → `USERNAME`
  - Client numbers → `000`

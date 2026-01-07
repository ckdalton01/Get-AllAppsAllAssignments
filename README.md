# Intune App Assignments Export

A PowerShell script that exports all Microsoft Intune application assignments to an Excel file with detailed formatting and assignment information.

## Description

This script connects to Microsoft Graph API to retrieve all mobile applications managed in Intune along with their assignment details. It generates a formatted Excel report showing which apps are assigned to which groups, with assignment intents (Required, Available, Uninstall).

## Prerequisites

### Required PowerShell Modules

1. **Microsoft.Graph**
   ```powershell
   Install-Module Microsoft.Graph -Scope CurrentUser
   ```

2. **ImportExcel**
   ```powershell
   Install-Module ImportExcel -Scope CurrentUser
   ```

### Permissions Required

The script requires the following Microsoft Graph API permissions:
- `DeviceManagementApps.Read.All` - To read Intune app information
- `Group.Read.All` - To read group information

### Azure AD Requirements

- An Azure AD account with appropriate permissions to read Intune applications and groups
- Typically requires one of these roles:
  - Global Administrator
  - Intune Administrator
  - Global Reader (read-only access)


The script will generate `Intune-App-Assignments.xlsx` in the current directory and open it automatically


## Output

The script creates an Excel file with the following columns:

- **AppName**: Display name of the application
- **CreatedDateTime**: When the app was added to Intune
- **AssignmentCount**: Number of assignment groups
- **Assignments**: Detailed assignment information showing Intent → Group Name

### Assignment Format

Each assignment is displayed as:
```
[Intent] -> [Group Name]
```


## Troubleshooting

**Issue**: Module not found error
- **Solution**: Install the required modules using the commands in the Prerequisites section

**Issue**: Access denied when connecting to Microsoft Graph
- **Solution**: Ensure your account has the necessary permissions listed above

**Issue**: Excel file doesn't open automatically
- **Solution**: Navigate to the script directory and open `Intune-App-Assignments.xlsx` manually


## Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

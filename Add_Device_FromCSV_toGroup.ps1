<#
.SYNOPSIS
Adds Intune-managed devices (by DeviceName from a CSV) into a specific Microsoft Entra ID group.

.DESCRIPTION
This script reads a CSV containing device names, looks up each device in Intune (Microsoft Endpoint Manager)
using the Microsoft Graph PowerShell SDK, maps the Intune device to its Entra ID device object, and then
adds that Entra ID device as a member of a target Entra ID group.

What it’s doing:
1) Read a list of device names from a CSV
2) For each name, search Intune managed devices (Get-MgDeviceManagementManagedDevice)
3) Extract AzureAdDeviceId (the link between Intune managed device and Entra device identity)
4) Query Entra directory devices (Get-MgDevice) using that GUID
5) Add the Entra device object to the group (New-MgGroupMemberByRef)

Why this matters:
- Auto-populate device groups for Conditional Access, compliance scoping, or configuration targeting
- Bulk group assignment driven by an approved device inventory list

Author: Rutendo Mazvi + AI
#>

# -------------------------
# CONFIGURATION
# -------------------------
# Path to the CSV that contains device names.
# The CSV is expected to have a column named "DeviceName".
$CsvPath = "/Users/rutendo.mazvi/Downloads/Cleaned_Device_Names.csv"

# Target Entra ID group object ID where devices will be added as members.
$GroupId = "5139ed0c-17bd-4ed1-b535-1c311bf4de55"

# -------------------------
# CONNECT TO MICROSOFT GRAPH
# -------------------------
# Scopes used:
# - Group.ReadWrite.All: add group members
# - Device.Read.All: query directory (Entra) devices
# - DeviceManagementManagedDevices.Read.All: query Intune managed devices
#
# Note: In many tenants these require admin consent.
Connect-MgGraph -Scopes "Group.ReadWrite.All","Device.Read.All","DeviceManagementManagedDevices.Read.All" | Out-Null

# -------------------------
# LOAD DEVICE NAMES FROM CSV
# -------------------------
# Imports the CSV and extracts the DeviceName column into an array.
$names = (Import-Csv $CsvPath).DeviceName

# -------------------------
# PROCESS EACH DEVICE NAME
# -------------------------
foreach ($name in $names) {

  # Skip blanks/nulls (prevents errors and wasted Graph calls)
  if (-not $name) { continue }

  # 1) Look up the device in Intune (Managed Devices)
  # We filter by deviceName.
  # Important: OData filters require single quotes, and single quotes inside values must be escaped.
  # Replace("'", "''") doubles single-quotes to keep the filter valid.
  $md = Get-MgDeviceManagementManagedDevice -Filter "deviceName eq '$($name.Replace("'","''"))'" -All
  if (-not $md) { 
    # If Intune does not have this device, we cannot map it to Entra and add it to the group.
    Write-Host "$name not in Intune"
    continue 
  }

  # 2) Extract the Azure AD device GUID from the Intune managed device record.
  # This is the key link that lets us find the corresponding Entra directory device object.
  $guid = $md.AzureAdDeviceId
  if (-not $guid) { 
    # Some records may not have this populated (device not properly registered/hybrid issues/etc.)
    Write-Host "$name has no AzureAdDeviceId"
    continue 
  }

  # 3) Query the Entra directory device object
  # deviceId in Entra is a GUID-like value that matches AzureAdDeviceId from Intune.
  # ✅ The GUID must be quoted in the OData filter.
  $aad = Get-MgDevice -Filter "deviceId eq '$guid'"
  if (-not $aad) { 
    # If the device isn't found in Entra ID, we can't add it to the group.
    Write-Host "$name no directory device"
    continue 
  }

  # 4) Add the directory device object to the group
  # New-MgGroupMemberByRef expects an @odata.id pointing to the directoryObject resource.
  #
  # ErrorAction SilentlyContinue is used to avoid stopping on duplicates
  # (e.g., "already a member" scenarios).
  New-MgGroupMemberByRef -GroupId $GroupId -BodyParameter @{ 
      '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$($aad.Id)" 
    } -ErrorAction SilentlyContinue

  # Success message (or "already member" case)
  Write-Host "$name added (or already member)"
}

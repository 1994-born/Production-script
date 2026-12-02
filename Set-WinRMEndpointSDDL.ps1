# ============================================================
# Control 3 - WinRM Endpoint SDDL Hardening
# GPO / Scheduled Task Version2
#
# Target Endpoint:
#   Microsoft.PowerShell
#
# Approved AD Group:
#   PROD\ADDS-PRM-WinRM-DC-7.5
#
# Approved Group SID:
#   S-1-5-21-4213491190-1104113103-1668457875-3132
#
# IMPORTANT:
#   This script is NON-INTERACTIVE.
#   It does not use Read-Host or require user input.
# ============================================================

$ErrorActionPreference = "Stop"

# ------------------------------------------------------------
# Configuration
# ------------------------------------------------------------

$EndpointName = "Microsoft.PowerShell"

$ApprovedGroupSID = "S-1-5-21-4213491190-1104113103-1668457875-3132"

$LogDirectory = "C:\INF\WinRM-SDDL-Logs"

$LogFile = Join-Path `
    $LogDirectory `
    "$env:COMPUTERNAME-WinRM-SDDL.log"


# ------------------------------------------------------------
# Create log directory
# ------------------------------------------------------------

New-Item `
    -Path $LogDirectory `
    -ItemType Directory `
    -Force |
    Out-Null


# ------------------------------------------------------------
# Logging function
# ------------------------------------------------------------

function Write-Log {

    param (
        [Parameter(Mandatory = $true)]
        [string]$Message
    )

    $TimeStamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"

    "$TimeStamp - $Message" |
        Out-File `
            -FilePath $LogFile `
            -Append `
            -Encoding UTF8
}


# ------------------------------------------------------------
# Start
# ------------------------------------------------------------

Write-Log "============================================================"
Write-Log "Starting WinRM Endpoint SDDL hardening"
Write-Log "Computer Name: $env:COMPUTERNAME"
Write-Log "Endpoint: $EndpointName"
Write-Log "Approved Group SID: $ApprovedGroupSID"

try {

    $CurrentIdentity = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

    Write-Log "Running as: $CurrentIdentity"


    # --------------------------------------------------------
    # Verify endpoint exists
    # --------------------------------------------------------

    Write-Log "Checking WinRM endpoint..."

    $Endpoint = Get-PSSessionConfiguration `
        -Name $EndpointName `
        -ErrorAction Stop

    if (-not $Endpoint) {

        throw "WinRM endpoint '$EndpointName' was not found."
    }

    Write-Log "WinRM endpoint found."


    # --------------------------------------------------------
    # Display current SDDL
    # --------------------------------------------------------

    $CurrentSDDL = $Endpoint.SecurityDescriptorSddl

    Write-Log "Current endpoint SDDL:"
    Write-Log $CurrentSDDL


    # --------------------------------------------------------
    # Build new restricted SDDL
    #
    # Access is granted to the approved AD security group SID.
    #
    # GA = Generic All
    # --------------------------------------------------------

    $NewSDDL = "O:NSG:BAD:P(A;;GA;;;$ApprovedGroupSID)S:P(AU;FA;GA;;;WD)(AU;SA;GXGW;;;WD)"


    Write-Log "New endpoint SDDL:"
    Write-Log $NewSDDL


    # --------------------------------------------------------
    # Apply SDDL
    # --------------------------------------------------------

    Write-Log "Applying new WinRM endpoint SDDL..."

    Set-PSSessionConfiguration `
        -Name $EndpointName `
        -SecurityDescriptorSddl $NewSDDL `
        -Force `
        -ErrorAction Stop

    Write-Log "Set-PSSessionConfiguration completed successfully."


    # --------------------------------------------------------
    # Allow endpoint configuration to refresh
    # --------------------------------------------------------

    Start-Sleep -Seconds 3


    # --------------------------------------------------------
    # Read endpoint configuration again
    # --------------------------------------------------------

    Write-Log "Reading endpoint configuration after change..."

    $UpdatedEndpoint = Get-PSSessionConfiguration `
        -Name $EndpointName `
        -ErrorAction Stop


    $ActualSDDL = $UpdatedEndpoint.SecurityDescriptorSddl

    $ActualPermission = $UpdatedEndpoint.Permission


    # --------------------------------------------------------
    # Log resulting SDDL
    # --------------------------------------------------------

    Write-Log "Resulting endpoint SDDL:"
    Write-Log $ActualSDDL


    # --------------------------------------------------------
    # Log resulting permissions
    # --------------------------------------------------------

    Write-Log "Resulting endpoint permissions:"
    Write-Log $ActualPermission


    # --------------------------------------------------------
    # Verify approved SID exists
    # --------------------------------------------------------

    if ($ActualSDDL -notmatch [regex]::Escape($ApprovedGroupSID)) {

        Write-Log "ERROR: Approved group SID was NOT found in resulting SDDL."

        throw "Verification failed. Approved group SID is missing from the endpoint SDDL."
    }


    Write-Log "SUCCESS: Approved group SID is present in resulting SDDL."


    # --------------------------------------------------------
    # Verify unwanted broad ACEs are not present
    #
    # BA = Built-in Administrators
    # IU = Interactive Users
    # RM = Remote Management Users
    # --------------------------------------------------------

    if ($ActualSDDL -match "\(A;;GA;;;BA\)") {

        Write-Log "WARNING: BUILTIN\Administrators ACE is still present."
    }
    else {

        Write-Log "Verified: BUILTIN\Administrators ACE is not present."
    }


    if ($ActualSDDL -match "\(A;;GA;;;IU\)") {

        Write-Log "WARNING: NT AUTHORITY\INTERACTIVE ACE is still present."
    }
    else {

        Write-Log "Verified: NT AUTHORITY\INTERACTIVE ACE is not present."
    }


    if ($ActualSDDL -match "\(A;;GA;;;RM\)") {

        Write-Log "WARNING: BUILTIN\Remote Management Users ACE is still present."
    }
    else {

        Write-Log "Verified: BUILTIN\Remote Management Users ACE is not present."
    }


    # --------------------------------------------------------
    # Final success
    # --------------------------------------------------------

    Write-Log "============================================================"
    Write-Log "SUCCESS: WinRM Endpoint SDDL hardening completed."
    Write-Log "============================================================"

    exit 0

}
catch {

    Write-Log "============================================================"
    Write-Log "ERROR: WinRM Endpoint SDDL hardening FAILED."
    Write-Log "Error message: $($_.Exception.Message)"
    Write-Log "============================================================"

    exit 1
}
```

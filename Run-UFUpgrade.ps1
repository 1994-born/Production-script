Import-Module VMware.PowerCLI

# Connect to vCenter
$vc = Connect-VIServer -Server "els-vrt-vsa-01p.prod.local"

if (!$vc) {
    Write-Host "Failed to connect to vCenter."
    exit
}

Write-Host "Connected to vCenter:" $vc.Name

# Windows Guest OS credentials
$cred = Get-Credential

# VM List
$servers = Get-Content "C:\INF\servers.txt"

foreach ($server in $servers) {

    Write-Host ""
    Write-Host "==================================="
    Write-Host "Processing $server"
    Write-Host "==================================="

    try {

        $result = Invoke-VMScript `
            -VM $server `
            -GuestCredential $cred `
            -ScriptType PowerShell `
            -ScriptText '

$msiPath = "C:\INF\splunkforwarder-10.2.3-4d61cf8a5c0c-windows-x64.msi"
$logPath = "C:\INF\UFUpgrade.log"

Write-Host "Checking MSI..."

if (!(Test-Path $msiPath)) {
    Write-Host "MSI NOT FOUND: $msiPath"
    exit 1
}

Write-Host "Stopping SplunkForwarder..."

Stop-Service -Name SplunkForwarder -Force -ErrorAction SilentlyContinue

Start-Sleep -Seconds 10

Write-Host "Installing Splunk UF 10.2.3..."

$arguments = "/i `"$msiPath`" AGREETOLICENSE=Yes /quiet /norestart /L*v `"$logPath`""

$process = Start-Process `
    -FilePath "msiexec.exe" `
    -ArgumentList $arguments `
    -Wait `
    -PassThru

Write-Host "MSI Exit Code: $($process.ExitCode)"

if ($process.ExitCode -eq 0 -or $process.ExitCode -eq 3010) {

    Write-Host "Upgrade completed successfully."

    Start-Service -Name SplunkForwarder -ErrorAction SilentlyContinue

    Start-Sleep -Seconds 10

    & "C:\Program Files\SplunkUniversalForwarder\bin\splunk.exe" version

}
else {

    Write-Host "Upgrade failed with exit code: $($process.ExitCode)"
    Write-Host "Review log: $logPath"

}
'

        Write-Host $result.ScriptOutput

    }
    catch {

        Write-Host "FAILED: $server"
        Write-Host $_.Exception.Message

    }
}

Disconnect-VIServer * -Confirm:$false
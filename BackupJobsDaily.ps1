 #Version2
 #Variables
 $pathToOutput = "C:\DruvaReports\"
 $pathToVMSets = "C:\Users\michael_admin\OneDrive - Material\Documents - Material IT Infrastructure\General\Druva\BackupSets\VMwareBackupSet_2024_02_28.xlsx"
 $dt = Get-date -Format "yyyy-MM-dd"
 $dn = (Get-date).adddays(-1).ToString("yyyy_MM_dd")
 $exName = "DruvaDailyReport_" + $dn +".xlsx"
 $pathToOutputFile = $pathToOutput + $exName
 $url = "https://apis.druva.com/phoenix/vmware/v1/orgs/0/reports/jobs/backups?fromTime=" + $dt +"T00:00:00Z&toTime=" + $dt + "T23:59:59Z&sortOrder=DESC"
 $url2 = "https://apis.druva.com/phoenix/fileserver/v1/orgs/0/reports/jobs/backups?fromTime=" + $dt +"T00:00:00Z&toTime=" + $dt + "T23:59:59Z&sortOrder=DESC"
 $url3 = "https://apis.druva.com/phoenix/nas/v1/orgs/0/reports/jobs/backups?fromTime=" + $dt +"T00:00:00Z&toTime=" + $dt + "T23:59:59Z&sortOrder=DESC"
 
 #Parameters
 [System.Collections.ArrayList]$VMJobs = @()
 [System.Collections.ArrayList]$fileJobs = @()
 [System.Collections.ArrayList]$nasJobs = @()
 $vmbackupset = Import-Excel $pathToVMSets
 
 #auth Key settings
 $headers=@{}
 $headers.Add("accept", "application/json")
 $headers.Add("content-type", "application/x-www-form-urlencoded")
 $headers.Add("authorization", "Basic b1lCbmx2SmYzaDl0TEgySHFqNjgyRnFvcTNYNkt4ZzE6ZWlUdmVZYXJiOFFISVl2SWFaM29XM2xaekVUbWtHbnQ=")
 $auth = Invoke-RestMethod -Uri 'https://apis-us0.druva.com/token' -Method POST -Headers $headers -ContentType 'application/x-www-form-urlencoded' -Body 'scope=read&grant_type=client_credentials'
 
 $headers1 = New-Object "System.Collections.Generic.Dictionary[[String],[String]]"
 $headers1.Add("Host", "apis-us0.druva.com")
 $headers1.Add("Accept", "application/json")
 $headers1.Add("Authorization", "Bearer " + $auth.access_token)
 $response = Invoke-RestMethod $url -Method 'GET' -Headers $headers1
 $response2 = Invoke-RestMethod $url2 -Method 'GET' -Headers $headers1
 $response3 = Invoke-RestMethod $url3 -Method 'GET' -Headers $headers1
 
 #Breaking up the array json for VMware backups
 $response.jobs | ForEach-Object {
     $backupsetID = $_.backupsetID
     $jobID = $_.jobID
     $organizationName = $_.organizationName
     $jobType = $_.jobType
     $organizationID = $_.organizationID
     $vmName = $_.vmName
     $backupProxyName = $_.backupProxyName
     $backupPolicyName = $_.backupPolicyName
     $backupPolicyID = $_.backupPolicyID
     $cbtStatus = $_.cbtStatus
     $executionDetails = $_.executionDetails | ForEach-Object {
         $startTime = $_.startTime
         $endTime = $_.endTime
         $status = $_.status
         $errorCode = $_.errorCode
         $errorMessage = $_.errorMessage
     }
     $estimationDetails = $_.estimationDetails | ForEach-Object {
         $sourceDataScanned = $_.sourceDataScanned
         $sourceDataScannedInBytes = $_.sourceDataScannedInBytes
         $dataScanned = $_.dataScanned
         $disksModified = $_.disksModified
         $disksAdded = $_.disksAdded
         $disksRemoved = $_.disksRemoved
     }
     $dataTransfer = $_.dataTransfer | ForEach-Object {
         $dataTransferCloud = $_.dataTransferCloud
         $dataTransferCloudInBytes = $_.dataTransferCloudInBytes
         $dataTransferCache = $_.dataTransferCache
         $dataTransferCacheInBytes = $_.dataTransferCacheInBytes
         $backupDuration = $_.backupDuration
         $backupDurationInSeconds = $_.backupDurationInSeconds
         $backupSpeed = $_.backupSpeed
         $backupSpeedInKBps = $_.backupSpeedInKBps
         $bandwidthConsumed = $_.bandwidthConsumed
         $bandwidthConsumedInKBps = $_.bandwidthConsumedInKBps
     }
     $environmentDetails = $_.environmentDetails | ForEach-Object {
         $diskReadRate = $_.diskReadRate
         $diskReadRateInKBps = $_.diskReadRateInKBps
         $networkRetries = $_.networkRetries
         $networkRetryDuration = $_.networkRetryDuration
         $networkRetryDurationInSeconds = $_.networkRetryDurationInSeconds
     }
 
 #Grabbing VM ID to re-run backups with API
 if ($vmName -in $vmbackupset.Name) {
     $index = ($vmbackupset.Name).IndexOf($vmName)
     $vmIDs = $vmbackupset[$index].vmID
 } else {
     $vmIDs = 0
 }
 
 #ArrayList variables
 $vJobs = [PSCustomObject]@{
     'backupsetID' = $backupsetID;
     'jobID' = $jobID;
     'organizationName' = $organizationName;
     'jobType' = $jobType;
     'organizationID' = $organizationID;
     'vmName' = $vmName;
     'vmID' = $vmIDs;
     'backupProxyName' = $backupProxyName;
     'backupPolicyName' = $backupPolicyName;
     'backupPolicyID' = $backupPolicyID;
     'cbtStatus' = $cbtStatus;
     'StartTime' = $startTime;
     'EndTime' = $endTime;
     'Status' = $status;
     'ErrorCode' = $errorCode;
     'ErrorMessage' = $errorMessage;
     'SourceDataScanned' = $sourceDataScanned;
     'SourceDataScannedInBytes' = $sourceDataScannedInBytes;
     'dataScanned' = $dataScanned;
     'disksModified' = $disksModified;
     'disksAdded' = $disksAdded;
     'disksRemoved' = $disksRemoved;
     'dataTransferCloud' = $dataTransferCloud;
     'dataTransferCloudInBytes' = $dataTransferCloudInBytes;
     'dataTransferCache' = $dataTransferCache;
     'dataTransferCacheInBytes' = $dataTransferCacheInBytes;
     'backupDuration' = $backupDuration;
     'backupDurationInSeconds' = $backupDurationInSeconds;
     'backupSpeed' = $backupSpeed;
     'backupSpeedInKBps' = $backupSpeedInKBps;
     'bandwidthConsumed' = $bandwidthConsumed;
     'bandwidthConsumedInKBps' = $bandwidthConsumedInKBps;
     'diskReadRate' = $diskReadRate;
     'diskReadRateInKBps' = $diskReadRateInKBps;
     'networkRetries' = $networkRetries;
     'networkRetryDuration' = $networkRetryDuration;
     'networkRetryDurationInSeconds' = $networkRetryDurationInSeconds
 }
 
 #Add value to the 
 $VMJobs.Add($vJobs)
 
 } #End of the ForEach VMware jobs
 $response = $null
 
 #Json breakdown of file server backups
 $response2.jobs | ForEach-Object {
     $jobID =$_.jobID
     $jobType = $_.jobType
     $serverName = $_.serverName
     $backupContent = $_.backupContent | ForEach-Object {
         $ruleName = $_.ruleName
         $backupContent = $_.backupContent | ForEach-Object {
             $includeFolders = $_.includeFolders
             $excludeFolders = $_.excludeFolders
             $isCaseInsensitive = $_.isCaseInsensitive
             }}
     $backupPolicyID = $_.backupPolicyID
     $backupPolicyName = $_.backupPolicyName
     $backupsetID = $_.backupsetID
     $executionDetails = $_.executionDetails | ForEach-Object {
         $startTime = $_.startTime
         $endTime = $_.endTime
         $status = $_.status
         $errorCode = $_.errorCode
         $errorMessage = $_.errorMessage
         $scanMode = $_.scanMode
         $preScriptStatus = $_.preScriptStatus
         $postScriptStatus = $_.preScriptStatus
     }
     $estimationDetails = $_.estimationDetails | ForEach-Object {
         $sourceDataScanned = $_.sourceDataScanned
         $filesChanged = $_.filesChanged
         $filesAdded = $_.filesAdded
         $filesRemoved = $_.filesRemoved
         $estimationTimeTaken = $_.estimationTimeTaken
     }
     $dataTransfer = $_.dataTransfer | ForEach-Object {
         $dataTransferCloud = $_.dataTransferCloud
         $backupDuration = $_.backupDuration
         $backupSpeed = $_.backupSpeed
         $bandwidthConsumed = $_.bandwidthConsumed
     }
     $environmentDetails = $_.environmentDetails | ForEach-Object {
         $diskReadRate = $_.diskReadRate
         $networkRetries = $_.networkRetries
         $networkRetryDuration = $_.networkRetryDuration
     }
     #changing Inculded folders lsit to String
     $a = $includeFolders -join ","
     $a = $a.Insert(0,'"')
     $a = $a.Insert(($a.length),'"')
 
     #changing Exculded folders lsit to String
     $b = $excludeFolders -join ","
     $b = $b.Insert(0,'"')
     $b = $b.Insert(($b.length),'"')
 
 $fjob = [PSCustomObject]@{
     'jobID' =$jobID;
     'backupsetID' = $backupsetID;
     'jobType' = $jobType;
     'serverName' = $serverName;
     'ContentRule' = $ruleName;
     'ContentIncludeFolders' = $a;
     'ContentExcludeFolders' = $b;
     'ContentCaseInsenstitive' = $isCaseInsensitive;
     'backupPolicyID' = $backupPolicyID;
     'backupPolicyName' = $backupPolicyName;
     'startTime' = $startTime;
     'endTime' = $endTime;
     'Backup Status' = $status;
     'errorCode' = $errorCode;
     'errorMessage' = $errorMessage;
     'scanMode' = $scanMode;
     'preScriptStatus' = $preScriptStatus;
     'postScriptStatus' = $preScriptStatus;
     'sourceDataScanned' = $sourceDataScanned;
     'filesChanged' = $filesChanged;
     'filesAdded' = $filesAdded;
     'filesRemoved' = $filesRemoved;
     'estimationTimeTaken' = $estimationTimeTaken;
     'dataTransferCloud' = $dataTransferCloud;
     'backupDuration' = $backupDuration;
     'backupSpeed' = $backupSpeed;
     'bandwidthConsumed' = $bandwidthConsumed;
     'diskReadRate' = $diskReadRate;
     'networkRetries' = $networkRetries;
     'networkRetryDuration' = $networkRetryDuration;
 }
 
 $fileJobs.Add($fjob)
 } #End of the Main For Each for File Jobs
 $response2 = $null

 #Json breakdown of NAS server backups
 $response3.jobs | ForEach-Object {
    $hostName = $_.hostName
    $proxyName = $_.proxyName
    $shareID = $_.shareID
    $shareName = $_.shareName

    $organizationID = $_.organizationID
    $organizationName = $_.organizationName
    $storageName = $_.storageName
    $backupContent = $_.backupContent | ForEach-Object {
        $ruleName = $_.ruleName
        $ruleType = $_.ruleType
        $backupContent = $_.backupContent | ForEach-Object {
            $includeFolders = $_.includeFolders
            $excludeFolders = $_.excludeFolders
            $excludeExtension = $_.excludeExtension
            $isCaseInsensitive = $_.isCaseInsensitive
            }
        }
    $backupPolicyID = $_.backupPolicyID
    $backupPolicyName = $_.backupPolicyName
    $backupEnabled = $_.backupEnabled
    $executionDetails = $_.executionDetails | ForEach-Object {
        $startTime = $_.startTime
        $endTime = $_.endTime
        $status = $_.status
        $errorCode = $_.errorCode
        $errorMessage = $_.errorMessage
        $scanMode = $_.scanMode
        }
    $backupsetID = $_.backupsetID
    $backupsetName = $_.backupsetName

    #changing Inculded folders lsit to String
    $a = $includeFolders -join ","
    $a = $a.Insert(0,'"')
    $a = $a.Insert(($a.length),'"')

    #changing Exculded folders lsit to String
    $b = $excludeFolders -join ","
    $b = $b.Insert(0,'"')
    $b = $b.Insert(($b.length),'"')
    
    #changing Exculded Extensions lsit to String
    $c = $excludeExtension -join ","
    $c = $c.Insert(0,'"')
    $c = $c.Insert(($c.length),'"')

    $njob = [PSCustomObject]@{
        'hostname' = $hostName;
        'proxyName' = $proxyName;
        'shareID' = $shareID;
        'shareName' = $shareName;
        'backupsetID' = $backupsetID;
        'backupsetName' = $backupsetName;
        'organizationID' = $organizationID;
        'organizationName' = $organizationName;
        'storageName' = $storageName;
        'ContentRule' = $ruleName;
        'ContentRuleType' = $ruleType; 
        'ContentIncludeFolders' = $a;
        'ContentExcludeFolders' = $b;
        'ContentExcludeEXT' = $c;
        'ContentCaseInsenstitive' = $isCaseInsensitive;
        'backupPolicyName' = $backupPolicyName;
        'backupEnabled' = $backupEnabled;
        'StartTime' = $startTime;
        'EndTime' = $endTime;
        'BackupStatus' = $status;
        'errorCode' = $errorCode;
        'errorMessage' = $errorMessage;
        'BackupType' = $scanMode;
        'backupPolicyID' = $backupPolicyID
    }
    $nasJobs.Add($njob)
} #End of the NAS Jobs For Each
$response3 = $null

 #Adding results in array to an excel file with a table
 $VMJobs | Export-Excel -Path $pathToOutputFile -tablename VMBackups -tablestyle Medium13 -Append -AutoSize -FreezeTopRow -AutoFilter -WorkSheetname "VM_Jobs"
 $fileJobs | Export-Excel -Path $pathToOutputFile -tablename FileBackups -tablestyle Medium13 -Append -AutoSize -FreezeTopRow -AutoFilter -WorkSheetname "File_Jobs"
 $nasJobs | Export-Excel -Path $pathToOutputFile -tablename NasBackups -tablestyle Medium13 -Append -AutoSize -FreezeTopRow -AutoFilter -WorkSheetname "NAS_Jobs"
 Start-Sleep 30
 $VMJobs = $null
 $fileJobs = $null
 $nasJobs = $null 
 $vmbackupset = $null
 Move-Item $pathToOutputFile "C:\Users\michael_admin\OneDrive - Material\Documents - Material IT Infrastructure\General\Druva\Druva Reports\"

#Self-Elevate

If (!([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]'Administrator')) {

    $ADMRequest = Read-Host -Prompt "You didn't run this script as an Administrator. Execute as Admin? [y/N]"

    If ($ADMRequest -eq "Y" )

	{	Start-Process powershell.exe -ArgumentList ("-NoProfile -ExecutionPolicy Bypass -File `"{0}`"" -f $PSCommandPath) -Verb RunAs

    Exit}

}





#Load System Windows Forms (PreReqs)  https://prosystech.nl/powershell-service-desk-ict-tool-gui/

[reflection.assembly]::LoadWithPartialName("System.Windows.Forms") | Out-Null

[reflection.assembly]::LoadWithPartialName("Microsoft.UpdateServices.Administration") | out-null





#Übergabeparameter beim Ausführen

$beta = $args[0]



#für WSUS 

Set-StrictMode -Version Latest



#[int], weil wir Strings nicht vergleichen können.

$winversion = [int](Get-WmiObject -class Win32_OperatingSystem).BuildNumber



#wsuscheck

$wsuscheck = Get-WindowsFeature | Where-Object {$_.name -eq "UpdateServices"}

$adcheck = Get-WindowsFeature | Where-Object {$_.name -eq "AD-Domain-Services"}

$hvcheck = Get-WindowsFeature | Where-Object {$_.name -eq  "Hyper-V"}

$wsbcheck = Get-WindowsFeature | Where-Object {$_.name -eq "Windows-Server-Backup"}



$network = [System.DirectoryServices.ActiveDirectory.Domain]::GetComputerDomain()

$hostname = hostname





#ProgrammHeader und Oberer Text

$guiForm = New-Object System.Windows.Forms.Form

$guiForm.Text = "Wartungstool v0.9.3.2"

if($beta -eq '-beta')

{

$guiForm.Text = "Wartungstool - Beta-Args"

}

$guiForm.Size = New-Object System.Drawing.Size (1000,710)



$guiLabel = New-Object System.Windows.Forms.Label

$guiLabel.Location = New-Object System.Drawing.Size (10,10)

$guiLabel.Size = New-Object System.Drawing.Size (800,30)

$guiLabel.Text = "Wartungs Toolbox auf " + $hostname +" in "+ $network.name

$guiLabel.Font = New-Object System.Drawing.Font ("Verdana",9)





#Textbox

$guiLabel3 = New-Object system.windows.Forms.TextBox

$guiLabel3.Location = New-Object System.Drawing.Size (10,400)

$guiLabel3.Size = New-Object System.Drawing.size (950,450)

$guiLabel3.Location = '10,200'

$guiLabel3.ScrollBars = "Vertical"

$guiLabel3.Multiline = $true

$guiLabel3.Text = ""

$guiLabel3.Font = New-Object System.Drawing.Font ("Verdana",9)



#Functions - Über kurz oder lang sollen ALLE Funktionen in den Header migriert werden damit die Buttons nur den Call beinhalten.

function eventcheck {

    param (

        [int]$days = 30

    )



    $logs = @("Application", "System")

    $startDate = (Get-Date).AddDays(-$days)

    $output = ""

    

    foreach ($log in $logs) {

        $output += "`r`nEvent Log: $log`r`n"

		$rawevents = Get-WinEvent -LogName $log -FilterXPath "*[System[TimeCreated[@SystemTime>='$($startDate.ToUniversalTime().ToString('o'))'] and (Level=2 or Level=3)]]" 

        $events = $rawevents | Group-Object -Property ID

        $count = $rawevents.count

		$output += "Total Events: $count `r`n"

		$eventInfo = @()

        foreach ($event in $events) {

            $firstOccurrence = $event.Group | Sort-Object TimeCreated | Select-Object -First 1

            $lastOccurrence = $event.Group | Sort-Object TimeCreated -Descending | Select-Object -First 1

            $eventInfo += [PSCustomObject]@{

                'ID'              = $event.Name

                'Level'           = $firstOccurrence.LevelDisplayName

                'FirstOccurrence' = $firstOccurrence.TimeCreated

                'LastOccurrence'  = $lastOccurrence.TimeCreated

                'Total'           = $event.Count

                'Message'         = $firstOccurrence.Message.Split([Environment]::NewLine, 2)[0]

            }

        }

			$eventInfo = $eventInfo | Sort-Object -Property Total -Descending

		

			$eventInfo | ForEach-Object {

			$output +="`r`n--------------------------`r`n"

			$output += "ID: $($_.ID), Level: $($_.Level), First Occurrence: $($_.FirstOccurrence), Last Occurrence: $($_.LastOccurrence), Total: $($_.Total), `r`nMessage: $($_.Message)`r`n"

			}

        $output += "`n"

    }



    return $output

}



function backupcheck {

    param ()



    $output = ""

    $rawOutput = wbadmin get versions



    $backups = @()

    $currentDate = $null



    foreach ($line in $rawOutput) {

        if ($line -match "Backup time:\s*(.*)") {

            $currentDate = $matches[1].Trim()

        }

        elseif ($line -match "Backup target:\s*(.*)") {

            $currentTarget = $matches[1].Trim()

            if ($currentDate) {

                $backups += [PSCustomObject]@{

                    Time   = $currentDate

                    Target = $currentTarget

                }

                $currentDate = $null 

            }

        }

    }



    if ($backups.Count -gt 0) {



        $latestTarget = $backups[-1].Target

        

        $consecutiveBackups = @()



        for ($i = $backups.Count - 1; $i -ge 0; $i--) {

            if ($backups[$i].Target -eq $latestTarget) {



                $consecutiveBackups += $backups[$i]

            } else {



                break

            }

        }



        $count = $consecutiveBackups.Count



        $lastBackup  = $consecutiveBackups[0].Time

        $firstBackup = $consecutiveBackups[-1].Time



        $output += "--------------------------`r`n"

        $output += "Last backup Target: $latestTarget, Concurrent Backups on Last Target: $count, `r`n"

		$output += "First: $firstBackup, Last: $lastBackup`r`n"

    } 

    else {

        $output += "No backup versions found or wbadmin is not accessible.`r`n"

    }

    

    $output += "`n"



    return $output

}



#Buttons

	

$selectCMD = New-Object System.Windows.Forms.Button

$selectCMD.Size = New-Object System.Drawing.Size (150,40)

$selectCMD.Text = 'Export to wtlog.txt'

$selectCMD.Location = '10,40'

$selectCMD.Add_Click({

	$now = date

	$now = Get-Date -Format dd.MM.yyyy_HH-mm 

    $WTlog = "wtlog_$now.txt"

	$guilabel3.Text | Out-File $WTlog

	$notif = New-Object -ComObject Wscript.Shell

	$notif.Popup("Ausgabe in $WTLog Gespeichert!")

    }

)





$selectContentsize = New-Object System.Windows.Forms.Button

$selectContentsize.Size = New-Object System.Drawing.Size (150,40)

$selectContentsize.Text = 'WSUS Content'

$selectContentsize.Location = '10,90'



$selectContentsize.Add_Click({

if($winversion -lt 9601){

	if($winversion -gt 9599)

	{

		$location = (Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Update Services\Server\Setup').ContentDir

	}

	else {guilabel3.Text += "Nur Kompatibel für Server 2012 R2+" + "`r`n"}

}

else

{

		$location = Get-ItemPropertyValue -Path 'HKLM:\SOFTWARE\Microsoft\Update Services\Server\Setup' -Name ContentDir

		

}

		$guiLabel3.Text += "ContentFolder: " + $location + "`r`n"

		$contentsize = (gci $location\WsusContent -Recurse| measure Length -s).sum / 1Gb

		$guiLabel3.Text += "WSUSContent Size (GB): " + $contentsize.ToString('N2') + " `r`n"

}

)





$selectCfree = New-Object System.Windows.Forms.Button

$selectCfree.Size = New-Object System.Drawing.Size (150,40)

$selectCfree.Text = 'C: Free'

$selectCfree.Location = '170,40'

$selectCfree.Add_Click({

	    $guiLabel3.Text += "C: Free(GB): " + ((Get-Volume C).SizeRemaining / 1Gb).ToString('N2') + "`r`n"

		

    }

)



$selectUptime = New-Object System.Windows.Forms.Button

$selectUptime.Size = New-Object System.Drawing.Size (150,40)

$selectUptime.Text = 'Uptime'

$selectUptime.Location = '170,90'

$selectUptime.Add_Click({

	$lastboottime = (Get-WMIObject -Class Win32_OperatingSystem).LastBootUpTime

	

	$sysuptime = (Get-Date) - [System.Management.ManagementDateTimeconverter]::ToDateTime($lastboottime)

    $guiLabel3.Text += "Uptime: " + $sysuptime.days + " Tage " + $sysuptime.hours + " Stunden " + "`r`n"

    }

)



$selectClear = New-Object System.Windows.Forms.Button

$selectClear.Size = New-Object System.Drawing.Size (150,40)

$selectClear.Text = 'Clear'

$selectClear.Location = '170,140'

$selectClear.Add_Click(

{

	$guilabel3.Text = ''

}

)





#Alle Anderen Properties können auch angezeigt werden.



$selectGETAD = New-Object System.Windows.Forms.Button

$selectGETAD.Size = New-Object System.Drawing.Size (150,40)

$selectGETAD.Text = 'Get AD Computers'

$selectGETAD.Location = '330,40'

$selectGETAD.Add_click({

	$adcomputers = Get-ADComputer -Filter {OperatingSystem -Like "Windows *"} -Property * | Sort-Object OperatingSystem -Descending

	ForEach($pc in $adcomputers)

	{

		$guilabel3.Text += $pc.OperatingSystem + "`t" + $pc.OperatingSystemVersion + "`t" + "Name: " + $pc.Name  +  "`r`n" 

	}

}

)



$selectSRVUP  = New-Object System.Windows.Forms.Button

$selectSRVUP.Size = New-Object System.Drawing.Size (150,40)

$selectSRVUP.Text = 'Get Server Uptimes'

$selectSRVUP.Location = '330,140'

$selectSRVUP.Add_click({

		$servernames = Get-ADComputer -Filter {OperatingSystem -Like "*Server*"} | Sort-Object OperatingSystemVersion -Descending

		foreach($server in $servernames){

		if(Test-Connection -ComputerName $server.name -Count 1 -TimeToLive 1 -Quiet)

		{

		$Bootupdate = (Get-CimInstance -ClassName Win32_OperatingSystem -ComputerName $server.name).LastBootUpTime

		$Bootuptime = (Get-WMIObject -Class Win32_OperatingSystem -ComputerName $server.Name).LastBootUpTime

		$uptime = (Get-Date) - [System.Management.ManagementDateTimeconverter]::ToDateTime($Bootuptime)

		$guilabel3.Text += $server.Name + "`t" + " Last Boot: " + $Bootupdate + " Uptime: " + $uptime.days + " Tag(e)" + "`r`n" 

		}

		else{$guilabel3.Text += $server.Name + "`t"  + "nicht erreichbar" + "`r`n" }

}

$guilabel3.Text += "`r`n" + "------------------------------------" + "`r`n"}

)



$selectClientUP  = New-Object System.Windows.Forms.Button

$selectClientUP.Size = New-Object System.Drawing.Size (150,40)

$selectClientUP.Text = 'Get Client Uptimes'

$selectClientUP.Location = '490,140'

$selectClientUP.Add_click({

		$clients = Get-ADComputer -Filter {OperatingSystem -Like "Windows*"} -Properties *

		#ComputerName in PS5.1 evtl. Targetname für ältere

		foreach($client in $clients){

		if(Test-Connection -ComputerName $client.name -Count 1 -TimeToLive 1 -Quiet)

			{

				$Bootupdate = (gwmi win32_operatingsystem -computer $client.name).LastBootUpTime

				$Bootuptime = (Get-WMIObject -Class Win32_OperatingSystem -ComputerName $client.Name).LastBootUpTime

				$uptime = (Get-Date) - [System.Management.ManagementDateTimeconverter]::ToDateTime($Bootuptime)

				$guilabel3.Text += $Client.Name + "`t"  + "Uptime: " + $uptime.days + " Tag(e)" + "`r`n" 

			}

		else{$guilabel3.Text += $Client.Name + "`t"  + "nicht erreichbar" + "`r`n" }

		

}

$guilabel3.Text += "`r`n" + "------------------------------------" + "`r`n"

}

)	



$selectUpdatetimes = New-Object System.Windows.Forms.Button

$selectUpdatetimes.Size = New-Object System.Drawing.Size (150,40)

$selectUpdatetimes.Text = 'Get Last updates'

$selectUpdatetimes.Location = '330,90'

$selectUpdatetimes.Add_click({

		$guilabel3.Text += "`r`n" + "----------UPDATE STATUS----------" + "`r`n"

		$lastupdates = Get-HotFix | ?{$_.InstalledOn -gt ((Get-Date).AddDays(-40))} | sort installedon -desc

		$build = "{2}.{3}" -f ('CurrentMajorVersionNumber','CurrentMinorVersionNumber','CurrentBuild','UBR' | ForEach-Object {Get-ItemPropertyValue -Path 'Registry::HKEY_LOCAL_MACHINE\Software\Microsoft\Windows NT\CurrentVersion' -Name $_})

		[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

		$html = Invoke-RestMethod "https://learn.microsoft.com/en-us/windows/release-health/windows-server-release-info"

		

		$guilabel3.Text += "Current Build: " + $build + "`r`n" + "Availability Date: " + [regex]::Match($html, "<td>(\d{4}-\d{2}-\d{2})</td>\s*<td>$build</td>").Groups[1].Value + "`r`n"

		

		Foreach($updt in $lastupdates)

		{

			$guilabel3.Text += "Installed on: " + $updt.InstalledOn + " ID: " + $updt.HotFixID + " Type: " + $updt.Description + "`r`n"

		}

		$guilabel3.Text += "`r`n" + "----------UPDATE STATUS----------" + "`r`n"

}

)



$selectWSUSSync = New-Object System.Windows.Forms.Button

$selectWSUSSync.Size = New-Object System.Drawing.Size (150,40)

$selectWSUSSync.Text = 'WSUS Sync Errors'

$selectWSUSSync.Location = '490,90'

$selectWSUSSync.Add_click(

{

	[void][reflection.assembly]::LoadWithPartialName("Microsoft.UpdateServices.Administration")

    

	$wsus = [Microsoft.UpdateServices.Administration.AdminProxy]::getUpdateServer()

	$wsus

	$sub=$wsus.GetSubscription()

	$failedsync = $sub.GetSynchronizationHistory() | Where-Object Result -eq 'Failed'

	$guilabel3.Text += "Failed Synchronizations:" + "`r`n"

	

	foreach($Fail in $failedsync)

	{

			$guilabel3.Text += "`r`n"+"ID: " + $Fail.Id +"`r`n"+ "End Time: " + $Fail.EndTime + "`r`n"+"Error: " + $Fail.Error + "`r`n"

	}

	$guilabel3.Text += "`r`n" + "--------------------" + "`r`n" + "`r`n"

})





$selectEventlog = New-Object System.Windows.Forms.Button

$selectEventlog.Size = New-Object System.Drawing.Size (150,40)

$selectEventlog.Text = 'Eventlog'

$selectEventlog.Location = '490,40'

$selectEventlog.Add_click(

{

	Show-EventLog

})



$selectHVCheck = New-Object System.Windows.Forms.Button

$selectHVCheck.Size = New-Object System.Drawing.Size (150,40)

$selectHVCheck.Text = 'Check-Snapshots'

$selectHVCheck.Location = '650,40'

$selectHVCheck.Add_click(

{

	try {

    $snapshots = Get-VM | Get-VMSnapshot

    if ($snapshots) {

        $guilabel3.Text += $snapshots

    } else {

        $guilabel3.Text += "No Snapshots found `r`n"

    }



    $vmHost = Get-VMHost | Select-Object -ExpandProperty VirtualMachinePath

    $vmFolderPath = $vmHost.TrimEnd('\')



    $vmFolders = Get-ChildItem -Path $vmFolderPath -Recurse -Directory -ErrorAction Stop

    $avhdxFilesFound = $false

    foreach ($folder in $vmFolders) {

        $avhdxFiles = Get-ChildItem -Path $folder.FullName -Recurse -Filter "*.avhdx" -File -ErrorAction Stop

        if ($avhdxFiles) {

            $avhdxFilesFound = $true

            $guilabel3.Text += "AVHDX files found in VM folder: $($folder.FullName)`r`n"

            foreach ($avhdxFile in $avhdxFiles) {

                $guilabel3.Text += "AVHDX file: $($avhdxFile.FullName)`r`n"

            }

        }

    }



    if (!$avhdxFilesFound) {

        $guilabel3.Text += "No AVHDX files found in any VM folder.`r`n"

    }





} catch {

    $Errormsg = "`r`n Error(s): " + $_.Exception.Message

    $guilabel3.Text += $Errormsg

}

})



$selectDFSRCheck = New-Object System.Windows.Forms.Button

$selectDFSRCheck.Size = New-Object System.Drawing.Size (150,40)

$selectDFSRCheck.Text = 'Check DFSR Error'

$selectDFSRCheck.Location = '650,90'

$selectDFSRCheck.Add_click(

{

$eventIDs = 2212, 4012

$currentDate = Get-Date

$startDate = $currentDate.AddDays(-180)

$events = @()

try{

foreach ($eventID in $eventIDs) {

    $eventLogs = Get-WinEvent -FilterHashtable @{Logname='DFS Replication'; ID=$eventID; StartTime=$startDate; EndTime=$currentDate} -ErrorAction SilentlyContinue

    $events += $eventLogs

}

}

catch{

	$Errormsg = "`r`nError(s): " + $_.Exception.Message

	$guilabel3.Text += $Errormsg

}



if ($events.Count -eq 0) {

    $guilabel3.Text += "`nNo DFS Replication events with IDs 2212 or 4012 were found in the last 180 days.`n"

} else {

    $eventCounts = $events | Group-Object -Property ID -NoElement | Sort-Object -Property Count -Descending



    $eventOccurrences = $events | Group-Object -Property ID | ForEach-Object {

        $firstOccurrence = ($_.Group | Sort-Object -Property TimeCreated)[0].TimeCreated

        $lastOccurrence = ($_.Group | Sort-Object -Property TimeCreated)[-1].TimeCreated



        New-Object PSObject -Property @{

            ID = $_.Name

            Count = $_.Count

            FirstOccurrence = $firstOccurrence

            LastOccurrence = $lastOccurrence

        }

    }

	$guilabel3.Text += "`r`nDFS Replication errors found!`n"

    $eventOccurrences | Format-Table -Property ID, Count, FirstOccurrence, LastOccurrence -AutoSize

	$guilabel3.Text += $eventOccurrences

}

})



$selectWSUSCleanup = New-Object System.Windows.Forms.Button

$selectWSUSCleanup.Size = New-Object System.Drawing.Size (150,40)

$selectWSUSCleanup.Text = 'Shrink WSUS Content'

$selectWSUSCleanup.Location = '650,140'

$selectWSUSCleanup.Add_click(

{

$guilabel3.Text += "`r`nSuche Superseded Updates`n"

$supersededupdates = Get-WsusUpdate -Classification All -Approval Approved -Status InstalledOrNotApplicable | where {$_.update.IsSuperseded -eq 'True'}

$anzahl = $supersededupdates.count

$message = "$anzahl superseded Updates gefunden. Updates ablehnen?"



$result = [System.Windows.Forms.MessageBox]::Show($message, "Confirmation", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)



if ($result -eq [System.Windows.Forms.DialogResult]::Yes) {

	$guilabel3.Text += "`r`nDeclining superseded updates`n"

    $counter = 1

		ForEach($update in $supersededupdates)

		{

		$update | Deny-WsusUpdate

		Write-Progress -Activity "Declining Updates" -CurrentOperation $counter -PercentComplete (($counter / $anzahl)*100)

		$counter++

		}

	$guilabel3.Text += "`r`n$anzahl Superseded Updates abgelehnt. `r`nUnneeded Content Files werden entfernt`r`n"

	Get-WsusServer | Invoke-WsusServerCleanup -CleanupUnneededContentFiles

	$guilabel3.Text += "`r`nWSUS Content verkleinert."

} else {

    $guilabel3.Text += "`r`nUpdates wurden nicht abgelehnt. `n"



}

}

)



$selectEventoverview = New-Object System.Windows.Forms.Button

$selectEventoverview.Size = New-Object System.Drawing.Size (150,40)

$selectEventoverview.Text = 'Event Overview'

$selectEventoverview.Location = '810,40'

$selectEventoverview.Add_Click({

    $output = eventcheck -days 30

    $guiLabel3.Text += $output

})



#Wurden die Backup Disks brav rotiert?

$selectdiskrotation = New-Object System.Windows.Forms.Button

$selectdiskrotation.Size = New-Object System.Drawing.Size (150,40)

$selectdiskrotation.Text = 'WSB Disk Check'

$selectdiskrotation.Location = '810,140'

$selectdiskrotation.Add_Click({

    $output = backupcheck

    $guiLabel3.Text += $output

})



#TEMPORÄR

$selectWSUSErrors = New-Object System.Windows.Forms.Button

$selectWSUSErrors.Size = New-Object System.Drawing.Size (150,40)

$selectWSUSErrors.Text = 'WSUS Errors (Admin)'

$selectWSUSErrors.Location = '10,140'

$selectWSUSErrors.Add_Click(

{

    $HeaderChars = 0

    $LastContactDays = 7

    $LastStatusReportDays = 30



    $TimeZone = [System.TimeZoneInfo]::FindSystemTimeZoneById(

        'W. Europe Standard Time'

    )



    $NowUTC = [System.DateTime]::UtcNow

    $LastContactThreshold = $NowUTC.AddDays(-$LastContactDays)

    $LastStatusReportThreshold = $NowUTC.AddDays(-$LastStatusReportDays)



    # Convert WSUS UTC timestamps to Vienna local time

    Function Convert-WSUSDateTime {

        Param($DateTime)



        If ($null -eq $DateTime -or

            $DateTime -eq [System.DateTime]::MinValue) {



            Return "Never"

        }



        $DateTimeUTC = [System.DateTime]::SpecifyKind(

            $DateTime,

            [System.DateTimeKind]::Utc

        )



        $LocalDateTime = [System.TimeZoneInfo]::ConvertTimeFromUtc(

            $DateTimeUTC,

            $TimeZone

        )



        Return $LocalDateTime.ToString("dd.MM.yyyy HH:mm:ss")

    }



    $wsus = [Microsoft.UpdateServices.Administration.AdminProxy]::GetUpdateServer()



    $computerScope = New-Object Microsoft.UpdateServices.Administration.ComputerTargetScope

    $updateScope = New-Object Microsoft.UpdateServices.Administration.UpdateScope

    $computers = @($wsus.GetComputerTargets($computerScope))



    $computerLookup = @{}

    ForEach ($computer In $computers) {

        $computerLookup[$computer.Id] = $computer

    }



    $summariesComputerFailed = @(

        $wsus.GetSummariesPerComputerTarget($updateScope, $computerScope) |

        Where-Object FailedCount -NE 0 |

        Sort-Object FailedCount, UnknownCount, NotInstalledCount -Descending

    )



    $computersReportingErrors = @(

        $computers | Where-Object {

            $null -ne $_.LastSyncTime -and

            $_.LastSyncTime -ge $LastContactThreshold -and

            (

                $null -eq $_.LastReportedStatusTime -or

                $_.LastReportedStatusTime -eq [System.DateTime]::MinValue -or

                $_.LastReportedStatusTime -lt $LastStatusReportThreshold

            )

        } | Sort-Object LastReportedStatusTime

    )





    $guiLabel3.Text += "`r`n"

    $guiLabel3.Text += "---------- Update Errors ----------`r`n"



    If ($summariesComputerFailed.Count -eq 0) {



        $guiLabel3.Text += "No computers were found on the WSUS server (" +

            $wsus.ServerName + ") with updates in error!`r`n"



    }

    Else {



        $guiLabel3.Text += $summariesComputerFailed.Count +

            " computers were found on the WSUS server (" +

            $wsus.ServerName + ") with failed updates!`r`n"

    }



    ForEach ($computerFailed In $summariesComputerFailed) {



        $computer = $computerLookup[$computerFailed.ComputerTargetId]



        If ($null -eq $computer) {

            Continue

        }



        # FullDomainName and IP

        $outputText = $computer.FullDomainName +

            " (IP:" + $computer.IPAddress +

            " - Wsus Id:" + $computerFailed.ComputerTargetId + ")"



        $guiLabel3.Text += "`r`n" + $outputText + "`r`n"



        # Hardware info

        $outputText = " Hardware info".PadRight($HeaderChars) +

            ": " + $computer.Make + " " + $computer.Model



        $guiLabel3.Text += $outputText + "`r`n"



        # Operating system

        $outputText = " Operating system".PadRight($HeaderChars) +

            ": " + $computer.OSDescription



        $guiLabel3.Text += $outputText + "`r`n"



        # Update failed

        $outputText = " Update failed".PadRight($HeaderChars) +

            ": " + $computerFailed.FailedCount



        $guiLabel3.Text += $outputText + "`r`n"



        # Update unknown

        $outputText = " Update unknown".PadRight($HeaderChars) +

            ": " + $computerFailed.UnknownCount



        $guiLabel3.Text += $outputText + "`r`n"



        # Update not installed

        $outputText = " Update not installed".PadRight($HeaderChars) +

            ": " + $computerFailed.NotInstalledCount



        $guiLabel3.Text += $outputText + "`r`n"



        # Update installed pending reboot

        $outputText = " Update installed pending reboot".PadRight($HeaderChars) +

            ": " + $computerFailed.InstalledPendingRebootCount



        $guiLabel3.Text += $outputText + "`r`n"



        # Last sync result

        $outputText = " Last sync result".PadRight($HeaderChars) +

            ": " + $computer.LastSyncResult



        $guiLabel3.Text += $outputText + "`r`n"



        # Last sync time (Vienna local time)

        $outputText = " Last sync time".PadRight($HeaderChars) +

            ": " + (Convert-WSUSDateTime $computer.LastSyncTime)



        $guiLabel3.Text += $outputText + "`r`n"



        # Last status report (Vienna local time)

        $outputText = " Last status report".PadRight($HeaderChars) +

            ": " + (Convert-WSUSDateTime $computer.LastReportedStatusTime)



        $guiLabel3.Text += $outputText + "`r`n"



        # Last updated (Vienna local time)

        $outputText = " Last update".PadRight($HeaderChars) +

            ": " + (Convert-WSUSDateTime $computerFailed.LastUpdated)



        $guiLabel3.Text += $outputText + "`r`n"



        # Failed updates

        $computerUpdatesFailed = @(

            $computer.GetUpdateInstallationInfoPerUpdate($updateScope) |

            Where-Object UpdateInstallationState -EQ Failed

        )



        $computerUpdateFailedIndex = 0



        ForEach ($update In $computerUpdatesFailed) {



            If ($computerUpdateFailedIndex -EQ 0) {



                $outputText = " Failed updates".PadRight($HeaderChars) +

                    ": `r`n"

            }

            Else {



                $outputText = "".PadRight($HeaderChars + 2)

            }



            $outputText += "-" +

                $wsus.GetUpdate($update.UpdateId).Title + "`r`n"



            $guiLabel3.Text += $outputText



            $computerUpdateFailedIndex += 1

        }

    }



    $guiLabel3.Text += "`r`n"

    $guiLabel3.Text += "---------- WSUS Reporting Errors ----------`r`n"



    $guiLabel3.Text += " Last contact threshold: " +

        $LastContactDays + " days`r`n"



    $guiLabel3.Text += " Last status report threshold: " +

        $LastStatusReportDays + " days`r`n"



    If ($computersReportingErrors.Count -eq 0) {



        $guiLabel3.Text += "`r`nNo computers were found on the WSUS server (" +

            $wsus.ServerName + ") with outdated status reports!`r`n"



    }

    Else {



        $guiLabel3.Text += "`r`n" + $computersReportingErrors.Count +

            " computers were found on the WSUS server (" +

            $wsus.ServerName +

            ") with recent contact but outdated status reports!`r`n"

    }



    ForEach ($computer In $computersReportingErrors) {



        # FullDomainName and IP

        $outputText = $computer.FullDomainName +

            " (IP:" + $computer.IPAddress +

            " - Wsus Id:" + $computer.Id + ")"



        $guiLabel3.Text += "`r`n" + $outputText + "`r`n"



        # Hardware info

        $outputText = " Hardware info".PadRight($HeaderChars) +

            ": " + $computer.Make + " " + $computer.Model



        $guiLabel3.Text += $outputText + "`r`n"



        # Operating system

        $outputText = " Operating system".PadRight($HeaderChars) +

            ": " + $computer.OSDescription



        $guiLabel3.Text += $outputText + "`r`n"



        # Last sync result

        $outputText = " Last sync result".PadRight($HeaderChars) +

            ": " + $computer.LastSyncResult



        $guiLabel3.Text += $outputText + "`r`n"



        # Last contact (Vienna local time)

        $outputText = " Last contact".PadRight($HeaderChars) +

            ": " + (Convert-WSUSDateTime $computer.LastSyncTime)



        $guiLabel3.Text += $outputText + "`r`n"



        # Days since last contact

        $DaysSinceLastContact = [Math]::Round(

            ($NowUTC - $computer.LastSyncTime).TotalDays, 1

        )



        $outputText = " Days since last contact".PadRight($HeaderChars) +

            ": " + $DaysSinceLastContact



        $guiLabel3.Text += $outputText + "`r`n"



        # Last status report (Vienna local time)

        $outputText = " Last status report".PadRight($HeaderChars) +

            ": " + (Convert-WSUSDateTime $computer.LastReportedStatusTime)



        $guiLabel3.Text += $outputText + "`r`n"



        # Days since last status report

        If ($null -eq $computer.LastReportedStatusTime -or

            $computer.LastReportedStatusTime -eq [System.DateTime]::MinValue) {



            $outputText = " Days since last status report".PadRight($HeaderChars) +

                ": N/A (Never reported)"



            $guiLabel3.Text += $outputText + "`r`n"



            $outputText = " Error".PadRight($HeaderChars) +

                ": Computer contacts WSUS but has never reported its update status!"



            $guiLabel3.Text += $outputText + "`r`n"



        }

        Else {



            $DaysSinceLastStatusReport = [Math]::Round(

                ($NowUTC - $computer.LastReportedStatusTime).TotalDays, 1

            )



            $outputText = " Days since last status report".PadRight($HeaderChars) +

                ": " + $DaysSinceLastStatusReport



            $guiLabel3.Text += $outputText + "`r`n"



            $outputText = " Error".PadRight($HeaderChars) +

                ": Computer contacts WSUS but has not reported its update status for more than " +

                $LastStatusReportDays + " days!"



            $guiLabel3.Text += $outputText + "`r`n"

        }

    }



    $guiLabel3.Text += "----------------------------------------`r`n"

}

)









########################################################################################################################

#################################################Experimental###########################################################

########################################################################################################################

$selectWsusreport= New-Object System.Windows.Forms.Button

$selectWsusreport.Size = New-Object System.Drawing.Size (150,40)

$selectWsusreport.Text = 'WSUS Quick Report'

$selectWsusreport.Location = '810,90'

$selectWsusreport.Add_click({

		#Report Popup

$guiForm2 = New-Object System.Windows.Forms.Form

$guiForm2.Text = "WSUS Quick report"

$guiForm2.Size = New-Object System.Drawing.Size (880,710)



#Textbox

$guireportbox = New-Object system.windows.Forms.TextBox

$guireportbox.Location = New-Object System.Drawing.Size (10,400)

$guireportbox.Size = New-Object System.Drawing.size (740,400)

$guireportbox.Location = '10,200'

$guireportbox.ScrollBars = "Vertical"

$guireportbox.Multiline = $true

$guireportbox.Text = ""

$guireportbox.Font = New-Object System.Drawing.Font ("Verdana",9)



#Get Objects

	$wsus = [Microsoft.UpdateServices.Administration.AdminProxy]::GetUpdateServer()

	$computerScope = New-Object Microsoft.UpdateServices.Administration.ComputerTargetScope

	$updateScope = New-Object Microsoft.UpdateServices.Administration.UpdateScope

	$summariesComputer = $wsus.GetSummariesPerComputerTarget($updateScope,$computerScope) | Sort-Object FailedCount, UnknownCount, NotInstalledCount -Descending

	$computers = Get-WsusComputer

	$computersErrorEvents = $wsus.GetUpdateEventHistory([System.DateTime]::Today.AddDays(-7), [System.DateTime]::Today) | Where-Object ComputerId -ne Guid.Empty | Where-Object IsError -eq True



		

$comboBox1= New-Object System.Windows.Forms.ComboBox	

$comboBox2 = New-Object System.Windows.Forms.ComboBox

$comboBox1.Size = New-Object System.Drawing.Size (400,20)

#$comboBox11.Location = '10,20'

$InitialFormWindowState = New-Object System.Windows.Forms.FormWindowState

	$target = [PSCustomObject]@{

		ID = ''

		Name = ''

	}

    foreach($computer in $computers)

	{

	$comboBox1.Items.Add($computer.FullDomainName)

	$target.ID = $computer.ID

	$target.Name = $computer.FullDomainName

	}



#$selection = $wsus.GetUpdateEventHistory([System.DateTime]::Today.AddDays(-7), [System.DateTime]::Today) | Where-Object ID -eq $combobox1.SelectedItem 



$checkbox1 = New-Object System.Windows.Forms.Checkbox 

$checkbox1.Location = New-Object System.Drawing.Size(10,30) 

$checkbox1.Size = New-Object System.Drawing.Size(500,20)

$checkbox1.Text = "Installed"

$checkbox1.TabIndex = 4





$checkbox2 = New-Object System.Windows.Forms.Checkbox 

$checkbox2.Location = New-Object System.Drawing.Size(10,50) 

$checkbox2.Size = New-Object System.Drawing.Size(500,20)

$checkbox2.Text = "Failed"

$checkbox2.TabIndex = 3







$selectdo = New-Object System.Windows.Forms.Button

$selectdo.Size = New-Object System.Drawing.Size (150,40)

$selectdo.Text = 'Action'

$selectdo.Location = '10,70'

$selectdo.Add_Click({

	$preselect = Get-WsusComputer | Where-Object FullDomainName -eq $comboBox1.SelectedItem

	$guireportbox.Text += $preselect.Make + "`r`n" + $preselect.OSDescription + "`r`n" 

	#$preselect = $target | Where-Object FullDomainName -eq $combobox1.SelectedItem

	#$select = $summariesComputer | Where-Object Id -eq $preselect.ID

	

	#$guireportbox.Text += $select.Make + "`r`n" + $select.OSDescription + "`r`n" 

	#$guireportbox.Text += "Update failed " + $select.FailedCount

	#$notif = New-Object -ComObject Wscript.Shell

	#$notif.Popup("Test")

    }

)



	

$GuiForm2.Controls.Add($comboBox1)

$GuiForm2.Controls.Add($guireportbox)

$GuiForm2.Controls.Add($comboBox2)



$guiform2.Controls.Add($selectdo)

$guiform2.Controls.Add($checkbox2)

$guiform2.Controls.Add($checkbox1)



$guiForm2.ShowDialog() 

}

)



########################################################################################################################

###############################################Experimental Ende########################################################

########################################################################################################################

	

	

#Buttons platzieren

$guiForm.Controls.Add($guiLabel)

$guiForm.Controls.Add($guiLabel3)

$guiForm.Controls.Add($selectCMD)

$guiForm.Controls.Add($selectCfree)

$guiForm.Controls.Add($selectUptime)

$guiForm.Controls.Add($selectEventlog)

$guiForm.Controls.Add($selectEventoverview)

#WSUS Features nur für WSUS Server

if($wsuscheck.InstallState -eq "Installed")

{

$guiForm.Controls.Add($selectContentsize)

$guiForm.Controls.Add($selectWSUSErrors)

$guiForm.Controls.Add($selectWSUSSync)

$guiForm.Controls.Add($selectWSUSCleanup)

}



if($hvcheck.InstallState -eq "Installed")

{

	$guiForm.Controls.Add($selectHVCheck)

}



if($wsbcheck.InstallState -eq "Installed")

{

	$guiForm.Controls.Add($selectdiskrotation)

}





$guiForm.Controls.Add($selectClear)

#AD Features nur für AD Server

if($adcheck.InstallState -eq "Installed")

{

$guiForm.Controls.Add($selectGETAD)

$guiForm.Controls.Add($selectSRVUP)

$guiForm.Controls.Add($selectClientUP)

$guiForm.Controls.Add($selectDFSRCheck)

}

$guiForm.Controls.Add($selectUpdatetimes)



if($beta -eq 'beta')

{

$guiForm.Controls.Add($selectWsusreport)



$guiForm.Controls.Add($selectContentsize)

$guiForm.Controls.Add($selectWSUSErrors)

$guiForm.Controls.Add($selectWSUSSync)

$guiForm.Controls.Add($selectGETAD)

$guiForm.Controls.Add($selectSRVUP)

$guiForm.Controls.Add($selectClientUP)

$guiForm.Controls.Add($selectHVCheck)

}

#Starting the GUI

$guiForm.ShowDialog() 

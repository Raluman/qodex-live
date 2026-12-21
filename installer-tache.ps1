<#
  À lancer UNE fois sur le PC ATAS, seulement après accord de Raphael.
  Crée la tâche planifiée « QodeX vue en direct » (utilisateur courant, sans droits admin) :
  démarre à l'ouverture de session et se relance toutes les 15 min si elle s'est arrêtée.
  Désinstaller : Unregister-ScheduledTask -TaskName 'QodeX vue en direct' -Confirm:$false
#>
param([Parameter(Mandatory = $true)][string]$GistId)
$script = Join-Path $PSScriptRoot 'publier-vue-live.ps1'
$arg = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$script`" -GistId $GistId"
$action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $arg -WorkingDirectory $PSScriptRoot
$t1 = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
$t2 = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 15) -RepetitionDuration (New-TimeSpan -Days 3650)
$set = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -ExecutionTimeLimit ([TimeSpan]::Zero) -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
Register-ScheduledTask -TaskName 'QodeX vue en direct' -Action $action -Trigger $t1, $t2 -Settings $set -Description 'Publie la vue lecture seule du robot Key M2K (gist GitHub). Ne touche pas à ATAS.' | Out-Null
Start-ScheduledTask -TaskName 'QodeX vue en direct'
'Tâche créée et démarrée. Journal des erreurs : ' + (Join-Path $env:LOCALAPPDATA 'QodexLive\publier.log')

<#
.SYNOPSIS
    Export lisible de la configuration Veeam Backup & Replication v12 / v13.

.DESCRIPTION
    Génère dans un dossier horodaté :
      - Rapport.html      : rapport lisible (sommaire, repositories, jobs détaillés, VM sauvegardées)
      - *.csv             : un CSV par section (séparateur ';', UTF-8 BOM -> ouvre proprement dans Excel FR)
      - Export.json       : l'ensemble des données collectées
      - Export.xlsx       : classeur multi-onglets (seulement si le module ImportExcel est présent)

    Compatibilité :
      - VBR v12  : Windows PowerShell 5.1 ou PowerShell 7, sur le serveur VBR ou une machine avec la console.
      - VBR v13  : PowerShell 7 OBLIGATOIRE (pwsh.exe). Sur Veeam Software Appliance (Linux), exécuter depuis
                   un poste Windows avec la console v13 (ou le module Linux) avec -Server <appliance>.

    Le script est en lecture seule : aucun Set-/Start-/Remove- n'est appelé.

.PARAMETER Server
    Serveur VBR (défaut : localhost).
.PARAMETER Credential
    Identifiants (optionnel, sinon compte courant).
.PARAMETER Port
    Port de connexion distante (non transmis si absent : Veeam utilise 9392 en v12, 443 en v13).
.PARAMETER OutputPath
    Dossier racine de sortie (défaut : dossier courant).
.PARAMETER IncludeSizes
    Calcule la taille des points de restauration par VM (plus lent sur gros environnements).
.PARAMETER ForceAcceptTlsCertificate
    v13 uniquement : accepte le certificat TLS du serveur à la connexion.

.EXAMPLE
    .\Export-VBRConfig.ps1
.EXAMPLE
    pwsh -File .\Export-VBRConfig.ps1 -Server vbr13.domaine.local -Credential (Get-Credential) -ForceAcceptTlsCertificate -IncludeSizes
#>
[CmdletBinding()]
param(
    [string]$Server = 'localhost',
    [pscredential]$Credential,
    [int]$Port,
    [string]$OutputPath = (Get-Location).Path,
    [switch]$IncludeSizes,
    [switch]$ForceAcceptTlsCertificate
)

$ErrorActionPreference = 'Stop'
$WarningPreference     = 'SilentlyContinue'   # Masque les avertissements de dépréciation Get-VBRJob

#region ---------- Helpers ----------
function Get-Safe {
    param([scriptblock]$Script, $Default = '')
    try { $r = & $Script; if ($null -eq $r) { $Default } else { $r } } catch { $Default }
}

function Test-Cmd { param([string]$Name) [bool](Get-Command $Name -ErrorAction SilentlyContinue) }

function Test-Simple {
    param($v)
    return ($v -is [string] -or $v -is [enum] -or $v -is [datetime] -or $v -is [guid] -or
            $v -is [timespan] -or $v -is [decimal] -or $v.GetType().IsPrimitive)
}

# Aplatit un objet en "Prop=Valeur; Prop={...}" (fallback universel quand les propriétés varient selon la version)
function Format-Flat {
    param($Obj, [int]$Depth = 1, [int]$MaxLen = 3000)
    if ($null -eq $Obj) { return '' }
    if (Test-Simple $Obj) { return [string]$Obj }
    if ($Obj -is [System.Collections.IEnumerable]) {
        return (@($Obj | ForEach-Object { Format-Flat $_ $Depth $MaxLen }) -join ' | ')
    }
    $parts = foreach ($p in $Obj.PSObject.Properties) {
        if ($p.MemberType -notin 'Property', 'NoteProperty') { continue }
        try { $v = $p.Value } catch { continue }
        if ($null -eq $v -or "$v" -eq '') { continue }
        if (Test-Simple $v) { "$($p.Name)=$v" }
        elseif ($Depth -gt 0) { "$($p.Name)={" + (Format-Flat $v ($Depth - 1) $MaxLen) + "}" }
    }
    $s = ($parts -join '; ')
    if ($s.Length -gt $MaxLen) { $s = $s.Substring(0, $MaxLen) + ' …' }
    return $s
}

function ConvertTo-KV {
    param([System.Collections.IDictionary]$Hash)
    foreach ($k in $Hash.Keys) { [pscustomobject]@{ 'Propriété' = $k; 'Valeur' = [string]$Hash[$k] } }
}

function Get-CompressionLabel {
    param($Level)
    switch ("$Level") { '0' {'Aucune'} '4' {'Dedupe-friendly'} '5' {'Optimale'} '6' {'Haute'} '9' {'Extrême'} default {"$Level"} }
}

function Get-BlockSizeLabel {
    param($Bs)
    switch -Wildcard ("$Bs") {
        '*8192*' {'Gros blocs (8 Mo)'} '*4096*' {'Gros blocs (4 Mo)'} '*1024*' {'Stockage local (1 Mo)'}
        '*512*'  {'LAN (512 Ko)'}      '*256*'  {'WAN (256 Ko)'}      default  {"$Bs"}
    }
}

function Get-AlgorithmLabel {
    param($Alg)
    switch -Wildcard ("$Alg") { 'Increment' {'Incrémental (forward)'} 'Synt*' {'Incrémental inversé'} default {"$Alg"} }
}

function Format-JobSchedule {
    param($Job, $AllJobs)
    $so = Get-Safe { $Job.ScheduleOptions } $null
    if (-not $so) { return '' }
    $out = @()
    if (Get-Safe { $so.OptionsDaily.Enabled } $false) {
        $d = $so.OptionsDaily
        $days = if ("$($d.Kind)" -eq 'Everyday') { 'tous les jours' } elseif ("$($d.Kind)" -eq 'WeekDays') { 'jours ouvrés' } else { ($d.Days -join ',') }
        $out += "Quotidien ($days) à $(Get-Safe { $d.TimeLocal.ToString('HH:mm') })"
    }
    if (Get-Safe { $so.OptionsMonthly.Enabled } $false) {
        $m = $so.OptionsMonthly
        $when = if ("$($m.DayNumberInMonth)" -eq 'OnDay') { "le $($m.DayOfMonth)" } else { "$($m.DayNumberInMonth) $($m.DayOfWeek)" }
        $out += "Mensuel ($when, mois : $($m.Months -join ',')) à $(Get-Safe { $m.TimeLocal.ToString('HH:mm') })"
    }
    if (Get-Safe { $so.OptionsPeriodically.Enabled } $false) {
        $p = $so.OptionsPeriodically
        $out += "Périodique : toutes les $($p.FullPeriod) $($p.Kind)"
    }
    if (Get-Safe { $so.OptionsContinuous.Enabled } $false) { $out += 'Continu' }
    $prev = Get-Safe { $Job.PreviousJobIdInScheduleChain } $null
    if ($prev -and "$prev" -ne '00000000-0000-0000-0000-000000000000') {
        $pj = $AllJobs | Where-Object { "$($_.Id)" -eq "$prev" } | Select-Object -First 1
        $out += "Après le job : $(if ($pj) { $pj.Name } else { $prev })"
    }
    if (Get-Safe { $so.RetrySpecified } $false) { $out += "Relances : $($so.RetryTimes) x, attente $($so.RetryTimeout) min" }
    if (Get-Safe { $so.OptionsBackupWindow.IsEnabled } $false) { $out += 'Fenêtre de sauvegarde : activée' }
    if (-not $out) { return 'Aucune planification (manuel)' }
    return ($out -join ' ; ')
}
#endregion

#region ---------- Module & connexion ----------
Write-Host "PowerShell $($PSVersionTable.PSVersion)" -ForegroundColor DarkGray
try {
    Import-Module Veeam.Backup.PowerShell -DisableNameChecking -ErrorAction Stop
} catch {
    if ($PSVersionTable.PSVersion.Major -lt 7) {
        throw "Module Veeam introuvable sous PowerShell $($PSVersionTable.PSVersion). Pour VBR v13, relancer avec pwsh.exe (PowerShell 7)."
    }
    throw "Impossible de charger Veeam.Backup.PowerShell : $($_.Exception.Message)"
}

# Connexion
#  - Local (sans -Server ni -Credential) : Connect-VBRServer natif (v13 -> 127.0.0.1:443, v12 -> localhost:9392)
#  - Distant : -Port n'est transmis que s'il est fourni explicitement (v12 = 9392, v13 = 443 par défaut)
$isLocal = ($Server -in 'localhost', '127.0.0.1', '.', $env:COMPUTERNAME) -and -not $Credential
$session = Get-Safe { Get-VBRServerSession } $null

$reuse = $false
if ($session) {
    if ($isLocal -and $session.Server -in 'localhost', '127.0.0.1', '::1', $env:COMPUTERNAME) { $reuse = $true }
    elseif (-not $isLocal -and ($session.Server -eq $Server -or ($session.Server -split '\.')[0] -eq ($Server -split '\.')[0])) { $reuse = $true }
}

if (-not $reuse) {
    if ($session) { Disconnect-VBRServer }
    $tlsSupported = (Get-Command Connect-VBRServer).Parameters.ContainsKey('ForceAcceptTlsCertificate')
    try {
        if ($isLocal) {
            Connect-VBRServer
        } else {
            $cp = @{ Server = $Server }
            if ($PSBoundParameters.ContainsKey('Port')) { $cp.Port = $Port }
            if ($Credential) { $cp.Credential = $Credential }
            if ($ForceAcceptTlsCertificate -and $tlsSupported) { $cp.ForceAcceptTlsCertificate = $true }
            Connect-VBRServer @cp
        }
    } catch {
        $e = $_.Exception; $chain = @()
        while ($e) { $chain += "[$($e.GetType().Name)] $($e.Message)"; $e = $e.InnerException }
        $msg = $chain -join ' -> '
        if ($msg -match 'SSL|TLS|certificate|certificat') {
            throw "Connexion TLS refusée vers '$Server'. Pistes : port (v13 = 443, v12 = 9392), " +
                  "-ForceAcceptTlsCertificate, nom du certificat (FQDN). Détail : $msg"
        }
        throw
    }
    $session = Get-VBRServerSession
}
Write-Host "Session : $($session.User) @ $($session.Server):$($session.Port)" -ForegroundColor DarkGray
if ($isLocal) { $Server = $env:COMPUTERNAME }

$vbrVersion = Get-Safe { (Get-VBRBackupServerInfo).Build.ToString() } (Get-Safe { (Get-Module Veeam.Backup.PowerShell).Version.ToString() } 'inconnue')
$stamp  = Get-Date -Format 'yyyyMMdd_HHmm'
$outDir = Join-Path $OutputPath "VBR_Export_$($Server)_$stamp"
New-Item -ItemType Directory -Path $outDir -Force | Out-Null
Write-Host "Connecté à $Server (build $vbrVersion) -> $outDir" -ForegroundColor Cyan
#endregion

#region ---------- Repositories ----------
Write-Host 'Repositories…'
$repoRows = @()
foreach ($r in @(Get-VBRBackupRepository)) {
    $c = Get-Safe { $r.GetContainer() } $null
    $total = Get-Safe { [math]::Round($c.CachedTotalSpace.InBytes / 1GB, 1) } ''
    $free  = Get-Safe { [math]::Round($c.CachedFreeSpace.InBytes / 1GB, 1) } ''
    $repoRows += [pscustomobject][ordered]@{
        'Nom'               = $r.Name
        'Type'              = Get-Safe { $r.TypeDisplay } $r.Type
        'Serveur'           = Get-Safe { $r.GetHost().Name }
        'Chemin'            = Get-Safe { $r.FriendlyPath } $r.Path
        'Capacité (Go)'     = $total
        'Libre (Go)'        = $free
        'Utilisé (%)'       = Get-Safe { [math]::Round((1 - $free / $total) * 100, 1) }
        'Tâches max'        = Get-Safe { $r.Options.MaxTaskCount }
        'Limite débit'      = Get-Safe { $r.Options.CombinedDataRateLimit }
        'Fichier par VM'    = Get-Safe { $r.Options.OneBackupFilePerVm }
        'Description'       = $r.Description
        'Options (brut)'    = Get-Safe { Format-Flat $r.Options 0 }
    }
}

$sobrRows = @()
foreach ($s in @(Get-Safe { Get-VBRBackupRepository -ScaleOut } @())) {
    $sobrRows += [pscustomobject][ordered]@{
        'Nom'               = $s.Name
        'Politique'         = Get-Safe { $s.PolicyType }
        'Extents (perf.)'   = Get-Safe { (@($s.Extent) | ForEach-Object { $_.Repository.Name }) -join ', ' }
        'Capacity tier'     = Get-Safe { (@($s.CapacityExtent) | ForEach-Object { $_.Repository.Name }) -join ', ' }
        'Archive tier'      = Get-Safe { (@($s.ArchiveExtent) | ForEach-Object { $_.Repository.Name }) -join ', ' }
        'Description'       = $s.Description
    }
}

$objRepoRows = @()
if (Test-Cmd 'Get-VBRObjectStorageRepository') {
    foreach ($o in @(Get-Safe { Get-VBRObjectStorageRepository } @())) {
        $objRepoRows += [pscustomobject][ordered]@{
            'Nom'         = $o.Name
            'Type'        = Get-Safe { $o.Type }
            'Description' = Get-Safe { $o.Description }
            'Détails'     = Get-Safe { Format-Flat $o 0 }
        }
    }
}
#endregion

#region ---------- Jobs VM (backup / réplication) ----------
Write-Host 'Jobs VM…'
$allJobs      = @(Get-Safe { Get-VBRJob -WarningAction SilentlyContinue } @())
$copyJobsNew  = @(if (Test-Cmd 'Get-VBRBackupCopyJob') { Get-Safe { Get-VBRBackupCopyJob } @() })
$copyIds      = @($copyJobsNew | ForEach-Object { "$($_.Id)" })

$jobSummary   = @()
$jobDetails   = @()     # liste de @{ Name; KV; Objects }
$scopeRows    = @()
$taskStatus   = @{}

foreach ($job in $allJobs) {
    if ($copyIds -contains "$($job.Id)") { continue }   # traité dans la section Backup Copy
    $opts = Get-Safe { $job.GetOptions() } $null
    $bso  = Get-Safe { $opts.BackupStorageOptions } $null
    $bto  = Get-Safe { $opts.BackupTargetOptions } $null
    $vss  = Get-Safe { Get-VBRJobVSSOptions -Job $job } $null
    $last = Get-Safe { $job.FindLastSession() } $null
    $target = Get-Safe { $job.GetTargetRepository().Name } (Get-Safe { $job.GetTargetHost().Name })

    $retType = Get-Safe { "$($bso.RetentionType)" }
    $retVal  = if ($retType -match 'Day') { Get-Safe { $bso.RetainDaysToKeep } $bso.RetainCycles } else { Get-Safe { $bso.RetainCycles } }
    $retTxt  = if ($retType -match 'Day') { "$retVal jours" } else { "$retVal points" }

    $gfs = Get-Safe { $opts.GfsPolicy } $null
    $gfsTxt = if (Get-Safe { $gfs.IsEnabled } $false) {
        @(
            if (Get-Safe { $gfs.Weekly.IsEnabled }  $false) { "Hebdo : $($gfs.Weekly.KeepBackupsForNumberOfWeeks) sem." }
            if (Get-Safe { $gfs.Monthly.IsEnabled } $false) { "Mensuel : $($gfs.Monthly.KeepBackupsForNumberOfMonths) mois" }
            if (Get-Safe { $gfs.Yearly.IsEnabled }  $false) { "Annuel : $($gfs.Yearly.KeepBackupsForNumberOfYears) ans" }
        ) -join ' ; '
    } else { 'Désactivé' }

    $objs = @(Get-Safe { Get-VBRJobObject -Job $job } @())
    $incl = @($objs | Where-Object { "$($_.Type)" -ne 'Exclude' })
    $excl = @($objs | Where-Object { "$($_.Type)" -eq 'Exclude' })

    $sched = Format-JobSchedule -Job $job -AllJobs $allJobs

    $jobSummary += [pscustomobject][ordered]@{
        'Job'              = $job.Name
        'Type'             = Get-Safe { $job.TypeToString } $job.JobType
        'Activé'           = Get-Safe { $job.IsScheduleEnabled }
        'Cible'            = $target
        'Rétention'        = $retTxt
        'GFS'              = $gfsTxt
        'Planification'    = $sched
        'Nb objets'        = $incl.Count
        'Dernier résultat' = Get-Safe { "$($last.Result)" }
        'Dernière fin'     = Get-Safe { $last.EndTime.ToString('yyyy-MM-dd HH:mm') }
    }

    $kv = [ordered]@{
        'Nom'                        = $job.Name
        'Description'                = $job.Description
        'Type'                       = Get-Safe { $job.TypeToString } $job.JobType
        'Planification activée'      = Get-Safe { $job.IsScheduleEnabled }
        'Planification'              = $sched
        'Cible (repository / hôte)'  = $target
        'Proxy'                      = if (Get-Safe { $opts.JobOptions.SourceProxyAutoDetect } $false) { 'Automatique' } else { Get-Safe { (@($job.GetProxy()) | ForEach-Object Name) -join ', ' } }
        'Rétention'                  = $retTxt
        'GFS'                        = $gfsTxt
        'Mode de sauvegarde'         = Get-AlgorithmLabel (Get-Safe { $bto.Algorithm })
        'Synthetic full'             = if (Get-Safe { $bto.TransformFullToSyntethic } $false) { "Oui ($((Get-Safe { $bto.TransformToSyntethicDays }) -join ','))" } else { 'Non' }
        'Active full'                = if (Get-Safe { $bso.EnableFullBackup } $false) { "Oui ($(Get-Safe { $bto.FullBackupScheduleKind }) : $((Get-Safe { $bto.FullBackupDays }) -join ','))" } else { 'Non' }
        'Health check'               = Get-Safe { "$($bto.RecheckScheduleKind) $((@($bto.RecheckDays)) -join ',')" }
        'Compact full'               = Get-Safe { "$($bto.CompactFullBackupScheduleKind) $((@($bto.CompactFullBackupDays)) -join ',')" }
        'Compression'                = Get-CompressionLabel (Get-Safe { $bso.CompressionLevel })
        'Optimisation stockage'      = Get-BlockSizeLabel (Get-Safe { $bso.StgBlockSize })
        'Déduplication inline'       = Get-Safe { $bso.EnableDeduplication }
        'Chiffrement'                = Get-Safe { $bso.StorageEncryptionEnabled }
        'Exclure swap'               = Get-Safe { $opts.ViSourceOptions.ExcludeSwapFile }
        'Exclure blocs supprimés'    = Get-Safe { $opts.ViSourceOptions.DirtyBlocksNullingEnabled }
        'CBT / RCT'                  = Get-Safe { $opts.ViSourceOptions.UseChangeTracking }
        'Snapshots stockage (SAN)'   = Get-Safe { $opts.SanIntegrationOptions.UseSanSnapshots }
        'Application-aware (VSS)'    = Get-Safe { $vss.Enabled }
        'VSS : ignorer erreurs'      = Get-Safe { $vss.IgnoreErrors }
        'Indexation fichiers'        = Get-Safe { $vss.GuestFSIndexingType }
        'Script pré-job'             = if (Get-Safe { $opts.JobScriptCommand.PreScriptEnabled } $false) { $opts.JobScriptCommand.PreScriptCommandLine } else { 'Non' }
        'Script post-job'            = if (Get-Safe { $opts.JobScriptCommand.PostScriptEnabled } $false) { $opts.JobScriptCommand.PostScriptCommandLine } else { 'Non' }
        'Notification e-mail'        = if (Get-Safe { $opts.NotificationOptions.SendEmailNotification2AdditionalAddresses } $false) { $opts.NotificationOptions.EmailNotificationAdditionalAddresses } else { 'Non' }
        'Notification SNMP'          = Get-Safe { $opts.NotificationOptions.SnmpNotification }
        'Objets inclus'              = ($incl | ForEach-Object Name) -join ', '
        'Objets exclus'              = ($excl | ForEach-Object Name) -join ', '
        'Dernier résultat'           = Get-Safe { "$($last.Result) le $($last.EndTime.ToString('yyyy-MM-dd HH:mm'))" }
    }
    if ("$($job.JobType)" -match 'Replica') {
        $kv['Suffixe réplica']       = Get-Safe { $opts.ViReplicaTargetOptions.ReplicaNameSuffix }
        $kv['Datastore cible']       = Get-Safe { $opts.ViReplicaTargetOptions.DatastoreName }
    }

    $objTable = foreach ($o in $objs) {
        $row = [pscustomobject][ordered]@{
            'Job'          = $job.Name
            'Objet'        = $o.Name
            'Inclusion'    = "$($o.Type)"
            'Emplacement'  = Get-Safe { $o.Location }
            'Taille approx'= Get-Safe { $o.ApproxSizeString }
        }
        $scopeRows += $row
        $row
    }
    $jobDetails += @{ Name = $job.Name; KV = $kv; Objects = @($objTable) }

    # Statut par VM de la dernière session
    if ($last) {
        foreach ($t in @(Get-Safe { Get-VBRTaskSession -Session $last } @())) {
            $taskStatus["$($job.Name)|$($t.Name)"] = "$($t.Status)"
        }
    }
}
#endregion

#region ---------- Backup Copy ----------
Write-Host 'Backup copy…'
$copyRows = @()
foreach ($j in $copyJobsNew) {
    $copyRows += [pscustomobject][ordered]@{
        'Job'             = $j.Name
        'Activé'          = Get-Safe { $j.JobEnabled }
        'Mode'            = Get-Safe { $j.Mode }
        'Jobs sources'    = Get-Safe { (@($j.BackupJob) | ForEach-Object Name) -join ', ' }
        'Repo cible'      = Get-Safe { $j.TargetRepository.Name }
        'Rétention'       = Get-Safe { "$($j.RetentionNumber) $($j.RetentionType)" }
        'GFS'             = Get-Safe { Format-Flat $j.GFSOptions 1 }
        'Planification'   = Get-Safe { Format-Flat $j.ScheduleOptions 1 }
        'Description'     = Get-Safe { $j.Description }
    }
}
#endregion

#region ---------- Agents ----------
Write-Host 'Jobs agents…'
$agentRows = @()
if (Test-Cmd 'Get-VBRComputerBackupJob') {
    foreach ($a in @(Get-Safe { Get-VBRComputerBackupJob } @())) {
        $agentRows += [pscustomobject][ordered]@{
            'Job'             = $a.Name
            'Activé'          = Get-Safe { $a.JobEnabled }
            'Mode'            = Get-Safe { $a.Mode }
            'OS'              = Get-Safe { $a.OSPlatform }
            'Type'            = Get-Safe { $a.BackupType }
            'Objets'          = Get-Safe { (@($a.BackupObject) | ForEach-Object Name) -join ', ' }
            'Repository'      = Get-Safe { $a.BackupRepository.Name }
            'Rétention'       = Get-Safe { Format-Flat $a.RetentionPolicy 0 }
            'Planification'   = Get-Safe { Format-Flat $a.ScheduleOptions 1 }
            'Description'     = Get-Safe { $a.Description }
        }
        foreach ($bo in @(Get-Safe { $a.BackupObject } @())) {
            $scopeRows += [pscustomobject][ordered]@{
                'Job' = $a.Name; 'Objet' = $bo.Name; 'Inclusion' = 'Include'
                'Emplacement' = Get-Safe { "$($bo.Type)" }; 'Taille approx' = ''
            }
        }
    }
}
#endregion

#region ---------- Fichiers / NAS (unstructured) ----------
$nasRows = @()
$nasCmd = if (Test-Cmd 'Get-VBRUnstructuredBackupJob') { 'Get-VBRUnstructuredBackupJob' } elseif (Test-Cmd 'Get-VBRNASBackupJob') { 'Get-VBRNASBackupJob' } else { $null }
if ($nasCmd) {
    Write-Host 'Jobs fichiers / NAS…'
    foreach ($n in @(Get-Safe { & $nasCmd } @())) {
        $nasRows += [pscustomobject][ordered]@{
            'Job'          = $n.Name
            'Activé'       = Get-Safe { $n.JobEnabled }
            'Objets'       = Get-Safe { Format-Flat $n.BackupObject 1 }
            'Repository'   = Get-Safe { $n.ShortTermBackupRepository.Name } (Get-Safe { $n.BackupRepository.Name })
            'Rétention'    = Get-Safe { "$($n.ShortTermRetentionPeriod) $($n.ShortTermRetentionType)" }
            'Planification'= Get-Safe { Format-Flat $n.ScheduleOptions 1 }
            'Description'  = Get-Safe { $n.Description }
        }
    }
}
#endregion

#region ---------- SureBackup ----------
$sbJobRows = @(); $sbDetails = @(); $sbVerifRows = @(); $appGroupRows = @(); $vlabRows = @()
if (Test-Cmd 'Get-VBRSureBackupJob') {
    Write-Host 'SureBackup…'

    # Virtual labs
    foreach ($l in @(Get-Safe { Get-VBRVirtualLab } @())) {
        $vlabRows += [pscustomobject][ordered]@{
            'Virtual lab'  = $l.Name
            'Plateforme'   = Get-Safe { "$($l.Platform)" } (Get-Safe { $l.GetType().Name })
            'Hôte'         = Get-Safe { $l.Server.Name } (Get-Safe { $l.Host.Name })
            'Description'  = Get-Safe { $l.Description }
            'Détails'      = Get-Safe { Format-Flat $l 0 }
        }
    }

    # Application groups
    foreach ($g in @(Get-Safe { Get-VBRApplicationGroup } @())) {
        $vms = @(Get-Safe { $g.VM } (Get-Safe { $g.VirtualMachine } @()))
        $appGroupRows += [pscustomobject][ordered]@{
            'Application group' = $g.Name
            'Plateforme'        = Get-Safe { "$($g.Platform)" }
            'Nb VM'             = $vms.Count
            'VM (ordre de démarrage)' = ($vms | ForEach-Object {
                    $n = Get-Safe { $_.Name } (Get-Safe { $_.VM.Name })
                    $roles = Get-Safe { (@($_.Role) | ForEach-Object { "$_" }) -join '/' }
                    if ($roles) { "$n [$roles]" } else { $n } }) -join ', '
            'Description'       = Get-Safe { $g.Description }
        }
    }

    # Sessions SureBackup (pour le dernier résultat)
    $sbSessions = @(Get-Safe { Get-VBRSureBackupSession } @())

    foreach ($j in @(Get-Safe { Get-VBRSureBackupJob } @())) {
        $linked  = @(Get-Safe { $j.LinkedJob } @())
        $linkedTxt = ($linked | ForEach-Object {
                $ln = Get-Safe { $_.Job.Name } (Get-Safe { $_.Name })
                $lr = Get-Safe { (@($_.Role) | ForEach-Object { "$_" }) -join '/' }
                if ($lr) { "$ln [$lr]" } else { $ln } }) -join ', '
        $vo = Get-Safe { $j.VerificationOptions } $null
        $so = Get-Safe { $j.ScheduleOptions } $null
        $last = @($sbSessions | Where-Object { "$($_.JobId)" -eq "$($j.Id)" -or $_.JobName -eq $j.Name } |
                  Sort-Object { Get-Safe { $_.CreationTime } (Get-Safe { $_.EndTime } ([datetime]0)) } -Descending | Select-Object -First 1)
        $last = if ($last.Count) { $last[0] } else { $null }
        $lastTxt = Get-Safe { "$($last.Result) le $(([datetime]$last.EndTime).ToString('yyyy-MM-dd HH:mm'))" }

        $sbJobRows += [pscustomobject][ordered]@{
            'Job SureBackup'    = $j.Name
            'Activé'            = Get-Safe { $j.IsEnabled } (Get-Safe { $j.JobEnabled })
            'Virtual lab'       = Get-Safe { $j.VirtualLab.Name }
            'Application group' = Get-Safe { $j.ApplicationGroup.Name }
            'Jobs liés'         = $linkedTxt
            'Planification'     = Get-Safe { Format-Flat $so 1 }
            'Dernier résultat'  = $lastTxt
        }

        $kv = [ordered]@{
            'Nom'                              = $j.Name
            'Description'                      = Get-Safe { $j.Description }
            'Plateforme'                       = Get-Safe { "$($j.Platform)" }
            'Activé'                           = Get-Safe { $j.IsEnabled } (Get-Safe { $j.JobEnabled })
            'Virtual lab'                      = Get-Safe { $j.VirtualLab.Name }
            'Application group'                = Get-Safe { $j.ApplicationGroup.Name }
            'Garder l''application group allumé' = Get-Safe { $j.KeepApplicationGroupRunning }
            'Lier des jobs'                    = Get-Safe { $j.LinkToJobs } (Get-Safe { $j.EnableLinkJob })
            'Jobs liés [rôles]'                = $linkedTxt
            'VM démarrées simultanément (max)' = Get-Safe { $j.MaxConcurrentVMs }
            'Machines aléatoires'              = Get-Safe { "$($j.ProcessRandomMachines) (max $($j.RandomMachinesMaxCount))" }
            'Options de vérification'          = Get-Safe { Format-Flat $vo 1 }
            'Planification'                    = Get-Safe { Format-Flat $so 1 }
            'Dernier résultat'                 = $lastTxt
        }
        if ($linked.Count) {
            $i = 0
            foreach ($l in $linked) {
                $i++
                $kv["Job lié $i – options"] = Get-Safe { Format-Flat $l 1 }
            }
        }
        $sbDetails += @{ Name = $j.Name; KV = $kv }

        # Résultat par VM de la dernière session
        if ($last -and (Test-Cmd 'Get-VBRSureBackupTaskSession')) {
            foreach ($t in @(Get-Safe { Get-VBRSureBackupTaskSession -Session $last } @())) {
                $sbVerifRows += [pscustomobject][ordered]@{
                    'Job SureBackup' = $j.Name
                    'VM'             = Get-Safe { $t.Name } (Get-Safe { $t.VMName })
                    'Résultat'       = Get-Safe { "$($t.Result)" } (Get-Safe { "$($t.Status)" })
                    'Démarrage'      = Get-Safe { ([datetime]$t.StartTime).ToString('yyyy-MM-dd HH:mm') }
                    'Fin'            = Get-Safe { ([datetime]$t.EndTime).ToString('yyyy-MM-dd HH:mm') }
                    'Détails'        = Get-Safe { Format-Flat $t 0 1000 }
                }
            }
        }
    }
}
#endregion

#region ---------- VM réellement sauvegardées (points de restauration) ----------
Write-Host 'Points de restauration par VM…'
$vmRows = @()
foreach ($b in @(Get-Safe { Get-VBRBackup -WarningAction SilentlyContinue } @())) {
    $repoName = Get-Safe { $b.GetRepository().Name } (Get-Safe { $b.FindRepository().Name })
    $rps = @(Get-Safe { Get-VBRRestorePoint -Backup $b } @())
    foreach ($g in ($rps | Group-Object Name)) {
        $sorted = @($g.Group | Sort-Object CreationTime)
        $size = ''
        if ($IncludeSizes) {
            $size = Get-Safe { [math]::Round((($g.Group | ForEach-Object { $_.GetStorage().Stats.BackupSize }) | Measure-Object -Sum).Sum / 1GB, 2) }
        }
        $vmRows += [pscustomobject][ordered]@{
            'VM / machine'        = $g.Name
            'Job / backup'        = $b.JobName
            'Type'                = Get-Safe { $b.TypeToString } "$($b.JobType)"
            'Repository'          = $repoName
            'Nb points'           = $g.Count
            'Fulls'               = @($g.Group | Where-Object { "$($_.Type)" -eq 'Full' }).Count
            'Plus ancien'         = Get-Safe { $sorted[0].CreationTime.ToString('yyyy-MM-dd HH:mm') }
            'Plus récent'         = Get-Safe { $sorted[-1].CreationTime.ToString('yyyy-MM-dd HH:mm') }
            'Taille totale (Go)'  = $size
            'Statut dernière session' = Get-Safe { $taskStatus["$($b.JobName)|$($g.Name)"] }
            'Orphelin'            = if ($allJobs.Name -contains $b.JobName -or $agentRows.Job -contains $b.JobName -or $copyRows.Job -contains $b.JobName) { 'Non' } else { 'Oui (job supprimé ?)' }
        }
    }
}
$vmRows = @($vmRows | Sort-Object 'VM / machine', 'Job / backup')
#endregion

#region ---------- Exports CSV / JSON / XLSX ----------
$csvEnc = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
$sections = [ordered]@{
    'Repositories'       = $repoRows
    'SOBR'               = $sobrRows
    'ObjectStorage'      = $objRepoRows
    'Jobs_Resume'        = $jobSummary
    'Jobs_Perimetre'     = $scopeRows
    'BackupCopy'         = $copyRows
    'Agents'             = $agentRows
    'Fichiers_NAS'       = $nasRows
    'SureBackup_Jobs'    = $sbJobRows
    'SureBackup_Verif'   = $sbVerifRows
    'ApplicationGroups'  = $appGroupRows
    'VirtualLabs'        = $vlabRows
    'VM_Sauvegardees'    = $vmRows
}
foreach ($k in $sections.Keys) {
    if (@($sections[$k]).Count) {
        $sections[$k] | Export-Csv -Path (Join-Path $outDir "$k.csv") -Delimiter ';' -NoTypeInformation -Encoding $csvEnc
    }
}
$jobDetailsFlat = foreach ($d in @($jobDetails) + @($sbDetails)) { foreach ($key in $d.KV.Keys) { [pscustomobject]@{ Job = $d.Name; 'Propriété' = $key; Valeur = [string]$d.KV[$key] } } }
$jobDetailsFlat | Export-Csv -Path (Join-Path $outDir 'Jobs_Details.csv') -Delimiter ';' -NoTypeInformation -Encoding $csvEnc

$json = [ordered]@{ Serveur = $Server; Build = $vbrVersion; Date = (Get-Date).ToString('s') }
foreach ($k in $sections.Keys) { $json[$k] = @($sections[$k]) }
$json['Jobs_Details'] = @($jobDetails | ForEach-Object { [ordered]@{ Job = $_.Name; Parametres = $_.KV } })
$json['SureBackup_Details'] = @($sbDetails | ForEach-Object { [ordered]@{ Job = $_.Name; Parametres = $_.KV } })
$json | ConvertTo-Json -Depth 6 | Out-File -FilePath (Join-Path $outDir 'Export.json') -Encoding UTF8

if (Get-Module -ListAvailable -Name ImportExcel) {
    Import-Module ImportExcel
    $xlsx = Join-Path $outDir 'Export.xlsx'
    foreach ($k in $sections.Keys) {
        if (@($sections[$k]).Count) { $sections[$k] | Export-Excel -Path $xlsx -WorksheetName $k -AutoSize -FreezeTopRow -BoldTopRow -AutoFilter }
    }
    if ($jobDetailsFlat) { $jobDetailsFlat | Export-Excel -Path $xlsx -WorksheetName 'Jobs_Details' -AutoSize -FreezeTopRow -BoldTopRow -AutoFilter }
}
#endregion

#region ---------- Rapport HTML ----------
$css = @'
<style>
body{font-family:Segoe UI,Arial,sans-serif;font-size:13px;margin:24px;color:#1f2937;background:#fafafa}
h1{color:#00703c;margin-bottom:4px} h2{border-bottom:2px solid #00b336;padding-bottom:4px;margin-top:36px}
h3{margin:24px 0 6px;color:#00703c}
table{border-collapse:collapse;margin:6px 0 14px;background:#fff;width:100%}
th{background:#00703c;color:#fff;text-align:left;padding:5px 8px;position:sticky;top:0}
td{border:1px solid #e5e7eb;padding:4px 8px;vertical-align:top;word-break:break-word}
tr:nth-child(even) td{background:#f3f4f6}
.kv td:first-child{width:260px;font-weight:600;background:#eef7f1}
.meta{color:#6b7280} .toc a{margin-right:14px}
.Success{color:#047857;font-weight:600} .Warning{color:#b45309;font-weight:600} .Failed{color:#b91c1c;font-weight:600}
</style>
'@

function Add-Table {
    param($Rows, [string]$Class = '')
    if (-not @($Rows).Count) { return '<p class="meta">Aucun élément.</p>' }
    $h = ($Rows | ConvertTo-Html -Fragment | Out-String)
    if ($Class) { $h = $h -replace '<table>', "<table class=`"$Class`">" }
    # Coloration des statuts
    $h = $h -replace '<td>(Success[^<]*)</td>', '<td class="Success">$1</td>' -replace '<td>(Warning[^<]*)</td>', '<td class="Warning">$1</td>' -replace '<td>(Failed[^<]*)</td>', '<td class="Failed">$1</td>'
    $h = $h -replace '<td>(Success)</td>', '<td class="Success">$1</td>' -replace '<td>(Warning)</td>', '<td class="Warning">$1</td>' -replace '<td>(Failed)</td>', '<td class="Failed">$1</td>'
    return $h
}

$sb = New-Object System.Text.StringBuilder
[void]$sb.Append("<!DOCTYPE html><html lang='fr'><head><meta charset='utf-8'><title>Veeam B&amp;R – $Server</title>$css</head><body>")
[void]$sb.Append("<h1>Configuration Veeam Backup &amp; Replication</h1>")
[void]$sb.Append("<p class='meta'>Serveur : <b>$Server</b> — Build : <b>$vbrVersion</b> — Export du $(Get-Date -Format 'dd/MM/yyyy HH:mm')</p>")
[void]$sb.Append("<p class='toc'><a href='#resume'>Résumé</a><a href='#repos'>Repositories</a><a href='#jobs'>Jobs</a><a href='#details'>Détail des jobs</a><a href='#copy'>Backup copy</a><a href='#agents'>Agents</a><a href='#nas'>Fichiers/NAS</a><a href='#surebackup'>SureBackup</a><a href='#vms'>VM sauvegardées</a></p>")

$resume = [ordered]@{
    'Repositories'                = $repoRows.Count
    'Scale-out repositories'      = $sobrRows.Count
    'Object storage repositories' = $objRepoRows.Count
    'Jobs VM (backup/réplica)'    = $jobSummary.Count
    'Jobs backup copy'            = $copyRows.Count
    'Jobs agents'                 = $agentRows.Count
    'Jobs fichiers / NAS'         = $nasRows.Count
    'Jobs SureBackup'             = $sbJobRows.Count
    'Application groups'          = $appGroupRows.Count
    'Virtual labs'                = $vlabRows.Count
    'VM / machines avec points'   = @($vmRows | Select-Object -ExpandProperty 'VM / machine' -Unique).Count
    'Backups orphelins'           = @($vmRows | Where-Object { $_.Orphelin -ne 'Non' }).Count
}
[void]$sb.Append("<h2 id='resume'>Résumé</h2>" + (Add-Table (ConvertTo-KV $resume) 'kv'))
[void]$sb.Append("<h2 id='repos'>Repositories</h2>" + (Add-Table ($repoRows | Select-Object * -ExcludeProperty 'Options (brut)')))
[void]$sb.Append("<h3>Scale-Out Backup Repositories</h3>" + (Add-Table $sobrRows))
[void]$sb.Append("<h3>Object storage</h3>" + (Add-Table $objRepoRows))
[void]$sb.Append("<h2 id='jobs'>Jobs VM – vue d'ensemble</h2>" + (Add-Table $jobSummary))
[void]$sb.Append("<h2 id='details'>Détail des jobs</h2>")
foreach ($d in $jobDetails) {
    $anchor = 'job_' + ($d.Name -replace '[^\w]', '_')
    [void]$sb.Append("<h3 id='$anchor'>$([System.Net.WebUtility]::HtmlEncode($d.Name))</h3>")
    [void]$sb.Append((Add-Table (ConvertTo-KV $d.KV) 'kv'))
    if ($d.Objects.Count) { [void]$sb.Append((Add-Table ($d.Objects | Select-Object * -ExcludeProperty Job))) }
}
[void]$sb.Append("<h2 id='copy'>Backup copy</h2>" + (Add-Table $copyRows))
[void]$sb.Append("<h2 id='agents'>Jobs agents</h2>" + (Add-Table $agentRows))
[void]$sb.Append("<h2 id='nas'>Jobs fichiers / NAS</h2>" + (Add-Table $nasRows))
[void]$sb.Append("<h2 id='surebackup'>SureBackup</h2>" + (Add-Table $sbJobRows))
foreach ($d in $sbDetails) {
    [void]$sb.Append("<h3>$([System.Net.WebUtility]::HtmlEncode($d.Name))</h3>" + (Add-Table (ConvertTo-KV $d.KV) 'kv'))
}
[void]$sb.Append("<h3>Dernière vérification par VM</h3>" + (Add-Table $sbVerifRows))
[void]$sb.Append("<h3>Application groups</h3>" + (Add-Table $appGroupRows))
[void]$sb.Append("<h3>Virtual labs</h3>" + (Add-Table ($vlabRows | Select-Object * -ExcludeProperty 'Détails')))
[void]$sb.Append("<h2 id='vms'>VM / machines sauvegardées</h2>" + (Add-Table $vmRows))
[void]$sb.Append("<h3>Périmètre déclaré dans les jobs (objets inclus/exclus)</h3>" + (Add-Table $scopeRows))
[void]$sb.Append("</body></html>")

$html = Join-Path $outDir 'Rapport.html'
[System.IO.File]::WriteAllText($html, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
#endregion

Write-Host "`nExport terminé : $outDir" -ForegroundColor Green
Get-ChildItem $outDir | Select-Object Name, @{n='Ko'; e={[math]::Round($_.Length/1KB,1)}} | Format-Table -AutoSize

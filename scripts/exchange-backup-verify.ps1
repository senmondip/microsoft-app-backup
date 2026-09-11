<#requires -Version 5.1

<#
.SYNOPSIS
    exchange-backup-verify — Exchange database backup verification.

.DESCRIPTION
    Confirms that an Exchange mailbox database backup actually completed and that
    transaction logs were truncated as a result.

    For each database in scope the script reports:
      * LastFullBackup / LastIncrementalBackup / LastDifferentialBackup timestamps
        and their age in hours (from Get-MailboxDatabase -Status).
      * Whether a backup is currently in progress (BackupInProgress).
      * Whether circular logging is enabled (if it is, log truncation is NOT
        evidence of a successful backup — VSS truncation semantics differ).
      * The log file count and total log bytes currently on disk in the database's
        LogFolderPath, plus the lowest and highest generation present.
      * The database copy status per server when the database is part of a DAG
        (Get-MailboxDatabaseCopyStatus), because in a DAG only the copy that was
        backed up truncates first and lagged copies legitimately hold logs.

    VERIFICATION LOGIC (why "log truncation" cannot be proven from a single run):
    Exchange does not expose "logs truncated at time T". The only durable evidence
    is (a) a recent LastFullBackup timestamp and (b) the oldest log generation on
    disk being newer than the checkpoint that existed before the backup. A single
    point-in-time run can therefore prove staleness but not truncation. To make the
    check actionable this script supports a state file (-StateFile): it records log
    counts/oldest-generation per database on each run and, on subsequent runs,
    compares against the previous observation. If LastFullBackup advanced since the
    previous run but the oldest log generation did not, that is flagged as
    LOGS_NOT_TRUNCATED — the classic "backup reports success, logs keep growing"
    failure. Without a state file the script still flags stale backups, backups in
    progress, and log volume over threshold.

.ASSUMPTIONS
    * Runs on a machine with the Exchange Management Shell / Exchange management
      tools installed (on-premises Exchange 2013/2016/2019), OR is given a
      -ConnectionUri to an Exchange server's PowerShell endpoint for implicit
      remoting. Exchange Online has no mailbox database cmdlets and is out of scope.
    * The account running the script holds at least View-Only Organization
      Management. Log-directory inspection additionally requires read access to the
      log path via UNC (admin share) unless -SkipLogScan is used.
    * Log paths returned by Exchange are local to the mailbox server; the script
      rewrites them to UNC (\\server\D$\path) to inspect them remotely. If admin
      shares are disabled, pass -SkipLogScan and rely on timestamps only.
    * "Recent enough" is site policy. Default is 26 hours, which tolerates a daily
      backup window plus drift. Override with -MaxBackupAgeHours.

.PARAMETER / USAGE
    All parameters have long-form names; nothing is positional.

    .\exchange-backup-verify.ps1 --help
    .\exchange-backup-verify.ps1 -Database 'DB01','DB02'
    .\exchange-backup-verify.ps1 -Server MBX01 -MaxBackupAgeHours 26
    .\exchange-backup-verify.ps1 -StateFile C:\ProgramData\ebv\state.json
    .\exchange-backup-verify.ps1 -Json | ConvertFrom-Json
    .\exchange-backup-verify.ps1 -ConnectionUri $env:EXCHANGE_URI -Credential (Get-Credential)

    Environment variable fallbacks (used only when the matching flag is absent):
      EXCHANGE_URI            -> -ConnectionUri
      EXCHANGE_USER           -> username for -Credential
      EXCHANGE_PASSWORD       -> password for -Credential (discouraged; prefer -Credential)
      EXCHANGE_BACKUP_MAX_AGE -> -MaxBackupAgeHours
      EXCHANGE_BACKUP_STATE   -> -StateFile

.OUTPUTS
    Human-readable table + summary by default; a single JSON document with -Json.

.EXIT CODES
    0  every database in scope passed
    1  at least one database failed (stale backup, logs not truncated, over threshold)
    2  at least one warning and no failures
    3  usage error / missing prerequisite / could not reach Exchange
#>

[CmdletBinding()]
param(
    # Restrict to specific databases. Accepts names or GUIDs. Default: all.
    [string[]]$Database,

    # Restrict to databases whose active copy is mounted on these servers.
    [string[]]$Server,

    # Age in hours beyond which the last full backup is considered stale.
    [ValidateRange(1, 8760)]
    [int]$MaxBackupAgeHours,

    # Warn when a database's log directory exceeds this many megabytes.
    [ValidateRange(1, [int]::MaxValue)]
    [int]$MaxLogSizeMB = 10240,

    # Warn when a database's log directory exceeds this many log files.
    [ValidateRange(1, [int]::MaxValue)]
    [int]$MaxLogCount = 5000,

    # Path to a JSON state file used for run-over-run truncation comparison.
    [string]$StateFile,

    # Skip filesystem inspection of log directories (no admin-share access).
    [switch]$SkipLogScan,

    # PowerShell endpoint for implicit remoting, e.g. http://mbx01.corp.example/PowerShell/
    [string]$ConnectionUri,

    # Credential for -ConnectionUri. Falls back to EXCHANGE_USER/EXCHANGE_PASSWORD.
    [System.Management.Automation.PSCredential]$Credential,

    # Kerberos is the safe default; Basic requires HTTPS and is only for hosted setups.
    [ValidateSet('Kerberos', 'Negotiate', 'Basic')]
    [string]$Authentication = 'Kerberos',

    # Emit a machine-readable report instead of the human table.
    [switch]$Json,

    # Show usage and exit. Mirrors --help for operators used to POSIX tools.
    [switch]$Help
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# --- POSIX-style flag support ------------------------------------------------
# PowerShell's parameter binder does not accept "--help"; it would be bound as a
# positional argument and, since this script has none, throw an opaque error.
# $args holds anything the binder could not place, so scan it for the long forms
# operators actually type.
foreach ($leftover in @($args)) {
    if ($leftover -is [string] -and $leftover -match '^--?(h|help|\?)$') { $Help = $true }
}

$script:ExitCode = 0

function Show-Usage {
    @'
exchange-backup-verify — Exchange database backup verification

USAGE
  exchange-backup-verify.ps1 [options]

OPTIONS
  -Database <name[,name]>     Limit to these databases (name or GUID). Default: all.
  -Server <name[,name]>       Limit to databases whose active copy is on these servers.
  -MaxBackupAgeHours <int>    Stale threshold for LastFullBackup. Default 26
                              (env EXCHANGE_BACKUP_MAX_AGE).
  -MaxLogSizeMB <int>         Warn above this log-directory size. Default 10240.
  -MaxLogCount <int>          Warn above this log-file count. Default 5000.
  -StateFile <path>           JSON state for run-over-run truncation comparison
                              (env EXCHANGE_BACKUP_STATE). Strongly recommended.
  -SkipLogScan                Do not touch log directories; timestamps only.
  -ConnectionUri <uri>        Exchange PowerShell endpoint for implicit remoting
                              (env EXCHANGE_URI). Omit to use local Exchange tools.
  -Credential <pscredential>  Credential for -ConnectionUri
                              (env EXCHANGE_USER / EXCHANGE_PASSWORD).
  -Authentication <method>    Kerberos (default) | Negotiate | Basic.
  -Json                       Emit the report as JSON on stdout.
  -Help, --help               This text.

EXIT CODES
  0 all pass   1 failure(s)   2 warning(s) only   3 usage/prerequisite error

EXAMPLES
  .\exchange-backup-verify.ps1 -StateFile C:\ProgramData\ebv\state.json
  .\exchange-backup-verify.ps1 -Database DB01 -MaxBackupAgeHours 26 -Json
  .\exchange-backup-verify.ps1 -ConnectionUri $env:EXCHANGE_URI -Credential (Get-Credential)
'@
}

if ($Help) { Show-Usage; exit 0 }

# --- Logging -----------------------------------------------------------------
# All diagnostics go to stderr so that -Json produces a clean stdout stream that
# can be piped straight into ConvertFrom-Json or jq.
function Write-Log {
    param(
        [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO',
        [Parameter(Mandatory)][string]$Message
    )
    $line = '[{0}] {1,-5} {2}' -f (Get-Date -Format 'yyyy-MM-ddTHH:mm:ssK'), $Level, $Message
    [Console]::Error.WriteLine($line)
}

function Fail-Prerequisite {
    param([Parameter(Mandatory)][string]$Message)
    Write-Log -Level ERROR -Message $Message
    exit 3
}

# --- Resolve settings from flags, then environment, then defaults -------------
if (-not $PSBoundParameters.ContainsKey('MaxBackupAgeHours')) {
    $envAge = $env:EXCHANGE_BACKUP_MAX_AGE
    if ($envAge) {
        $parsed = 0
        if ([int]::TryParse($envAge, [ref]$parsed) -and $parsed -ge 1) {
            $MaxBackupAgeHours = $parsed
        }
        else {
            Fail-Prerequisite "EXCHANGE_BACKUP_MAX_AGE is set to '$envAge', which is not a positive integer."
        }
    }
    else {
        $MaxBackupAgeHours = 26
    }
}

if (-not $StateFile -and $env:EXCHANGE_BACKUP_STATE) { $StateFile = $env:EXCHANGE_BACKUP_STATE }
if (-not $ConnectionUri -and $env:EXCHANGE_URI) { $ConnectionUri = $env:EXCHANGE_URI }

if (-not $Credential -and $env:EXCHANGE_USER) {
    if (-not $env:EXCHANGE_PASSWORD) {
        Fail-Prerequisite 'EXCHANGE_USER is set but EXCHANGE_PASSWORD is not. Set both, or pass -Credential.'
    }
    $secure = ConvertTo-SecureString -String $env:EXCHANGE_PASSWORD -AsPlainText -Force
    $Credential = New-Object System.Management.Automation.PSCredential($env:EXCHANGE_USER, $secure)
}

if ($Credential -and -not $ConnectionUri) {
    Fail-Prerequisite 'A credential was supplied but no -ConnectionUri. Credentials only apply to remote sessions.'
}

if ($ConnectionUri) {
    $uriObj = $null
    if (-not [Uri]::TryCreate($ConnectionUri, [UriKind]::Absolute, [ref]$uriObj)) {
        Fail-Prerequisite "-ConnectionUri '$ConnectionUri' is not a valid absolute URI."
    }
    # Basic auth sends the password reversibly encoded; refuse it over cleartext.
    if ($Authentication -eq 'Basic' -and $uriObj.Scheme -ne 'https') {
        Fail-Prerequisite 'Basic authentication requires an https:// -ConnectionUri.'
    }
}

# --- Establish access to the Exchange cmdlets --------------------------------
$script:RemoteSession = $null

function Connect-ExchangeCmdlet {
    <#
      Two supported paths:
        1. -ConnectionUri  -> New-PSSession + Import-PSSession (implicit remoting).
        2. no URI          -> local Exchange management tools, either already
                              loaded (EMS) or importable via the snap-in.
      Either way, success is defined as Get-MailboxDatabase being callable.
    #>
    if ($ConnectionUri) {
        Write-Log "Connecting to Exchange endpoint $ConnectionUri ($Authentication)."
        $sessionArgs = @{
            ConfigurationName = 'Microsoft.Exchange'
            ConnectionUri     = $ConnectionUri
            Authentication    = $Authentication
            ErrorAction       = 'Stop'
        }
        if ($Credential) { $sessionArgs['Credential'] = $Credential }
        try {
            $script:RemoteSession = New-PSSession @sessionArgs
        }
        catch {
            Fail-Prerequisite "Could not open a remote session to '$ConnectionUri': $($_.Exception.Message)"
        }
        try {
            # -DisableNameChecking suppresses the unapproved-verb noise Exchange emits.
            $module = Import-PSSession -Session $script:RemoteSession -DisableNameChecking `
                -CommandName 'Get-MailboxDatabase', 'Get-MailboxDatabaseCopyStatus', 'Get-ExchangeServer' `
                -AllowClobber -ErrorAction Stop
            Import-Module $module -Global -DisableNameChecking -ErrorAction Stop | Out-Null
        }
        catch {
            Fail-Prerequisite "Connected, but could not import Exchange cmdlets: $($_.Exception.Message)"
        }
        return
    }

    if (Get-Command -Name Get-MailboxDatabase -ErrorAction SilentlyContinue) {
        Write-Log 'Using Exchange cmdlets already present in this session.'
        return
    }

    # The snap-in only exists on machines with the on-premises management tools.
    # Add-PSSnapin is Windows PowerShell 5.1 only — PowerShell 7 cannot load it.
    if ($PSVersionTable.PSEdition -eq 'Core') {
        Fail-Prerequisite 'Exchange cmdlets are unavailable and the Exchange snap-in cannot load under PowerShell 7. Run under Windows PowerShell 5.1, or pass -ConnectionUri for implicit remoting.'
    }

    $snapin = Get-PSSnapin -Registered -Name 'Microsoft.Exchange.Management.PowerShell.SnapIn' -ErrorAction SilentlyContinue
    if (-not $snapin) {
        Fail-Prerequisite 'Exchange management tools not found on this host (snap-in Microsoft.Exchange.Management.PowerShell.SnapIn is not registered). Run from the Exchange Management Shell or pass -ConnectionUri.'
    }
    try {
        Add-PSSnapin -Name 'Microsoft.Exchange.Management.PowerShell.SnapIn' -ErrorAction Stop
        Write-Log 'Loaded the Exchange management snap-in.'
    }
    catch {
        Fail-Prerequisite "Failed to load the Exchange snap-in: $($_.Exception.Message)"
    }

    if (-not (Get-Command -Name Get-MailboxDatabase -ErrorAction SilentlyContinue)) {
        Fail-Prerequisite 'Exchange snap-in loaded but Get-MailboxDatabase is still unavailable. Check the account has an Exchange RBAC role assignment.'
    }
}

function Disconnect-ExchangeCmdlet {
    if ($script:RemoteSession) {
        Remove-PSSession -Session $script:RemoteSession -ErrorAction SilentlyContinue
        $script:RemoteSession = $null
    }
}

# --- Helpers -----------------------------------------------------------------

function Get-PropertyOrNull {
    <#
      Exchange objects vary by version and by whether -Status was honoured; under
      Set-StrictMode a missing property is a terminating error. Everything read
      off an Exchange object goes through here so a schema difference degrades to
      "unknown" instead of aborting the run.
    #>
    param(
        [Parameter(Mandatory)][AllowNull()]$InputObject,
        [Parameter(Mandatory)][string]$Name
    )
    if ($null -eq $InputObject) { return $null }
    $prop = $InputObject.PSObject.Properties[$Name]
    if (-not $prop) { return $null }
    try { return $prop.Value } catch { return $null }
}

function ConvertTo-NullableDateTime {
    # Exchange returns backup timestamps as DateTime, as $null, or occasionally as
    # a string on older builds under remoting. Normalise all three.
    param([AllowNull()]$Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [datetime]) { return $Value }
    $parsed = [datetime]::MinValue
    if ([datetime]::TryParse([string]$Value, [ref]$parsed)) { return $parsed }
    return $null
}

function ConvertTo-AdminSharePath {
    <#
      Exchange reports log paths as they exist on the mailbox server
      (e.g. "D:\Logs\DB01"). When we are not running on that server we need a UNC
      path. Returns $null when the path cannot be rewritten (already UNC is passed
      through; anything non-drive-rooted is rejected rather than guessed at).
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$ComputerName
    )
    if ($Path.StartsWith('\\')) { return $Path }
    if ($Path -match '^([A-Za-z]):\\(.*)$') {
        return '\\{0}\{1}$\{2}' -f $ComputerName, $Matches[1], $Matches[2]
    }
    return $null
}

function Get-LogFolderFacts {
    <#
      Inspects a database's log directory. Returns a hashtable with Count, Bytes,
      OldestGeneration, NewestGeneration and Error.

      Generation numbers are the hex digits in the log filename. Exchange 2013+
      uses an 8-hex-digit generation with a per-database prefix (E00xxxxxxxx.log);
      the current log is E00.log with no generation and is deliberately excluded,
      since it is never truncated and would distort the oldest-generation
      comparison that drives the truncation verdict.
    #>
    param(
        [Parameter(Mandatory)][AllowNull()][string]$LogFolderPath,
        [Parameter(Mandatory)][AllowNull()][string]$ComputerName
    )

    $facts = @{
        Path             = $LogFolderPath
        ScannedPath      = $null
        Count            = $null
        Bytes            = $null
        OldestGeneration = $null
        NewestGeneration = $null
        Error            = $null
    }

    if ([string]::IsNullOrWhiteSpace($LogFolderPath)) {
        $facts.Error = 'Exchange did not report a LogFolderPath for this database.'
        return $facts
    }
    if ([string]::IsNullOrWhiteSpace($ComputerName)) {
        $facts.Error = 'No server is hosting the active copy; cannot locate the log folder.'
        return $facts
    }

    $scanPath = $LogFolderPath
    $isLocal = $ComputerName -eq $env:COMPUTERNAME -or
               $ComputerName -like "$env:COMPUTERNAME.*"
    if (-not $isLocal) {
        $scanPath = ConvertTo-AdminSharePath -Path $LogFolderPath -ComputerName $ComputerName
        if (-not $scanPath) {
            $facts.Error = "Cannot build a UNC path for '$LogFolderPath' on $ComputerName."
            return $facts
        }
    }
    $facts.ScannedPath = $scanPath

    if (-not (Test-Path -LiteralPath $scanPath -PathType Container -ErrorAction SilentlyContinue)) {
        $facts.Error = "Log folder '$scanPath' is not reachable (path missing, or admin share/permissions denied)."
        return $facts
    }

    try {
        $logs = @(Get-ChildItem -LiteralPath $scanPath -Filter '*.log' -File -ErrorAction Stop)
    }
    catch {
        $facts.Error = "Could not enumerate '$scanPath': $($_.Exception.Message)"
        return $facts
    }

    $facts.Count = $logs.Count
    $facts.Bytes = ($logs | Measure-Object -Property Length -Sum).Sum
    if ($null -eq $facts.Bytes) { $facts.Bytes = 0 }

    $generations = foreach ($log in $logs) {
        # E0000001A2B.log -> 1A2B... ; also tolerates the older 5-digit form.
        if ($log.BaseName -match '^[A-Za-z]\d{2}([0-9A-Fa-f]{5,})$') {
            [Convert]::ToInt64($Matches[1], 16)
        }
    }
    $generations = @($generations)
    if ($generations.Count -gt 0) {
        $measured = $generations | Measure-Object -Minimum -Maximum
        $facts.OldestGeneration = [int64]$measured.Minimum
        $facts.NewestGeneration = [int64]$measured.Maximum
    }

    return $facts
}

function Import-StateFile {
    param([AllowNull()][string]$Path)
    if (-not $Path) { return @{} }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        Write-Log "No previous state at '$Path'; this run establishes the baseline."
        return @{}
    }
    try {
        $raw = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop
        if ([string]::IsNullOrWhiteSpace($raw)) { return @{} }
        $obj = $raw | ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        # A corrupt state file must not fail the check — it only costs us the
        # run-over-run comparison for this invocation.
        Write-Log -Level WARN -Message "State file '$Path' is unreadable ($($_.Exception.Message)); ignoring it."
        return @{}
    }
    $map = @{}
    foreach ($prop in $obj.PSObject.Properties) { $map[$prop.Name] = $prop.Value }
    return $map
}

function Export-StateFile {
    param(
        [AllowNull()][string]$Path,
        [Parameter(Mandatory)][hashtable]$State
    )
    if (-not $Path) { return }
    try {
        $dir = Split-Path -Parent $Path
        if ($dir -and -not (Test-Path -LiteralPath $dir -PathType Container)) {
            New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop | Out-Null
        }
        # Write to a temp file then move, so an interrupted run cannot leave a
        # half-written state file that poisons the next comparison.
        $tmp = "$Path.tmp"
        $State | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $tmp -Encoding UTF8 -ErrorAction Stop
        Move-Item -LiteralPath $tmp -Destination $Path -Force -ErrorAction Stop
    }
    catch {
        Write-Log -Level WARN -Message "Could not write state file '$Path': $($_.Exception.Message)"
    }
}

function Format-Bytes {
    param([AllowNull()]$Bytes)
    if ($null -eq $Bytes) { return 'n/a' }
    $units = 'B', 'KB', 'MB', 'GB', 'TB'
    $value = [double]$Bytes
    $i = 0
    while ($value -ge 1024 -and $i -lt ($units.Count - 1)) { $value /= 1024; $i++ }
    return '{0:N1} {1}' -f $value, $units[$i]
}

# --- Main --------------------------------------------------------------------

try {
    Connect-ExchangeCmdlet

    Write-Log 'Retrieving mailbox databases with backup status.'
    try {
        # -Status is what populates LastFullBackup / BackupInProgress / Mounted.
        # It is a per-database RPC to the active server and is slow on large orgs,
        # which is why -Database/-Server scoping exists.
        if ($Database) {
            $databases = @(
                foreach ($name in $Database) {
                    try {
                        Get-MailboxDatabase -Identity $name -Status -ErrorAction Stop
                    }
                    catch {
                        Write-Log -Level ERROR -Message "Database '$name' could not be read: $($_.Exception.Message)"
                        $script:ExitCode = 1
                    }
                }
            )
        }
        else {
            $databases = @(Get-MailboxDatabase -Status -ErrorAction Stop)
        }
    }
    catch {
        Fail-Prerequisite "Get-MailboxDatabase failed: $($_.Exception.Message)"
    }

    if ($Server) {
        $databases = @($databases | Where-Object {
            $owner = Get-PropertyOrNull -InputObject $_ -Name 'Server'
            $ownerName = if ($owner) { ($owner.ToString() -split '\\')[-1] } else { '' }
            # Match short name or FQDN, case-insensitively.
            $Server | Where-Object { $ownerName -eq $_ -or $ownerName -like "$_.*" }
        })
    }

    if ($databases.Count -eq 0) {
        Write-Log -Level ERROR -Message 'No mailbox databases matched the given scope.'
        exit 3
    }

    Write-Log "Evaluating $($databases.Count) database(s); stale threshold ${MaxBackupAgeHours}h."

    $previousState = Import-StateFile -Path $StateFile
    $newState = @{}
    $now = Get-Date
    $results = New-Object System.Collections.Generic.List[object]

    foreach ($db in $databases) {
        $dbName = [string](Get-PropertyOrNull -InputObject $db -Name 'Name')
        $dbGuid = [string](Get-PropertyOrNull -InputObject $db -Name 'Guid')
        if (-not $dbName) { $dbName = $dbGuid }
        # GUID is the stable state key: databases can be renamed.
        $stateKey = if ($dbGuid) { $dbGuid } else { $dbName }

        $problems = New-Object System.Collections.Generic.List[string]
        $notes = New-Object System.Collections.Generic.List[string]

        $serverRaw = Get-PropertyOrNull -InputObject $db -Name 'Server'
        $serverName = if ($serverRaw) { ($serverRaw.ToString() -split '\\')[-1] } else { $null }

        $lastFull = ConvertTo-NullableDateTime (Get-PropertyOrNull -InputObject $db -Name 'LastFullBackup')
        $lastIncr = ConvertTo-NullableDateTime (Get-PropertyOrNull -InputObject $db -Name 'LastIncrementalBackup')
        $lastDiff = ConvertTo-NullableDateTime (Get-PropertyOrNull -InputObject $db -Name 'LastDifferentialBackup')
        $lastCopy = ConvertTo-NullableDateTime (Get-PropertyOrNull -InputObject $db -Name 'LastCopyBackup')

        $backupInProgress = Get-PropertyOrNull -InputObject $db -Name 'BackupInProgress'
        $circular = Get-PropertyOrNull -InputObject $db -Name 'CircularLoggingEnabled'
        $mounted = Get-PropertyOrNull -InputObject $db -Name 'Mounted'
        $recovery = Get-PropertyOrNull -InputObject $db -Name 'Recovery'
        $logPath = [string](Get-PropertyOrNull -InputObject $db -Name 'LogFolderPath')
        $logPrefix = [string](Get-PropertyOrNull -InputObject $db -Name 'LogFilePrefix')

        # Recovery databases are never backed up by design — report, do not fail.
        $isRecovery = ($recovery -eq $true)

        $ageHours = $null
        if ($lastFull) {
            $ageHours = [math]::Round(($now - $lastFull).TotalHours, 1)
        }

        # --- Verdict inputs ---------------------------------------------------
        if ($isRecovery) {
            $notes.Add('Recovery database; backup checks do not apply.')
        }
        elseif ($null -eq $lastFull) {
            # Exchange reports $null both for "never backed up" and for a database
            # that is dismounted (the value lives in the mounted store). Distinguish.
            if ($mounted -eq $false) {
                $problems.Add('NO_BACKUP_DATA: database is dismounted, so backup timestamps are unavailable.')
            }
            else {
                $problems.Add('NEVER_BACKED_UP: Exchange reports no full backup for this database.')
            }
        }
        elseif ($ageHours -gt $MaxBackupAgeHours) {
            $problems.Add("STALE_BACKUP: last full backup was ${ageHours}h ago (threshold ${MaxBackupAgeHours}h).")
        }

        if ($mounted -eq $false -and -not $isRecovery) {
            $notes.Add('Database is dismounted.')
        }
        if ($backupInProgress -eq $true) {
            # A backup in flight explains an unchanged log set; do not call that a
            # truncation failure on this run.
            $notes.Add('A backup is currently in progress; truncation comparison deferred.')
        }
        if ($circular -eq $true) {
            $notes.Add('Circular logging is ENABLED: the store recycles logs itself, so log counts are not evidence of backup-driven truncation.')
        }

        # --- Log folder facts -------------------------------------------------
        $logFacts = $null
        if ($SkipLogScan) {
            $notes.Add('Log scan skipped (-SkipLogScan).')
        }
        elseif ($isRecovery) {
            $notes.Add('Log scan skipped for recovery database.')
        }
        else {
            $logFacts = Get-LogFolderFacts -LogFolderPath $logPath -ComputerName $serverName
            if ($logFacts.Error) {
                # Inability to read logs is a warning, not a failure: the backup
                # timestamp check above still stands on its own.
                $notes.Add("Log scan unavailable: $($logFacts.Error)")
            }
            else {
                if ($logFacts.Count -gt $MaxLogCount) {
                    $problems.Add("LOG_COUNT_HIGH: $($logFacts.Count) log files present (threshold $MaxLogCount).")
                }
                $logMB = [math]::Round($logFacts.Bytes / 1MB, 1)
                if ($logMB -gt $MaxLogSizeMB) {
                    $problems.Add("LOG_SIZE_HIGH: $logMB MB of logs present (threshold $MaxLogSizeMB MB).")
                }
            }
        }

        # --- Run-over-run truncation comparison -------------------------------
        # The core check: if a new full backup landed since the last run but the
        # oldest log generation on disk is unchanged, truncation did not happen.
        $truncationVerdict = 'UNKNOWN'
        $prev = if ($previousState.ContainsKey($stateKey)) { $previousState[$stateKey] } else { $null }

        if (-not $StateFile) {
            $truncationVerdict = 'NOT_CHECKED'
            $notes.Add('No -StateFile: truncation can only be verified across runs.')
        }
        elseif ($isRecovery -or $circular -eq $true) {
            $truncationVerdict = 'NOT_APPLICABLE'
        }
        elseif ($null -eq $prev) {
            $truncationVerdict = 'BASELINE'
            $notes.Add('No prior observation for this database; baseline recorded.')
        }
        elseif ($null -eq $logFacts -or $logFacts.Error -or $null -eq $logFacts.OldestGeneration) {
            $truncationVerdict = 'UNKNOWN'
        }
        else {
            $prevFull = ConvertTo-NullableDateTime (Get-PropertyOrNull -InputObject $prev -Name 'LastFullBackup')
            $prevOldest = Get-PropertyOrNull -InputObject $prev -Name 'OldestGeneration'

            if ($null -eq $prevFull -or $null -eq $prevOldest) {
                $truncationVerdict = 'UNKNOWN'
            }
            elseif ($null -eq $lastFull -or $lastFull -le $prevFull) {
                # No new backup since the previous run; nothing to conclude about
                # truncation. Staleness is already handled above.
                $truncationVerdict = 'NO_NEW_BACKUP'
            }
            elseif ([int64]$logFacts.OldestGeneration -gt [int64]$prevOldest) {
                $truncationVerdict = 'TRUNCATED'
            }
            elseif ($backupInProgress -eq $true) {
                $truncationVerdict = 'DEFERRED'
            }
            else {
                $truncationVerdict = 'LOGS_NOT_TRUNCATED'
                $problems.Add(
                    ('LOGS_NOT_TRUNCATED: a full backup completed at {0} but the oldest log generation is still 0x{1:X} (unchanged since the previous run). The backup application is likely not issuing the VSS "backup complete" acknowledgement.' -f
                        $lastFull.ToString('s'), [int64]$logFacts.OldestGeneration)
                )
            }
        }

        # --- DAG copy status --------------------------------------------------
        # Reported for context: a lagged or failed copy holds logs for legitimate
        # reasons, and operators need to see that before chasing a truncation bug.
        $copies = @()
        if (Get-Command -Name Get-MailboxDatabaseCopyStatus -ErrorAction SilentlyContinue) {
            try {
                $copyStatus = @(Get-MailboxDatabaseCopyStatus -Identity "$dbName\*" -ErrorAction Stop)
                foreach ($c in $copyStatus) {
                    $copies += [pscustomobject]@{
                        Name             = [string](Get-PropertyOrNull -InputObject $c -Name 'Name')
                        Status           = [string](Get-PropertyOrNull -InputObject $c -Name 'Status')
                        CopyQueueLength  = Get-PropertyOrNull -InputObject $c -Name 'CopyQueueLength'
                        ReplayQueueLength = Get-PropertyOrNull -InputObject $c -Name 'ReplayQueueLength'
                        ContentIndexState = [string](Get-PropertyOrNull -InputObject $c -Name 'ContentIndexState')
                    }
                }
                foreach ($c in $copies) {
                    if ($c.Status -and $c.Status -notin @('Mounted', 'Healthy', 'DisconnectedAndHealthy')) {
                        $notes.Add("Copy $($c.Name) is in state '$($c.Status)'; unhealthy copies can hold logs from truncating.")
                    }
                }
            }
            catch {
                # Standalone (non-DAG) servers throw here; that is normal.
                $notes.Add("Copy status unavailable: $($_.Exception.Message)")
            }
        }

        # --- Record state for the next run ------------------------------------
        $newState[$stateKey] = [ordered]@{
            Name             = $dbName
            ObservedAt       = $now.ToString('o')
            LastFullBackup   = if ($lastFull) { $lastFull.ToString('o') } else { $null }
            OldestGeneration = if ($logFacts -and $null -ne $logFacts.OldestGeneration) { [int64]$logFacts.OldestGeneration } else { $null }
            NewestGeneration = if ($logFacts -and $null -ne $logFacts.NewestGeneration) { [int64]$logFacts.NewestGeneration } else { $null }
            LogCount         = if ($logFacts) { $logFacts.Count } else { $null }
            LogBytes         = if ($logFacts) { $logFacts.Bytes } else { $null }
        }

        $status = if ($problems.Count -gt 0) { 'FAIL' }
                  elseif ($notes.Count -gt 0) { 'WARN' }
                  else { 'PASS' }

        $results.Add([pscustomobject]@{
            Database              = $dbName
            Guid                  = $dbGuid
            Server                = $serverName
            Status                = $status
            Mounted               = $mounted
            RecoveryDatabase      = $isRecovery
            CircularLogging       = $circular
            BackupInProgress      = $backupInProgress
            LastFullBackup        = if ($lastFull) { $lastFull.ToString('o') } else { $null }
            LastIncrementalBackup = if ($lastIncr) { $lastIncr.ToString('o') } else { $null }
            LastDifferentialBackup= if ($lastDiff) { $lastDiff.ToString('o') } else { $null }
            LastCopyBackup        = if ($lastCopy) { $lastCopy.ToString('o') } else { $null }
            BackupAgeHours        = $ageHours
            MaxBackupAgeHours     = $MaxBackupAgeHours
            TruncationVerdict     = $truncationVerdict
            LogFolderPath         = $logPath
            LogFilePrefix         = $logPrefix
            LogFileCount          = if ($logFacts) { $logFacts.Count } else { $null }
            LogBytes              = if ($logFacts) { $logFacts.Bytes } else { $null }
            OldestLogGeneration   = if ($logFacts -and $null -ne $logFacts.OldestGeneration) { '0x{0:X}' -f [int64]$logFacts.OldestGeneration } else { $null }
            NewestLogGeneration   = if ($logFacts -and $null -ne $logFacts.NewestGeneration) { '0x{0:X}' -f [int64]$logFacts.NewestGeneration } else { $null }
            Copies                = $copies
            Problems              = @($problems)
            Notes                 = @($notes)
        })
    }

    Export-StateFile -Path $StateFile -State $newState

    $failCount = @($results | Where-Object { $_.Status -eq 'FAIL' }).Count
    $warnCount = @($results | Where-Object { $_.Status -eq 'WARN' }).Count
    $passCount = @($results | Where-Object { $_.Status -eq 'PASS' }).Count

    if ($failCount -gt 0) { $script:ExitCode = 1 }
    elseif ($warnCount -gt 0 -and $script:ExitCode -eq 0) { $script:ExitCode = 2 }

    if ($Json) {
        [pscustomobject]@{
            schema            = 'exchange-backup-verify/v1'
            generatedAt       = $now.ToString('o')
            generatedBy       = '{0}\{1}' -f $env:USERDOMAIN, $env:USERNAME
            host              = $env:COMPUTERNAME
            connectionUri     = $ConnectionUri
            maxBackupAgeHours = $MaxBackupAgeHours
            maxLogSizeMB      = $MaxLogSizeMB
            maxLogCount       = $MaxLogCount
            stateFileUsed     = [bool]$StateFile
            logScanPerformed  = -not [bool]$SkipLogScan
            summary           = [pscustomobject]@{
                total = $results.Count
                pass  = $passCount
                warn  = $warnCount
                fail  = $failCount
            }
            databases         = @($results)
            exitCode          = $script:ExitCode
        } | ConvertTo-Json -Depth 8
    }
    else {
        Write-Output ''
        Write-Output 'Exchange database backup verification'
        Write-Output ('Run {0} on {1}   stale threshold {2}h' -f $now.ToString('yyyy-MM-dd HH:mm:ss'), $env:COMPUTERNAME, $MaxBackupAgeHours)
        Write-Output ('-' * 100)

        $table = $results | ForEach-Object {
            [pscustomobject]@{
                Status     = $_.Status
                Database   = $_.Database
                Server     = $_.Server
                LastFull   = if ($_.LastFullBackup) { ([datetime]$_.LastFullBackup).ToString('yyyy-MM-dd HH:mm') } else { 'never' }
                AgeHrs     = if ($null -ne $_.BackupAgeHours) { $_.BackupAgeHours } else { '-' }
                Logs       = if ($null -ne $_.LogFileCount) { $_.LogFileCount } else { '-' }
                LogSize    = Format-Bytes $_.LogBytes
                Circular   = if ($_.CircularLogging -eq $true) { 'yes' } else { 'no' }
                Truncation = $_.TruncationVerdict
            }
        }
        $table | Format-Table -AutoSize | Out-String -Width 200 | Write-Output

        foreach ($r in $results | Where-Object { $_.Problems.Count -gt 0 -or $_.Notes.Count -gt 0 }) {
            Write-Output ('{0}  [{1}]' -f $r.Database, $r.Status)
            foreach ($p in $r.Problems) { Write-Output "    FAIL  $p" }
            foreach ($n in $r.Notes) { Write-Output "    note  $n" }
            Write-Output ''
        }

        Write-Output ('-' * 100)
        Write-Output ('Summary: {0} pass, {1} warn, {2} fail, of {3} database(s).' -f $passCount, $warnCount, $failCount, $results.Count)

        if ($failCount -gt 0) {
            Write-Output ''
            Write-Output 'Next steps for failures:'
            Write-Output '  STALE_BACKUP / NEVER_BACKED_UP  - check the backup job history and the Exchange VSS writer'
            Write-Output '                                    state on the active server: vssadmin list writers.'
            Write-Output '  LOGS_NOT_TRUNCATED              - the backup product completed but did not acknowledge'
            Write-Output '                                    the backup to Exchange. Check Application log for ESE'
            Write-Object -ErrorAction SilentlyContinue 2>$null
            Write-Output '                                    events 224/225 (truncation) and 2046 (VSS failure).'
            Write-Output '  LOG_COUNT_HIGH / LOG_SIZE_HIGH  - confirm free space on the log volume before the next'
            Write-Output '                                    backup window; a full log volume dismounts the database.'
            Write-Output '  Unhealthy DAG copy              - a failed or suspended copy blocks truncation across the'
            Write-Output '                                    DAG; resolve the copy first, then re-run a full backup.'
        }
        if (-not $StateFile) {
            Write-Output ''
            Write-Output 'Tip: pass -StateFile <path> (or set EXCHANGE_BACKUP_STATE) so the next run can prove'
            Write-Output '     whether log truncation actually occurred after the most recent full backup.'
        }
    }
}
catch {
    Write-Log -Level ERROR -Message "Unhandled error: $($_.Exception.Message)"
    Write-Log -Level ERROR -Message ($_.ScriptStackTrace)
    $script:ExitCode = 3
}
finally {
    Disconnect-ExchangeCmdlet
}

exit $script:ExitCode

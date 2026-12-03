<#
.SYNOPSIS
    Puente de ejecucion entre Compucad Assessment 365 y el modulo Monkey365.
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$ConfigJsonPath,

    [Parameter(Mandatory = $true)]
    [string]$MonkeyModulePath,

    [Parameter(Mandatory = $true)]
    [string]$OutputDir
)

$ErrorActionPreference = 'Continue'
$VerbosePreference = 'SilentlyContinue'
$InformationPreference = 'Continue'

function Add-AuthParameters {
    param(
        [hashtable]$TargetParams,
        [object]$Cfg,
        [bool]$IsFollowUpPhase = $false
    )
    if ($Cfg.tenantId) {
        $TargetParams['TenantId'] = [string]$Cfg.tenantId.Trim()
    }

    switch ($Cfg.authMode) {
        'interactive' {
            $TargetParams['PromptBehavior'] = if ($Cfg.promptBehavior) { [string]$Cfg.promptBehavior } else { 'SelectAccount' }
            if ($Cfg.userPrincipalName) {
                $TargetParams['UserPrincipalName'] = [string]$Cfg.userPrincipalName.Trim()
            }
        }
        'devicecode' {
            $TargetParams['DeviceCode'] = $true
            $TargetParams['PromptBehavior'] = 'SelectAccount'
        }
        'clientsecret' {
            $spAppId = if ($Cfg.appClientId) { [string]$Cfg.appClientId } else { [string]$Cfg.clientId }
            $TargetParams['ClientId'] = $spAppId.Trim()
            $TargetParams['ClientSecret'] = ConvertTo-SecureString -String ([string]$Cfg.clientSecret) -AsPlainText -Force
        }
        'certificate' {
            $spAppId = if ($Cfg.appClientId) { [string]$Cfg.appClientId } else { [string]$Cfg.clientId }
            $TargetParams['ClientId'] = $spAppId.Trim()
            $TargetParams['Certificate'] = [string]$Cfg.certificatePath.Trim()
            if ($Cfg.certificatePassword) {
                $TargetParams['CertFilePassword'] = ConvertTo-SecureString -String ([string]$Cfg.certificatePassword) -AsPlainText -Force
            }
        }
    }
}

function Invoke-MonkeyPhase {
    param(
        [string]$PhaseLabel,
        [hashtable]$PhaseParams
    )
    $safeKeys = ($PhaseParams.Keys | Where-Object { $_ -notin @('ClientSecret', 'CertFilePassword') }) -join ', '
    Write-Output "[STUDIO] >>> Iniciando $PhaseLabel ($safeKeys)"

    try {
        Invoke-Monkey365 @PhaseParams *>&1 | ForEach-Object {
            if ($_ -is [System.Management.Automation.ErrorRecord]) {
                Write-Output ("[ERROR] " + $_.Exception.Message)
            } elseif ($_ -is [System.Management.Automation.WarningRecord]) {
                Write-Output ("[WARN] " + $_.Message)
            } elseif ($_ -is [System.Management.Automation.InformationRecord]) {
                Write-Output ("[INFO] " + $_.MessageData)
            } elseif ($_ -is [System.Management.Automation.VerboseRecord]) {
                Write-Output ("[VERBOSE] " + $_.Message)
            } else {
                Write-Output ($_.ToString())
            }
        }
    } catch {
        Write-Output ("[WARN] La fase '$PhaseLabel' reporto una excepcion y se continuara con el resto: " + $_.Exception.Message)
    }
}

try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    Write-Output "[STUDIO] Cargando configuracion del assessment..."
    $cfg = Get-Content -LiteralPath $ConfigJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json

    # Desbloquear automaticamente DLLs y scripts si se descargo como .ZIP desde internet
    $monkeyEngineFolder = Split-Path -Parent (Split-Path -Parent $MonkeyModulePath)
    Get-ChildItem -Path $monkeyEngineFolder -Recurse -File -Include *.dll,*.ps1,*.psm1,*.psd1,*.cs -ErrorAction SilentlyContinue |
        Unblock-File -ErrorAction SilentlyContinue

    Write-Output "[STUDIO] Importando motor desde: $MonkeyModulePath"
    Import-Module -Name $MonkeyModulePath -Force -Verbose:$false -ErrorAction Stop
    $VerbosePreference = 'Continue'

    if (-not (Test-Path -LiteralPath $OutputDir)) {
        New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
    }

    $monkeyRoot = Split-Path -Parent $MonkeyModulePath
    $rulesetsDir = Join-Path $monkeyRoot 'rules\rulesets'

    $exports = @('JSON')
    if ($cfg.exportFormats) {
        foreach ($fmt in $cfg.exportFormats) {
            if ($fmt -and ($exports -notcontains $fmt.ToUpper())) {
                $exports += $fmt.ToUpper()
            }
        }
    }

    $baseCommon = @{
        OutDir            = $OutputDir
        Threads           = if ($cfg.threads) { [int]$cfg.threads } else { 2 }
        ExportTo          = $exports
        InformationAction = 'Continue'
        Verbose           = $true
    }
    if ($cfg.environment) { $baseCommon['Environment'] = [string]$cfg.environment }
    if ($cfg.saveProject) { $baseCommon['SaveProject'] = $true }
    if ($cfg.compress)    { $baseCommon['Compress'] = $true }
    if ($cfg.writeLog)    { $baseCommon['WriteLog'] = $true }
    if ($cfg.auditorName) { $baseCommon['AuditorName'] = [string]$cfg.auditorName }

    if ($cfg.instance -eq 'FullStack') {
        Write-Output "[STUDIO] Modo Integral seleccionado: se ejecutaran Entra ID + Microsoft 365 + Azure con todas sus reglas."

        # Fase 1: Entra ID (monkey_entra_0.1.json)
        $pEntra = @{} + $baseCommon
        $pEntra['IncludeEntraID'] = $true
        $entraRuleset = Join-Path $rulesetsDir 'monkey_entra_0.1.json'
        if (Test-Path -LiteralPath $entraRuleset) { $pEntra['RuleSet'] = $entraRuleset }
        Add-AuthParameters -TargetParams $pEntra -Cfg $cfg -IsFollowUpPhase $false
        Invoke-MonkeyPhase -PhaseLabel "Fase 1/3: Microsoft Entra ID" -PhaseParams $pEntra

        # Fase 2: Microsoft 365 + Entra ID (cis_m365_7.0.0.json)
        $pM365 = @{} + $baseCommon
        $pM365['Instance'] = 'Microsoft365'
        $pM365['IncludeEntraID'] = $true
        if ($cfg.m365CollectGroups -and $cfg.m365CollectGroups.Count -gt 0) {
            $pM365['Collect'] = [string[]]@($cfg.m365CollectGroups)
        }
        if ($cfg.spoSites) {
            $sites = @($cfg.spoSites -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            if ($sites.Count -gt 0) { $pM365['SpoSites'] = [string[]]$sites }
        }
        $m365Ruleset = Join-Path $rulesetsDir 'cis_m365_7.0.0.json'
        if (Test-Path -LiteralPath $m365Ruleset) { $pM365['RuleSet'] = $m365Ruleset }
        Add-AuthParameters -TargetParams $pM365 -Cfg $cfg -IsFollowUpPhase $true
        Invoke-MonkeyPhase -PhaseLabel "Fase 2/3: Microsoft 365 (CIS v7.0)" -PhaseParams $pM365

        # Fase 3: Microsoft Azure (cis_azure_6.0.json)
        $pAz = @{} + $baseCommon
        $pAz['Instance'] = 'Azure'
        $pAz['IncludeEntraID'] = $true
        if ($cfg.azureCollectGroups -and $cfg.azureCollectGroups.Count -gt 0) {
            $pAz['Collect'] = [string[]]@($cfg.azureCollectGroups)
        } else {
            $pAz['Collect'] = @('All')
        }
        if ($cfg.allSubscriptions) {
            $pAz['AllSubscriptions'] = $true
        } elseif ($cfg.subscriptions) {
            $subs = @($cfg.subscriptions -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            if ($subs.Count -gt 0) { $pAz['Subscriptions'] = ($subs -join ',') }
        }
        if ($cfg.resourceGroups) {
            $rgs = @($cfg.resourceGroups -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            if ($rgs.Count -gt 0) { $pAz['ResourceGroups'] = [string[]]$rgs }
        }
        $azRuleset = Join-Path $rulesetsDir 'cis_azure_6.0.json'
        if (Test-Path -LiteralPath $azRuleset) { $pAz['RuleSet'] = $azRuleset }
        Add-AuthParameters -TargetParams $pAz -Cfg $cfg -IsFollowUpPhase $true
        Invoke-MonkeyPhase -PhaseLabel "Fase 3/3: Microsoft Azure (CIS v6.0)" -PhaseParams $pAz

    } else {
        # Ejecucion individual (Microsoft365, Azure o EntraID)
        $params = @{} + $baseCommon

        if ($cfg.instance -and $cfg.instance -ne 'EntraID') {
            $params['Instance'] = [string]$cfg.instance
        }
        if ($cfg.includeEntraID -or $cfg.instance -eq 'EntraID') {
            $params['IncludeEntraID'] = $true
        }

        if ($cfg.instance -in @('Azure', 'Microsoft365')) {
            if ($cfg.collectGroups -and $cfg.collectGroups.Count -gt 0) {
                $params['Collect'] = [string[]]@($cfg.collectGroups)
            } elseif ($cfg.instance -eq 'Azure') {
                $params['Collect'] = @('All')
            }
        }

        if ($cfg.includeCollectors -and $cfg.includeCollectors.Count -gt 0) {
            $params['IncludeCollector'] = [string[]]@($cfg.includeCollectors)
        }
        if ($cfg.excludeCollectors -and $cfg.excludeCollectors.Count -gt 0) {
            $params['ExcludeCollector'] = [string[]]@($cfg.excludeCollectors)
        }

        if ($cfg.instance -eq 'Azure') {
            if ($cfg.allSubscriptions) {
                $params['AllSubscriptions'] = $true
            } elseif ($cfg.subscriptions) {
                $subs = @($cfg.subscriptions -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
                if ($subs.Count -gt 0) { $params['Subscriptions'] = ($subs -join ',') }
            }
            if ($cfg.resourceGroups) {
                $rgs = @($cfg.resourceGroups -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
                if ($rgs.Count -gt 0) { $params['ResourceGroups'] = [string[]]$rgs }
            }
        }

        if ($cfg.instance -eq 'Microsoft365' -and $cfg.spoSites) {
            $sites = @($cfg.spoSites -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            if ($sites.Count -gt 0) { $params['SpoSites'] = [string[]]$sites }
        }

        if ($cfg.rulesetPath -and (Test-Path -LiteralPath $cfg.rulesetPath)) {
            $params['RuleSet'] = $cfg.rulesetPath
        }

        Add-AuthParameters -TargetParams $params -Cfg $cfg -IsFollowUpPhase $false
        Invoke-MonkeyPhase -PhaseLabel "Assessment $($cfg.instance)" -PhaseParams $params
    }

    # Emitir las rutas de TODOS los archivos JSON generados para que Node.js los consolide sin limite de memoria
    $jsonFiles = @(Get-ChildItem -Path $OutputDir -Recurse -File -Filter "monkey365*.json" -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -ne 'monkey365.json' } |
        Sort-Object LastWriteTime)

    if ($jsonFiles.Count -gt 0) {
        Write-Output "[STUDIO] Se encontraron $($jsonFiles.Count) archivo(s) JSON de hallazgos para consolidar."
        foreach ($jf in $jsonFiles) {
            Write-Output ("[STUDIO_RESULT_JSON] " + $jf.FullName)
        }
    } else {
        Write-Output "[WARN] La ejecucion finalizo pero no se encontro ningun archivo JSON de hallazgos en la carpeta de salida."
    }

    Write-Output "[STUDIO_DONE] Escaneo finalizado correctamente."
    exit 0
}
catch {
    Write-Output ("[ERROR] Fallo critico al ejecutar el assessment: " + $_.Exception.Message)
    exit 1
}

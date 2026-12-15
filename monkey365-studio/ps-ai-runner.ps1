<#
.SYNOPSIS
    Recolector estricto de SOLO LECTURA para Assessment de IA (Microsoft 365 Copilot).
    Cumple con la Guia estandar de assessment v1.0:
    - Unicamente peticiones GET / lectura sobre accesos ya concedidos.
    - Cero cambios en produccion, cero elevacion de roles, cero lanzamiento de escaneos nuevos.
    - Minimizacion estricta: sin extraer prompts, secretos ni listas de usuarios con PII.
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

function Get-HttpStatusCode {
    param($ErrRecord)
    try {
        if ($ErrRecord.Exception.Response -and $ErrRecord.Exception.Response.StatusCode) {
            return [int]$ErrRecord.Exception.Response.StatusCode
        }
    } catch {}
    return 0
}

function Invoke-ReadOnlyGraphGet {
    param(
        [Parameter(Mandatory = $true)][string]$Uri,
        [Parameter(Mandatory = $true)][string]$AccessToken
    )
    $headers = @{
        'Authorization' = "Bearer $AccessToken"
        'Accept'        = 'application/json'
    }
    try {
        $resp = Invoke-RestMethod -Method Get -Uri $Uri -Headers $headers -ErrorAction Stop
        return [pscustomobject]@{
            Ok         = $true
            StatusCode = 200
            Data       = $resp
            ErrorText  = ''
        }
    } catch {
        $code = Get-HttpStatusCode -ErrRecord $_
        return [pscustomobject]@{
            Ok         = $false
            StatusCode = $code
            Data       = $null
            ErrorText  = $_.Exception.Message
        }
    }
}

try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

    Write-Output "[AI-STUDIO] Iniciando recoleccion de solo lectura para Microsoft 365 Copilot..."
    $cfg = Get-Content -LiteralPath $ConfigJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json

    if (-not (Test-Path -LiteralPath $OutputDir)) {
        New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
    }

    $monkeyRoot = Split-Path -Parent $MonkeyModulePath
    $monkeyRepoFolder = Split-Path -Parent $monkeyRoot

    # Desbloquear DLLs de MSAL si provienen de descarga externa
    Get-ChildItem -Path $monkeyRepoFolder -Recurse -File -Include *.dll,*.ps1,*.psm1,*.psd1 -ErrorAction SilentlyContinue |
        Unblock-File -ErrorAction SilentlyContinue

    $msalPsd1 = Join-Path $monkeyRoot 'core\modules\monkeymsal\monkeymsal.psd1'
    if (-not (Test-Path -LiteralPath $msalPsd1)) {
        throw "No se encontro el modulo de autenticacion MSAL en: $msalPsd1"
    }

    Write-Output "[AI-STUDIO] Cargando cliente de autenticacion MSAL (solo lectura)..."
    Import-Module -Name $msalPsd1 -Force -Verbose:$false -ErrorAction Stop

    $msalParams = @{
        Resource          = 'https://graph.microsoft.com/'
        InformationAction = 'Continue'
    }

    if ($cfg.environment) {
        $msalParams['Environment'] = [string]$cfg.environment
    }
    if ($cfg.tenantId -and ([string]$cfg.tenantId).Trim().Length -gt 0) {
        $msalParams['TenantId'] = ([string]$cfg.tenantId).Trim()
    }

    switch ($cfg.authMode) {
        'devicecode' {
            Write-Output "[AI-STUDIO] Solicitando autenticacion mediante Device Code..."
            $msalParams['DeviceCode'] = $true
            $msalParams['PromptBehavior'] = 'SelectAccount'
        }
        'clientsecret' {
            Write-Output "[AI-STUDIO] Autenticando con Service Principal (Client Secret, permisos de lectura)..."
            $msalParams['ClientId'] = ([string]$cfg.appClientId).Trim()
            $msalParams['ClientSecret'] = ConvertTo-SecureString -String ([string]$cfg.clientSecret) -AsPlainText -Force
        }
        'certificate' {
            Write-Output "[AI-STUDIO] Autenticando con Service Principal (Certificado .pfx, permisos de lectura)..."
            $msalParams['ClientId'] = ([string]$cfg.appClientId).Trim()
            $msalParams['Certificate'] = ([string]$cfg.certificatePath).Trim()
            if ($cfg.certificatePassword) {
                $msalParams['CertFilePassword'] = ConvertTo-SecureString -String ([string]$cfg.certificatePassword) -AsPlainText -Force
            }
        }
        default {
            Write-Output "[AI-STUDIO] Abriendo ventana de inicio de sesion interactivo Microsoft..."
            $msalParams['PromptBehavior'] = 'SelectAccount'
            if ($cfg.userPrincipalName -and ([string]$cfg.userPrincipalName).Trim().Length -gt 0) {
                $msalParams['UserPrincipalName'] = ([string]$cfg.userPrincipalName).Trim()
            }
        }
    }

    $tokenResult = Get-MonkeyMSALToken @msalParams
    if (-not $tokenResult -or -not $tokenResult.AccessToken) {
        throw "No se obtuvo un token de lectura valido para Microsoft Graph."
    }

    $accessToken = $tokenResult.AccessToken
    $tzLabel = if ($cfg.timezone) { [string]$cfg.timezone } else { 'Local' }
    $nowIso = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $nowStamp = (Get-Date).ToString('yyyy-MM-dd HH:mm') + " ($tzLabel)"

    # Nota: Usamos arreglos nativos @() en vez de Generic.List[object] para evitar el bug
    # del compilador DLR de Windows PowerShell 5.1 ("Los tipos de argumentos no coinciden")
    $script:bitacora = @()
    $blocksOut = @{}
    $accessChecks = @{
        m365Admin  = 'Por verificar'
        purview    = 'Por verificar'
        entra      = 'Por verificar'
        sharepoint = 'Por verificar'
    }

    function Add-BitacoraEntry {
        param([string]$Block, [string]$PortalFilter, [string]$Evidence, [string]$Obs)
        $script:bitacora += @{
            timestamp    = $nowStamp
            block        = $Block
            portalFilter = $PortalFilter
            evidence     = $Evidence
            observation  = $Obs
        }
    }

    # -------------------------------------------------------------------------
    # Identificacion basica del Tenant (00_Control)
    # -------------------------------------------------------------------------
    Write-Output "[AI-STUDIO] [00_Control] Consultando metadatos generales de la organizacion..."
    $tenantName = if ($cfg.clientName) { [string]$cfg.clientName } else { 'Tenant Evaluado' }
    $tenantIdDetected = if ($cfg.tenantId) { [string]$cfg.tenantId } else { 'N/A' }

    $orgRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/v1.0/organization?$select=id,displayName,verifiedDomains' -AccessToken $accessToken
    if ($orgRes.Ok -and $orgRes.Data.value -and @($orgRes.Data.value).Count -gt 0) {
        $orgObj = @($orgRes.Data.value)[0]
        if ($orgObj.displayName) { $tenantName = [string]$orgObj.displayName }
        if ($orgObj.id) { $tenantIdDetected = [string]$orgObj.id }
        Add-BitacoraEntry -Block '00_Control' -PortalFilter 'Graph GET /v1.0/organization' -Evidence '00_Control/alcance_y_control.json' -Obs "Organizacion verificada en solo lectura: $tenantName ($tenantIdDetected)."
    }

    # -------------------------------------------------------------------------
    # B1. Uso y licenciamiento (E1 / 01_Uso)
    # -------------------------------------------------------------------------
    Write-Output "[AI-STUDIO] [B1 - Uso y licenciamiento] Consultando SKUs contratados y metricas agregadas..."
    $b1Summary = @()
    $b1Status = 'sin_evidencia'
    $b1Limits = ''

    $skuRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/v1.0/subscribedSkus' -AccessToken $accessToken
    if ($skuRes.Ok -and $skuRes.Data.value) {
        $accessChecks['m365Admin'] = 'Verificado (Lectura de licencias)'
        $skus = @($skuRes.Data.value)
        $copilotSkus = @($skus | Where-Object { $_.skuPartNumber -match 'COPILOT' })
        $samSkus = @($skus | Where-Object { $_.skuPartNumber -match 'SHAREPOINT_ADVANCED|SYNTE' })
        $purviewOrE5 = @($skus | Where-Object { $_.skuPartNumber -match 'SPE_E5|INFORMATION_PROTECTION_COMPLIANCE|PURVIEW|COMPLIANCE' })
        $entraP2 = @($skus | Where-Object { $_.skuPartNumber -match 'AAD_PREMIUM_P2|SPE_E5|EMSPREMIUM' })

        if ($copilotSkus.Count -gt 0) {
            foreach ($cs in $copilotSkus) {
                $enabled = if ($cs.prepaidUnits) { $cs.prepaidUnits.enabled } else { 0 }
                $b1Summary += @{
                    metric = "SKU $($cs.skuPartNumber)"
                    value  = "$enabled habilitadas / $($cs.consumedUnits) asignadas"
                    source = 'Graph GET /v1.0/subscribedSkus'
                }
            }
        } else {
            $b1Summary += @{
                metric = 'SKU Microsoft 365 Copilot'
                value  = '0 licencias con identificador COPILOT visibles en subscribedSkus (licencia por verificar)'
                source = 'Graph GET /v1.0/subscribedSkus'
            }
        }

        $topBase = @($skus | Sort-Object consumedUnits -Descending | Select-Object -First 4 | ForEach-Object {
            "$($_.skuPartNumber) ($($_.consumedUnits) asignadas)"
        }) -join ', '
        if ($topBase) {
            $b1Summary += @{
                metric = 'Principales licencias base del tenant'
                value  = $topBase
                source = 'Graph GET /v1.0/subscribedSkus (agregado sin PII)'
            }
        }

        $p2Label = if ($entraP2.Count -gt 0) { 'Detectada' } else { 'Por verificar' }
        $purvLabel = if ($purviewOrE5.Count -gt 0) { 'Detectada' } else { 'Por verificar' }
        $samLabel = if ($samSkus.Count -gt 0) { 'Detectada' } else { 'Por verificar' }

        $b1Summary += @{
            metric = 'Licencias de gobierno complementarias visibles'
            value  = "Entra P2/EMS: $p2Label | Purview/E5 Compliance: $purvLabel | SharePoint Adv. Mgmt: $samLabel"
            source = 'Graph GET /v1.0/subscribedSkus'
        }

        $b1Status = 'parcial'
        Add-BitacoraEntry -Block 'B1' -PortalFilter 'Graph GET /v1.0/subscribedSkus' -Evidence 'E1 (01_Uso/evidencia_E1.json)' -Obs "Inventario agregado de $($skus.Count) SKUs obtenido sin listar usuarios."
    } elseif ($skuRes.StatusCode -in @(401, 403)) {
        $accessChecks['m365Admin'] = 'No accesible con rol actual (403)'
        $b1Status = 'no_accesible'
        $b1Limits = 'Acceso denegado (403) a /subscribedSkus con el rol actual. No se solicito elevacion.'
        Add-BitacoraEntry -Block 'B1' -PortalFilter 'Graph GET /v1.0/subscribedSkus' -Evidence 'E1' -Obs $b1Limits
    }

    # Intento de lectura agregada de uso de Copilot (sin PII)
    $usageRes = Invoke-ReadOnlyGraphGet -Uri "https://graph.microsoft.com/beta/reports/getMicrosoft365CopilotUserCountSummary(period='D30')" -AccessToken $accessToken
    if ($usageRes.Ok -and $usageRes.Data) {
        $b1Status = 'disponible'
        $rawUsageText = if ($usageRes.Data -is [string]) {
            ($usageRes.Data -replace '[\r\n]+', ' | ').Trim()
        } else {
            [string]($usageRes.Data | ConvertTo-Json -Depth 4 -Compress)
        }
        $previewLen = [Math]::Min([int]240, [int]$rawUsageText.Length)
        $b1Summary += @{
            metric = 'Reporte agregado de uso Copilot (30 dias)'
            value  = "Disponible en lectura agregada (" + $rawUsageText.Substring(0, $previewLen) + ")"
            source = "Graph GET /beta/reports/getMicrosoft365CopilotUserCountSummary(period='D30')"
        }
        Add-BitacoraEntry -Block 'B1' -PortalFilter "Graph Reports CopilotUserCountSummary (D30)" -Evidence 'E1 (01_Uso/evidencia_E1.json)' -Obs 'Metricas agregadas de adopcion Copilot consultadas sin PII.'
    } else {
        if ($usageRes.StatusCode -in @(401, 403)) {
            $b1Limits = ($b1Limits + ' Reporte de uso Copilot requiere permiso Reports.Read.All (403 con rol actual).').Trim()
        } else {
            $b1Limits = ($b1Limits + ' Reporte de uso Copilot no disponible por API o sin licencia activa; verificar vista M365 Admin Center > Informes > Uso.').Trim()
        }
    }

    $blocksOut['B1'] = @{
        status      = $b1Status
        capturedAt  = $nowIso
        limitations = $b1Limits
        autoSummary = $b1Summary
    }

    # -------------------------------------------------------------------------
    # B2. Auditoria de Copilot (E2 / 02_Auditoria) - Solo busquedas existentes
    # -------------------------------------------------------------------------
    Write-Output "[AI-STUDIO] [B2 - Auditoria de Copilot] Verificando consultas existentes en Purview Audit (sin extraer prompts)..."
    $b2Summary = @()
    $b2Status = 'sin_evidencia'
    $b2Limits = 'No se lanzaron busquedas nuevas ni se extrajo contenido de prompts.'

    $auditQueriesRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/beta/security/auditLog/queries?$top=10' -AccessToken $accessToken
    if ($auditQueriesRes.Ok -and $auditQueriesRes.Data.value) {
        $accessChecks['purview'] = 'Verificado (Lectura Audit Graph)'
        $qList = @($auditQueriesRes.Data.value)
        $copilotQueries = @($qList | Where-Object { ($_.displayName -match 'Copilot') -or (($_.recordTypeFilters -join ',') -match 'Copilot') })
        $b2Summary += @{
            metric = 'Consultas previas visibles en Purview Audit API'
            value  = "$($qList.Count) consultas recientes encontradas ($($copilotQueries.Count) asociadas a CopilotInteraction)"
            source = 'Graph GET /beta/security/auditLog/queries'
        }
        $b2Status = if ($copilotQueries.Count -gt 0) { 'disponible' } else { 'parcial' }
        Add-BitacoraEntry -Block 'B2' -PortalFilter 'Graph GET /beta/security/auditLog/queries?$top=10' -Evidence 'E2 (02_Auditoria/evidencia_E2.json)' -Obs "Consultadas $($qList.Count) busquedas preexistentes sin iniciar escaneos nuevos."
    } elseif ($auditQueriesRes.StatusCode -in @(401, 403)) {
        $b2Status = 'no_accesible'
        $b2Limits = 'No accesible con rol actual (403 en /security/auditLog/queries; requiere AuditLogsQuery.Read.All o rol Audit Reader en Purview).'
        Add-BitacoraEntry -Block 'B2' -PortalFilter 'Graph GET /beta/security/auditLog/queries' -Evidence 'E2' -Obs $b2Limits
    } else {
        $b2Status = 'sin_evidencia'
        $b2Limits = 'Sin consultas previas expuestas por API. Revisar vista existente en Microsoft Purview > Auditoria si el rol lo permite.'
        Add-BitacoraEntry -Block 'B2' -PortalFilter 'Graph GET /beta/security/auditLog/queries' -Evidence 'E2' -Obs $b2Limits
    }

    $blocksOut['B2'] = @{
        status      = $b2Status
        capturedAt  = $nowIso
        limitations = $b2Limits
        autoSummary = $b2Summary
    }

    # -------------------------------------------------------------------------
    # B3. DSPM for AI (E3 / 03_DSPM) - Sin API publica completa; guia documental
    # -------------------------------------------------------------------------
    Write-Output "[AI-STUDIO] [B3 - DSPM for AI] Registrando control de no-activacion de escaneos nuevos..."
    $b3Summary = @(
        @{
            metric = 'Modo de evaluacion DSPM for AI'
            value  = 'Pendiente de captura visual del panel existente en Purview (no se activaron politicas ni evaluaciones)'
            source = 'Procedimiento estandar B3 (Solo lectura)'
        }
    )
    $blocksOut['B3'] = @{
        status      = 'licencia_por_verificar'
        capturedAt  = $nowIso
        limitations = 'Microsoft Purview DSPM for AI no expone sus paneles visuales en Graph publico; requiere validacion visual de solo lectura en el portal Purview sin iniciar analisis nuevos.'
        autoSummary = $b3Summary
    }
    Add-BitacoraEntry -Block 'B3' -PortalFilter 'Microsoft Purview > DSPM for AI' -Evidence 'E3 (03_DSPM/evidencia_E3.json)' -Obs 'Pendiente de evidencia visual del portal existente; no se ejecutaron analisis nuevos.'

    # -------------------------------------------------------------------------
    # B4. SharePoint y sobreexposicion (E4 / 04_SharePoint)
    # -------------------------------------------------------------------------
    Write-Output "[AI-STUDIO] [B4 - SharePoint y sobreexposicion] Consultando postura global de comparticion y muestra minimizada de sitios..."
    $b4Summary = @()
    $b4Status = 'sin_evidencia'
    $b4Limits = ''

    $spoSettingsRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/v1.0/admin/sharepoint/settings' -AccessToken $accessToken
    if ($spoSettingsRes.Ok -and $spoSettingsRes.Data) {
        $accessChecks['sharepoint'] = 'Verificado (Lectura de configuracion)'
        $sp = $spoSettingsRes.Data
        $b4Summary += @{
            metric = 'Capacidad de uso compartido externo (sharingCapability)'
            value  = "$($sp.sharingCapability) | Recompartir por externos: $($sp.isResharingByExternalUsersEnabled)"
            source = 'Graph GET /v1.0/admin/sharepoint/settings'
        }
        $idleEn = if ($sp.idleSessionSignOut) { $sp.idleSessionSignOut.isEnabled } else { 'N/A' }
        $b4Summary += @{
            metric = 'Restriccion de dominios externos y cierre por inactividad'
            value  = "Modo dominio: $($sp.sharingDomainRestrictionMode) | IdleSignOut: $idleEn"
            source = 'Graph GET /v1.0/admin/sharepoint/settings'
        }
        $b4Status = 'parcial'
        Add-BitacoraEntry -Block 'B4' -PortalFilter 'Graph GET /v1.0/admin/sharepoint/settings' -Evidence 'E4 (04_SharePoint/evidencia_E4.json)' -Obs "Configuracion global de comparticion leida ($($sp.sharingCapability))."
    } elseif ($spoSettingsRes.StatusCode -in @(401, 403)) {
        $accessChecks['sharepoint'] = 'No accesible con rol actual (403)'
        $b4Status = 'no_accesible'
        $b4Limits = 'Acceso denegado (403) a /admin/sharepoint/settings con rol actual.'
        Add-BitacoraEntry -Block 'B4' -PortalFilter 'Graph GET /v1.0/admin/sharepoint/settings' -Evidence 'E4' -Obs $b4Limits
    }

    $sitesRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/v1.0/sites?search=*&$top=25&$select=id,lastModifiedDateTime,createdDateTime' -AccessToken $accessToken
    if ($sitesRes.Ok -and $sitesRes.Data.value) {
        $sitesArr = @($sitesRes.Data.value)
        $cutoffInactive = (Get-Date).AddDays(-180)
        $inactiveCount = @($sitesArr | Where-Object {
            $_.lastModifiedDateTime -and ([datetime]$_.lastModifiedDateTime -lt $cutoffInactive)
        }).Count

        $siteRangeEnd = '{0:D2}' -f $sitesArr.Count
        $b4Summary += @{
            metric = 'Muestra minimizada de sitios accesibles'
            value  = "$($sitesArr.Count) sitios muestreados (SITE-01 a SITE-$siteRangeEnd); $inactiveCount sin modificacion en >180 dias"
            source = 'Graph GET /v1.0/sites (identificadores minimizados, sin abrir archivos)'
        }
        if ($b4Status -ne 'no_accesible') { $b4Status = 'disponible' }
        $b4Limits = ($b4Limits + ' Reportes DAG avanzados sujetos a disponibilidad de SharePoint Advanced Management en el portal.').Trim()
    }

    $blocksOut['B4'] = @{
        status      = $b4Status
        capturedAt  = $nowIso
        limitations = $b4Limits
        autoSummary = $b4Summary
    }

    # -------------------------------------------------------------------------
    # B5. Proteccion y cumplimiento - Purview (E5 / 05_Purview)
    # -------------------------------------------------------------------------
    Write-Output "[AI-STUDIO] [B5 - Proteccion y cumplimiento] Consultando etiquetas de sensibilidad visibles..."
    $b5Summary = @()
    $b5Status = 'sin_evidencia'
    $b5Limits = ''

    $labelsRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/beta/security/informationProtection/sensitivityLabels' -AccessToken $accessToken
    if ($labelsRes.Ok -and $labelsRes.Data.value) {
        if ($accessChecks['purview'] -eq 'Por verificar') {
            $accessChecks['purview'] = 'Parcial (Etiquetas visibles)'
        }
        $lbls = @($labelsRes.Data.value)
        $activeLbls = @($lbls | Where-Object { $_.isActive -eq $true })
        $namesPreview = @($activeLbls | Select-Object -First 6 | ForEach-Object { $_.name }) -join ', '
        $namesSuffix = if ($namesPreview) { ": $namesPreview" } else { '' }
        $b5Summary += @{
            metric = 'Etiquetas de sensibilidad visibles en Information Protection'
            value  = "$($lbls.Count) definidas ($($activeLbls.Count) activas$namesSuffix)"
            source = 'Graph GET /beta/security/informationProtection/sensitivityLabels'
        }
        $b5Status = 'parcial'
        $b5Limits = 'Verificar cobertura de politicas DLP para ubicacion Microsoft 365 Copilot y retencion en el portal Purview.'
        Add-BitacoraEntry -Block 'B5' -PortalFilter 'Graph GET /beta/security/informationProtection/sensitivityLabels' -Evidence 'E5 (05_Purview/evidencia_E5.json)' -Obs "$($lbls.Count) etiquetas de sensibilidad inventariadas sin abrir documentos."
    } elseif ($labelsRes.StatusCode -in @(401, 403)) {
        $b5Status = 'no_accesible'
        $b5Limits = 'No accesible con rol actual (403) para consultar etiquetas de sensibilidad por Graph. Verificar vista Purview.'
        Add-BitacoraEntry -Block 'B5' -PortalFilter 'Graph InformationProtection SensitivityLabels' -Evidence 'E5' -Obs $b5Limits
    } else {
        $b5Status = 'licencia_por_verificar'
        $b5Limits = 'Funcion no expuesta o licencia Purview Information Protection por verificar.'
    }

    $blocksOut['B5'] = @{
        status      = $b5Status
        capturedAt  = $nowIso
        limitations = $b5Limits
        autoSummary = $b5Summary
    }

    # -------------------------------------------------------------------------
    # B6. Identidad - Entra ID (E6 / 06_Identidad) - Sin PII innecesaria
    # -------------------------------------------------------------------------
    Write-Output "[AI-STUDIO] [B6 - Identidad] Consultando Acceso Condicional, cobertura MFA agregada y conteo de roles..."
    $b6Summary = @()
    $b6Status = 'sin_evidencia'
    $b6Limits = ''

    $caRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/v1.0/identity/conditionalAccess/policies' -AccessToken $accessToken
    if ($caRes.Ok -and $caRes.Data.value) {
        $accessChecks['entra'] = 'Verificado (Lectura Entra ID)'
        $pols = @($caRes.Data.value)
        $enCount = @($pols | Where-Object { $_.state -eq 'enabled' }).Count
        $roCount = @($pols | Where-Object { $_.state -eq 'enabledForReportingButNotEnforced' }).Count
        $disCount = @($pols | Where-Object { $_.state -eq 'disabled' }).Count
        $exclCount = @($pols | Where-Object {
            ($_.conditions -and $_.conditions.users -and $_.conditions.users.excludeUsers -and @($_.conditions.users.excludeUsers).Count -gt 0) -or
            ($_.conditions -and $_.conditions.users -and $_.conditions.users.excludeGroups -and @($_.conditions.users.excludeGroups).Count -gt 0)
        }).Count

        $b6Summary += @{
            metric = 'Directivas de Acceso Condicional'
            value  = "$($pols.Count) totales ($enCount activas, $roCount en Report-only, $disCount deshabilitadas; $exclCount con exclusiones configuradas)"
            source = 'Graph GET /v1.0/identity/conditionalAccess/policies'
        }
        $b6Status = 'disponible'
        Add-BitacoraEntry -Block 'B6' -PortalFilter 'Graph GET /v1.0/identity/conditionalAccess/policies' -Evidence 'E6 (06_Identidad/evidencia_E6.json)' -Obs "$($pols.Count) directivas CA inventariadas ($enCount activas, $roCount report-only)."
    } elseif ($caRes.StatusCode -in @(401, 403)) {
        $accessChecks['entra'] = 'Parcial / 403 en Acceso Condicional'
        $b6Status = 'no_accesible'
        $b6Limits = 'Acceso Condicional devolvio 403 con rol actual.'
        Add-BitacoraEntry -Block 'B6' -PortalFilter 'Graph Conditional Access Policies' -Evidence 'E6' -Obs $b6Limits
    } else {
        $b6Limits = 'Verificar licencia Entra ID P1/P2 para Acceso Condicional.'
    }

    $mfaRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/v1.0/reports/authenticationMethods/userRegistrationDetails?$top=999&$select=isMfaRegistered,isPasswordlessCapable,isAdmin' -AccessToken $accessToken
    if ($mfaRes.Ok -and $mfaRes.Data.value) {
        $uRows = @($mfaRes.Data.value)
        if ($uRows.Count -gt 0) {
            $mfaReg = @($uRows | Where-Object { $_.isMfaRegistered -eq $true }).Count
            $pwdLess = @($uRows | Where-Object { $_.isPasswordlessCapable -eq $true }).Count
            $pctMfa = [Math]::Round(($mfaReg / $uRows.Count) * 100, 1)
            $pctPwd = [Math]::Round(($pwdLess / $uRows.Count) * 100, 1)
            $b6Summary += @{
                metric = 'Cobertura MFA observable (metrica agregada sin PII)'
                value  = "$pctMfa% registrados en MFA ($mfaReg de $($uRows.Count) cuentas evaluadas) | $pctPwd% con metodo passwordless/fuerte"
                source = 'Graph AuthMethods RegistrationDetails (solo conteos)'
            }
            $b6Status = 'disponible'
        }
    }

    $rolesRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/v1.0/directoryRoles?$expand=members($select=id)' -AccessToken $accessToken
    if ($rolesRes.Ok -and $rolesRes.Data.value) {
        $keyRoles = @($rolesRes.Data.value | Where-Object {
            $_.displayName -match 'Global Administrator|AI Administrator|Security Administrator|Compliance Administrator|SharePoint Administrator'
        } | ForEach-Object {
            $mCount = if ($_.members) { @($_.members).Count } else { 0 }
            "$($_.displayName): $mCount"
        }) -join ' | '

        if ($keyRoles) {
            $b6Summary += @{
                metric = 'Conteo de roles privilegiados relevantes (sin datos personales)'
                value  = $keyRoles
                source = 'Graph GET /v1.0/directoryRoles (solo conteos)'
            }
            if ($b6Status -eq 'sin_evidencia') { $b6Status = 'parcial' }
        }
    }

    $blocksOut['B6'] = @{
        status      = $b6Status
        capturedAt  = $nowIso
        limitations = $b6Limits
        autoSummary = $b6Summary
    }

    # -------------------------------------------------------------------------
    # B7. Agentes y conectores (E7 / 07_Agentes)
    # -------------------------------------------------------------------------
    Write-Output "[AI-STUDIO] [B7 - Agentes y conectores] Inventariando Graph Connectors y aplicaciones/agentes OAuth..."
    $b7Summary = @()
    $b7Status = 'sin_evidencia'
    $b7Limits = ''

    $connRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/v1.0/external/connections' -AccessToken $accessToken
    if ($connRes.Ok -and $connRes.Data.value) {
        $conns = @($connRes.Data.value)
        $connNames = @($conns | Select-Object -First 5 | ForEach-Object { "$($_.name) [$($_.state)]" }) -join ', '
        $connSuffix = if ($connNames) { ": $connNames" } else { '' }
        $b7Summary += @{
            metric = 'Microsoft Graph Connectors visibles'
            value  = "$($conns.Count) conector(es)$connSuffix"
            source = 'Graph GET /v1.0/external/connections (sin abrir items indexados)'
        }
        $b7Status = 'disponible'
        Add-BitacoraEntry -Block 'B7' -PortalFilter 'Graph GET /v1.0/external/connections' -Evidence 'E7 (07_Agentes/evidencia_E7.json)' -Obs "$($conns.Count) conectores externos inventariados en solo lectura."
    } elseif ($connRes.StatusCode -in @(401, 403)) {
        $b7Limits = 'Graph Connectors devolvio 403 con rol actual (ExternalConnection.Read.All).'
    }

    $spRes = Invoke-ReadOnlyGraphGet -Uri 'https://graph.microsoft.com/v1.0/servicePrincipals?$top=250&$select=displayName,servicePrincipalType,accountEnabled,publisherName' -AccessToken $accessToken
    if ($spRes.Ok -and $spRes.Data.value) {
        $allSp = @($spRes.Data.value)
        $aiApps = @($allSp | Where-Object {
            $_.displayName -match 'Copilot|Agent|Bot|OpenAI|AI|ChatGPT|Anthropic|Power Virtual'
        })
        $previewAi = @($aiApps | Select-Object -First 5 | ForEach-Object { $_.displayName }) -join ', '
        $aiSuffix = if ($previewAi) { " ($previewAi)" } else { '' }
        $b7Summary += @{
            metric = 'Service Principals / Apps relacionadas con Agentes, Bots o IA'
            value  = "$($aiApps.Count) identificadas sobre muestra de $($allSp.Count) apps$aiSuffix"
            source = 'Graph GET /v1.0/servicePrincipals'
        }
        if ($b7Status -eq 'sin_evidencia') { $b7Status = 'parcial' }
        Add-BitacoraEntry -Block 'B7' -PortalFilter 'Graph GET /v1.0/servicePrincipals (filtro IA/Agentes/Bots)' -Evidence 'E7 (07_Agentes/evidencia_E7.json)' -Obs "$($aiApps.Count) integraciones vinculadas a IA/Bots inventariadas."
    } elseif ($spRes.StatusCode -in @(401, 403) -and $b7Status -eq 'sin_evidencia') {
        $b7Status = 'no_accesible'
    }

    $b7Limits = ($b7Limits + ' Complementar si aplica con vista M365 Admin Center > Agentes y politica de busqueda web.').Trim()
    $blocksOut['B7'] = @{
        status      = $b7Status
        capturedAt  = $nowIso
        limitations = $b7Limits
        autoSummary = $b7Summary
    }

    # -------------------------------------------------------------------------
    # Guardar JSON consolidado de recoleccion de solo lectura
    # -------------------------------------------------------------------------
    $resultPayload = @{
        tenantName   = $tenantName
        tenantId     = $tenantIdDetected
        collectedAt  = $nowIso
        accessChecks = $accessChecks
        blocks       = $blocksOut
        bitacora     = $script:bitacora
    }

    $outJsonFile = Join-Path $OutputDir 'ai_collected_result.json'
    $jsonString = $resultPayload | ConvertTo-Json -Depth 8
    [System.IO.File]::WriteAllText($outJsonFile, $jsonString, (New-Object System.Text.UTF8Encoding($false)))

    Write-Output ("[AI_RESULT_JSON] " + $outJsonFile)
    Write-Output "[AI_DONE] Recoleccion de solo lectura para Microsoft 365 Copilot completada."
    exit 0
}
catch {
    Write-Output ("[ERROR] Fallo en recoleccion de Assessment de IA: " + $_.Exception.Message)
    exit 1
}

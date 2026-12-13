/**
 * MonkeyDiagnosticEngine — Generador de Informe Diagnóstico Ejecutivo (Portada + Diagnóstico)
 * Sintetiza hallazgos técnicos de Monkey365 en un documento consultivo en español.
 */
(function (global) {
  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function cleanVisualFramework(str) {
    if (!str) return '';
    return String(str)
      .replace(/monkey\s*365(\s+for\s+entra\s+id)?(\s+v[0-9.]+)?/gi, 'Rules 365')
      .replace(/monkey\s+entra(\s+v[0-9.]+)?/gi, 'Rules 365');
  }

  // Catalogo experto de patrones de riesgo (agrupa hallazgos tecnicos afines en brechas de negocio)
  const RISK_CLUSTERS = [
    {
      id: 'mfa_coverage',
      match: /(mfa|multifactor|multi-factor|per_user_mfa|phishing_resistant)/i,
      riesgo: 'Cobertura inconsistente de autenticación multifactor (MFA) o ausencia de métodos resistentes a phishing.',
      defaultSev: 'Crítica',
      probabilidad: 'Muy alta',
      impacto: 'Compromiso de identidades privilegiadas y de usuarios, robo de credenciales y acceso no autorizado a correo, archivos y Teams.',
      recomendacion: 'Asegurar adopción del 100% de MFA mediante Acceso Condicional, deshabilitar MFA por usuario heredado y exigir métodos resistentes a phishing en roles administrativos.'
    },
    {
      id: 'break_glass_and_admins',
      match: /(break.?glass|emergency|excessive_global_admins|cloud_only_accounts|privileged_role)/i,
      riesgo: 'Gobierno deficiente de cuentas privilegiadas (exceso de Global Admins o falta de cuentas de emergencia break-glass dedicadas).',
      defaultSev: 'Crítica',
      probabilidad: 'Media',
      impacto: 'Superficie crítica de compromiso total del tenant o riesgo de bloqueo administrativo masivo ante incidentes o fallos de Acceso Condicional.',
      recomendacion: 'Limitar Global Administrators a menos de 4 cuentas exclusivas en nube, implementar al menos 2 cuentas break-glass monitoreadas y aplicar privilegios mínimos.'
    },
    {
      id: 'legacy_and_device_auth',
      match: /(basic_auth|legacy_auth|smtp_auth|modern_auth|device_code)/i,
      riesgo: 'Protocolos de autenticación heredados (Legacy Auth) o flujo Device Code no bloqueados.',
      defaultSev: 'Crítica',
      probabilidad: 'Alta',
      impacto: 'Evasión directa de controles MFA mediante ataques de password spraying, fuerza bruta o phishing de código de dispositivo.',
      recomendacion: 'Bloquear protocolos heredados y restringir el flujo de inicio de sesión Device Code mediante directivas de Acceso Condicional.'
    },
    {
      id: 'spo_onedrive_external_sharing',
      match: /(spo_external|spo_onedrive_content_sharing|spo_link_sharing|anyone|spo_guest_users_sharing|spo_guest_access_not_expiring)/i,
      riesgo: 'Uso compartido externo permisivo en SharePoint Online y OneDrive sin expiración forzosa.',
      defaultSev: 'Crítica',
      probabilidad: 'Alta',
      impacto: 'Fuga de información confidencial mediante vínculos compartidos sin verificación estricta de destinatario o accesos de invitados permanentes.',
      recomendacion: 'Restringir el uso compartido a personas específicas o invitados autenticados, fijar expiración automática de accesos externos e impedir que invitados recompartan archivos.'
    },
    {
      id: 'azure_network_exposure',
      match: /\b(nsg|rdp|ssh|public_ip|azure_firewall|network_watcher)\b/i,
      riesgo: 'Exposición de puertos administrativos o reglas de red permisivas hacia Internet en Azure.',
      defaultSev: 'Crítica',
      probabilidad: 'Muy alta',
      impacto: 'Acceso directo de atacantes externos a máquinas virtuales y cargas críticas; vector primario de intrusión y ransomware.',
      recomendacion: 'Cerrar puertos de gestión (RDP/SSH) expuestos a Internet en NSGs y habilitar acceso privado mediante Azure Bastion o VPN.'
    },
    {
      id: 'defender_email_advanced',
      match: /(safe_links|safe_attachment|anti_phishing|anti_malware|infected_files|attachment_filtering)/i,
      riesgo: 'Protección avanzada contra phishing, enlaces maliciosos (Safe Links) y adjuntos (Safe Attachments) incompleta o deshabilitada.',
      defaultSev: 'Alta',
      probabilidad: 'Alta',
      impacto: 'Alta exposición a campañas de phishing dirigido, malware zero-day en adjuntos y compromiso de correo empresarial (BEC).',
      recomendacion: 'Habilitar y estandarizar políticas de Safe Links, Safe Attachments, filtrado integral de adjuntos y Anti-Phishing en Microsoft Defender.'
    },
    {
      id: 'exo_forwarding_and_spam',
      match: /(forwarding|outbound_spam|outbound_anti_spam|transport_rules|external_sender)/i,
      riesgo: 'Controles insuficientes contra exfiltración por correo, límites de spam saliente o falta de etiquetado de remitentes externos.',
      defaultSev: 'Alta',
      probabilidad: 'Alta',
      impacto: 'Exfiltración silenciosa de correos si un buzón se compromete (táctica típica de BEC) y mayor susceptibilidad a suplantación externa.',
      recomendacion: 'Bloquear el reenvío automático externo, configurar límites y alertas de spam saliente, y activar el identificador visual de remitentes externos.'
    },
    {
      id: 'dkim_spf_dmarc',
      match: /(dkim|dmarc|spf)/i,
      riesgo: 'Autenticación de dominio de correo (SPF, DKIM o DMARC) incompleta en dominios personalizados.',
      defaultSev: 'Alta',
      probabilidad: 'Media',
      impacto: 'Suplantación (spoofing) del dominio corporativo frente a clientes, proveedores y colaboradores.',
      recomendacion: 'Publicar y habilitar firmas DKIM para todos los dominios personalizados y reforzar registros SPF y DMARC en modo cuarentena o rechazo.'
    },
    {
      id: 'teams_external_federation',
      match: /(teams_external|unmanaged_teams|teams_anonymous|bypass_lobby|teams_meeting)/i,
      riesgo: 'Federación externa y políticas de reuniones en Microsoft Teams abiertas a usuarios externos o anónimos.',
      defaultSev: 'Alta',
      probabilidad: 'Alta',
      impacto: 'Ingeniería social, suplantación de identidad por chat externo e ingreso no autorizado de terceros a reuniones internas.',
      recomendacion: 'Restringir la comunicación con usuarios externos no administrados a dominios permitidos (allowlist), obligar sala de espera (lobby) y desactivar chat anónimo.'
    },
    {
      id: 'oauth_and_enterprise_apps',
      match: /(user_consent|unsafe_redirect_uri|client_secret_present|password_lifetime|password_addition|test_application)/i,
      riesgo: 'Riesgos en gobierno de aplicaciones OAuth, secretos de cliente prolongados o URIs de redirección inseguras.',
      defaultSev: 'Alta',
      probabilidad: 'Alta',
      impacto: 'Aplicaciones con acceso persistente a datos sin rotación de credenciales; vector de persistencia y robo de tokens.',
      recomendacion: 'Restringir el consentimiento de usuarios a aplicaciones de terceros, auditar secretos activos con vigencia menor a 180 días y depurar URIs o apps de prueba.'
    },
    {
      id: 'conditional_access_zero_trust',
      match: /(user_risk_policy|sign_in_risk|signin_risk|sign_in_frequency|idle_session)/i,
      riesgo: 'Ausencia o cobertura parcial de políticas Zero Trust basadas en riesgo de usuario/inicio de sesión y caducidad de sesiones.',
      defaultSev: 'Alta',
      probabilidad: 'Media-Alta',
      impacto: 'Sesiones persistentes en equipos no confiables e incapacidad de bloquear automáticamente accesos anómalos o credenciales filtradas.',
      recomendacion: 'Implementar políticas de bloqueo ante riesgo de usuario e inicio de sesión medio/alto, frecuencia de reautenticación para administradores y cierre por inactividad.'
    },
    {
      id: 'azure_storage_sql_keyvault',
      match: /(storage_public|blob|sql_auditing|keyvault|purge_protection)/i,
      riesgo: 'Recursos de datos o bóvedas criptográficas en Azure con acceso público habilitado, sin auditoría o sin protección contra purga.',
      defaultSev: 'Alta',
      probabilidad: 'Media-Alta',
      impacto: 'Exposición pública involuntaria de archivos en Storage, falta de trazabilidad en bases de datos o destrucción irreversible de llaves en Key Vault.',
      recomendacion: 'Deshabilitar acceso anónimo en cuentas de almacenamiento, activar auditoría en Azure SQL (>= 90 días) y habilitar Purge Protection en Key Vault.'
    },
    {
      id: 'entra_guest_collaboration',
      match: /(guest_access|guest_invite|external_collaboration)/i,
      riesgo: 'Colaboración externa e invitación de usuarios invitados (B2B) con permisos amplios en el directorio.',
      defaultSev: 'Alta',
      probabilidad: 'Media-Alta',
      impacto: 'Enumeración de objetos del directorio por cuentas externas e invitación no controlada de terceros fuera de TI.',
      recomendacion: 'Restringir el acceso de usuarios invitados a las propiedades de sus propios objetos y limitar quién puede enviar invitaciones B2B a roles autorizados.'
    },
    {
      id: 'user_app_and_group_creation',
      match: /(users_can_register_apps|restrict_users_ad_portal|security_group_creation|tenant_creation|public_group)/i,
      riesgo: 'Permisos predeterminados que permiten a usuarios estándar registrar aplicaciones, crear grupos/tenants o acceder al portal de Entra.',
      defaultSev: 'Media',
      probabilidad: 'Media',
      impacto: 'Crecimiento descontrolado de objetos en el directorio, reducción de visibilidad administrativa y ampliación de superficie de ataque.',
      recomendacion: 'Restringir el registro de aplicaciones, la creación de grupos/tenants y el acceso al centro de administración de Entra exclusivamente a roles delegados.'
    },
    {
      id: 'purview_dlp_governance',
      match: /(dlp|sensitivity|information_protection|thirdparty_storage|additional_storage|personal_email)/i,
      riesgo: 'Gobierno de información limitado (ausencia de políticas DLP en Teams/Copilot o almacenamiento externo permitido).',
      defaultSev: 'Media',
      probabilidad: 'Media-Alta',
      impacto: 'Información sensible compartida sin clasificación ni prevención automática de fuga de datos en canales colaborativos e IA.',
      recomendacion: 'Habilitar políticas de Prevención de Pérdida de Datos (DLP) en Purview para Exchange, SharePoint, Teams y Copilot, y bloquear proveedores de almacenamiento de terceros.'
    },
    {
      id: 'devices_and_compliance',
      match: /(device_compliance|managed_device|intune|bitlocker|onedrive_sync_restricted)/i,
      riesgo: 'Acceso permitido desde dispositivos no administrados y sin validación de cumplimiento de endpoint.',
      defaultSev: 'Media',
      probabilidad: 'Alta',
      impacto: 'Descarga y sincronización de datos corporativos en equipos personales o sin protección estandarizada.',
      recomendacion: 'Exigir dispositivos administrados y conformes (Intune / Acceso Condicional) para acceder a recursos críticos y restringir sincronización de OneDrive en equipos no gestionados.'
    },
    {
      id: 'visibility_and_audit',
      match: /(auditing_disabled|audit_log|priority_account|admin_notification|customer_lockout|sspr)/i,
      riesgo: 'Visibilidad operativa y monitoreo de seguridad limitados (búsqueda de auditoría, alertas administrativas o protección de cuentas prioritarias).',
      defaultSev: 'Media',
      probabilidad: 'Media',
      impacto: 'Mayor tiempo de detección y respuesta ante incidentes (MTTD/MTTR) por falta de telemetría unificada y alertas tempranas.',
      recomendacion: 'Asegurar la ingesta del registro de auditoría unificado en Purview, configurar notificaciones de incidentes/malware para administradores y proteger cuentas ejecutivas prioritarias.'
    }
  ];

  const SEV_WEIGHT = { Crítica: 4, Alta: 3, Media: 2, Baja: 1 };

  function mapRawSevToEs(sev) {
    const s = String(sev || '').toLowerCase();
    if (s === 'critical') return 'Crítica';
    if (s === 'high') return 'Alta';
    if (s === 'low' || s === 'info') return 'Baja';
    return 'Media';
  }

  function classifyDomain(finding) {
    const code = `${finding.eventCode} ${finding.service} ${finding.workload}`.toLowerCase();
    if (/(app_registration|enterprise_app|oauth|consent|redirect_uri|client_secret)/.test(code)) return 'Aplicaciones';
    if (/(dlp|purview|information_protection|sensitivity|audit)/.test(code)) return 'Datos';
    if (/(device|bitlocker|intune|endpoint|vm|virtual machine|nsg|defender)/.test(code)) return 'Dispositivos';
    if (/(entraid|entra|mfa|conditional access|role|user|group|identity|sspr)/.test(code)) return 'Identidad';
    return 'Colaboración';
  }

  function computeDomainScores(findings) {
    const domains = {
      Identidad: { pass: 0, total: 0 },
      Aplicaciones: { pass: 0, total: 0 },
      Dispositivos: { pass: 0, total: 0 },
      Datos: { pass: 0, total: 0 },
      Colaboración: { pass: 0, total: 0 }
    };

    for (const f of findings) {
      if (f.statusCode === 'manual') continue;
      const d = classifyDomain(f);
      domains[d].total++;
      if (f.statusCode === 'pass') domains[d].pass++;
    }

    const pct = (obj) => (obj.total > 0 ? ((obj.pass / obj.total) * 100).toFixed(2) : null);
    return {
      identidad: pct(domains.Identidad),
      aplicaciones: pct(domains.Aplicaciones),
      dispositivos: pct(domains.Dispositivos),
      datos: pct(domains.Datos),
      colaboracion: pct(domains.Colaboración)
    };
  }

  function synthesizePrioritizedRisks(failedFindings) {
    const bucketed = new Map();
    const unmatched = [];

    for (const f of failedFindings) {
      const targetStr = `${f.eventCode} ${f.title} ${f.service}`;
      const cluster = RISK_CLUSTERS.find((c) => c.match.test(targetStr));
      if (cluster) {
        if (!bucketed.has(cluster.id)) {
          bucketed.set(cluster.id, {
            ...cluster,
            matchedFindings: [],
            escalatedSev: cluster.defaultSev
          });
        }
        const entry = bucketed.get(cluster.id);
        entry.matchedFindings.push(f);
        const fSevEs = mapRawSevToEs(f.severity);
        if ((SEV_WEIGHT[fSevEs] || 2) > (SEV_WEIGHT[entry.escalatedSev] || 2)) {
          entry.escalatedSev = fSevEs;
        }
      } else {
        unmatched.push(f);
      }
    }

    const rows = [...bucketed.values()].map((b) => ({
      riesgo: b.riesgo,
      severidad: b.escalatedSev,
      probabilidad: b.probabilidad,
      impacto: b.impacto,
      recomendacion: b.recomendacion,
      ruleCount: b.matchedFindings.length
    }));

    // Si quedan hallazgos importantes fuera de los clusters conocidos, agregar los mas relevantes
    for (const u of unmatched.slice(0, Math.max(0, 14 - rows.length))) {
      const sevEs = mapRawSevToEs(u.severity);
      rows.push({
        riesgo: u.es?.title || u.title,
        severidad: sevEs,
        probabilidad: sevEs === 'Crítica' || sevEs === 'Alta' ? 'Alta' : 'Media',
        impacto: u.es?.description || u.description || 'Incremento de la superficie de exposición en el servicio evaluado.',
        recomendacion: u.es?.remediation || u.remediation || 'Aplicar la configuración recomendada en el portal administrativo.',
        ruleCount: 1
      });
    }

    rows.sort((a, b) => (SEV_WEIGHT[b.severidad] || 1) - (SEV_WEIGHT[a.severidad] || 1) || b.ruleCount - a.ruleCount);
    return rows.slice(0, 15);
  }

  function buildExecutiveSynthesis(report) {
    const findings = report.findings || [];
    const failed = findings.filter((f) => f.statusCode === 'fail');
    const passed = findings.filter((f) => f.statusCode === 'pass');
    const totalEval = Math.max(1, failed.length + passed.length);
    const exactScore = ((passed.length / totalEval) * 100).toFixed(2);
    const scoreNum = Number(exactScore);

    const critOrHighFails = failed.filter((f) => f.severity === 'Critical' || f.severity === 'High').length;

    let globalRisk = 'Medio';
    let globalRiskColor = '#b89a55';
    let globalStatus = 'Con observaciones moderadas';

    if (scoreNum < 45 || critOrHighFails >= 8) {
      globalRisk = 'Alto';
      globalRiskColor = '#b5544c';
      globalStatus = 'Con observaciones relevantes';
    }
    if (scoreNum < 25 || failed.filter((f) => f.severity === 'Critical').length >= 3) {
      globalRisk = 'Crítico';
      globalRiskColor = '#9e2a2b';
      globalStatus = 'Atención prioritaria inmediata';
    }
    if (scoreNum >= 78 && critOrHighFails <= 2) {
      globalRisk = 'Bajo';
      globalRiskColor = '#5f937a';
      globalStatus = 'Postura controlada';
    }

    const domScores = computeDomainScores(findings);
    const domainParts = [];
    if (domScores.identidad !== null) domainParts.push(`Identidad ${domScores.identidad}%`);
    if (domScores.aplicaciones !== null) domainParts.push(`Aplicaciones ${domScores.aplicaciones}%`);
    if (domScores.colaboracion !== null) domainParts.push(`Colaboración y Correo ${domScores.colaboracion}%`);
    if (domScores.dispositivos !== null) domainParts.push(`Dispositivos y Defensa ${domScores.dispositivos}%`);
    if (domScores.datos !== null) domainParts.push(`Datos ${domScores.datos}%`);

    const hasHybridSync = findings.some((f) => /entra connect|hash_sync|hybrid/i.test(`${f.service} ${f.eventCode}`));
    const workloadsAffected = [...new Set(failed.map((f) => f.workload || f.service))].slice(0, 5);
    const passedHighlights = [...new Set(passed.map((f) => f.workload || f.service))].slice(0, 4);

    const isAzureOnly = String(report.provider || '').toLowerCase() === 'azure';
    const coverTitle = isAzureOnly
      ? 'Assessment de Seguridad Microsoft Azure'
      : String(report.provider || '').toLowerCase() === 'entraid'
        ? 'Assessment de Seguridad Microsoft Entra ID'
        : 'Assessment de Seguridad Microsoft 365';

    const prioritizedRisks = synthesizePrioritizedRisks(failed);
    const topGapNames = prioritizedRisks
      .slice(0, 5)
      .map((r) => r.riesgo.replace(/\.$/, '').toLowerCase());

    const clientDisplay = report.clientName && report.clientName !== 'Ejemplos / Demostración'
      ? report.clientName
      : report.tenantName || 'la organización';

    const panoramaP1 =
      `La postura actual de seguridad coloca a ${clientDisplay} en un nivel de riesgo ${globalRisk}. ` +
      `Durante la evaluación técnica (${findings.length} controles analizados sobre el tenant ${report.tenantName || ''}) se identificó que el entorno opera con múltiples configuraciones predeterminadas y brechas de endurecimiento que limitan la capacidad preventiva frente a amenazas actuales` +
      (workloadsAffected.length ? `, concentradas principalmente en ${workloadsAffected.join(', ')}. ` : '. ') +
      (hasHybridSync
        ? 'Adicionalmente, se detectó operación bajo un esquema de sincronización de identidad híbrida (Entra Connect), lo que exige resguardar tanto los privilegios en la nube como la superficie de identidad local.'
        : 'Se recomienda alinear las políticas de identidad, acceso a datos y protección contra amenazas al alcance máximo del licenciamiento contratado.');

    const cleanFrameworkSummary = cleanVisualFramework(report.frameworkSummary);

    const panoramaP2 =
      `La evaluación toma como referencia los controles de seguridad de ${cleanFrameworkSummary || 'Rules 365 y CIS Benchmark'} en alineación con Microsoft Secure Score, la métrica de referencia que mide la postura de seguridad en la nube, permite compararse frente a organizaciones similares e identifica brechas prioritarias de mitigación.`;

    const scoreInterpretation =
      `Índice de controles preventivos y de detección cumplidos durante la auditoría (${passed.length} controles aprobados de ${totalEval} evaluados), alineado a la metodología de Microsoft Secure Score y ${cleanFrameworkSummary || 'Rules 365 / CIS'}. Un mayor porcentaje refleja menor superficie de exposición. ` +
      (domainParts.length ? `El desglose actual por dominio muestra: ${domainParts.join(', ')}.` : '');

    const statusInterpretation =
      failed.length > 0
        ? `Se identificaron ${failed.length} controles con desviación (${critOrHighFails} de severidad crítica o alta) distribuidos en ${workloadsAffected.join(', ')}, afectando ${report.summary?.affectedResourcesTotal || failed.length} objetos o configuraciones que requieren atención estructurada.`
        : 'Los controles evaluados cumplen satisfactoriamente con la línea base establecida.';

    const riskInterpretation =
      prioritizedRisks.length > 0
        ? `La exposición actual deriva principalmente de: ${topGapNames.slice(0, 4).join('; ')}. Estas condiciones incrementan la probabilidad de incidentes de compromiso de cuentas, suplantación o fuga de información si no se corrigen.`
        : 'No se detectaron brechas críticas de explotación inmediata durante la ventana de evaluación.';

    const conclusionP1 =
      `${clientDisplay} mantiene una operación activa sobre su ecosistema cloud` +
      (passedHighlights.length ? ` y cuenta ya con controles favorables validados en ${passedHighlights.join(', ')} (${passed.length} reglas cumplidas)` : '') +
      `. Sin embargo, el diagnóstico demuestra que una parte importante de la seguridad depende todavía de parámetros predeterminados, dejando exposición frente a las amenazas más frecuentes del sector: phishing dirigido, compromiso de correo e identidades empresariales (BEC), ransomware y exfiltración de documentos.`;

    const conclusionP2 =
      `El índice de postura obtenido de ${exactScore}% y los ${failed.length} hallazgos documentados confirman oportunidades claras de endurecimiento, especialmente en los dominios de ${domainParts.slice(0, 4).map((d) => d.split(' ')[0].toLowerCase()).join(', ')}.`;

    const quickWinsText = prioritizedRisks
      .slice(0, 4)
      .map((r) => r.riesgo.split('(')[0].replace(/\.$/, '').trim().toLowerCase())
      .join(', ');

    const conclusionP3 =
      `La evolución hacia una arquitectura Zero Trust no requiere una transformación abrupta: puede ejecutarse de manera gradual y priorizada, comenzando de inmediato por los quick wins de alto impacto identificados en este informe (${quickWinsText || 'endurecimiento de MFA, cuentas de emergencia y control de compartición externa'}) y consolidando posteriormente el gobierno continuo de datos, endpoints y monitoreo.`;

    return {
      coverTitle,
      clientDisplay,
      exactScore,
      globalRisk,
      globalRiskColor,
      globalStatus,
      panoramaP1,
      panoramaP2,
      scoreInterpretation,
      statusInterpretation,
      riskInterpretation,
      prioritizedRisks,
      conclusionP1,
      conclusionP2,
      conclusionP3
    };
  }

  function renderExecutiveDocument(container, report, options = {}) {
    const syn = buildExecutiveSynthesis(report);
    const cleanFrameworkSummary = cleanVisualFramework(report.frameworkSummary);
    const compucadLogoSrc = options.compucadLogoLightSrc || '/compucad-logo-light.png';
    const clientLogoSrc = report.clientLogo || '';
    const canUploadClientLogo = typeof options.onUploadClientLogo === 'function' && !options.standalone;

    container.innerHTML = `
      <div class="exec-report-wrapper">
        ${!options.standaloneDocOnly ? `
        <div class="glass-panel exec-toolbar no-print">
          <div>
            <div class="eyebrow">Formato entregable</div>
            <span style="font-size:0.84rem;color:var(--text-muted);">Documento ejecutivo generado automáticamente desde los resultados del assessment.</span>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            ${canUploadClientLogo ? `
              <label class="btn btn-ghost btn-sm" style="cursor:pointer;">
                <span>${clientLogoSrc ? 'Cambiar logo del cliente' : 'Subir logo del cliente'}</span>
                <input type="file" accept="image/*" style="display:none;" data-role="exec-client-logo-input" />
              </label>
            ` : ''}
            <button type="button" class="btn btn-ghost btn-sm" data-role="toggle-edit-doc">Editar textos</button>
            ${typeof options.onExportExecutiveHtml === 'function' ? `
              <button type="button" class="btn btn-ghost btn-sm" data-role="export-exec-html">Descargar Informe HTML</button>
            ` : ''}
            <button type="button" class="btn btn-primary btn-sm" data-role="print-exec-pdf">Imprimir / Guardar PDF</button>
          </div>
        </div>
        ` : ''}

        <div class="exec-document-canvas" data-role="editable-doc-root">
          <!-- ================================================================
               HOJA 1: PORTADA EXCLUSIVA
               ================================================================ -->
          <section class="exec-page exec-cover-page">
            <div class="exec-cover-top">
              <img src="${esc(compucadLogoSrc)}" alt="Compucad" class="exec-compucad-logo" />
            </div>

            <div class="exec-cover-center">
              <h1 class="exec-avant-title" data-editable="1">${esc(syn.coverTitle)}</h1>

              <div class="exec-client-brand-box">
                ${clientLogoSrc
                  ? `<img src="${esc(clientLogoSrc)}" alt="${esc(syn.clientDisplay)}" class="exec-client-logo" />`
                  : `<div class="exec-client-name-fallback" data-editable="1">${esc(syn.clientDisplay)}</div>`
                }
              </div>
            </div>
          </section>

          <!-- ================================================================
               HOJA 2+: DIAGNOSTICO EJECUTIVO
               ================================================================ -->
          <section class="exec-page exec-body-page">
            <table class="exec-print-frame">
              <thead><tr><td><div class="exec-print-margin-top"></div></td></tr></thead>
              <tbody><tr><td class="exec-print-body-cell">
            <h2 class="exec-h2" data-editable="1">Panorama Actual</h2>
            <p class="exec-p" data-editable="1">${esc(syn.panoramaP1)}</p>
            <p class="exec-p" data-editable="1">${esc(syn.panoramaP2)}</p>

            <h3 class="exec-h3" data-editable="1">Estado general</h3>
            <table class="exec-table exec-status-table">
              <thead>
                <tr>
                  <th style="width:22%;">Indicador</th>
                  <th style="width:23%;">Valor</th>
                  <th style="width:55%;">Interpretación</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td><strong data-editable="1">Postura de Seguridad (Índice de Cumplimiento)</strong></td>
                  <td><span class="exec-score-pill" data-editable="1">${esc(syn.exactScore)}%</span></td>
                  <td data-editable="1">${esc(syn.scoreInterpretation)}</td>
                </tr>
                <tr>
                  <td><strong data-editable="1">Estado global</strong></td>
                  <td><span class="exec-status-label" data-editable="1">${esc(syn.globalStatus)}</span></td>
                  <td data-editable="1">${esc(syn.statusInterpretation)}</td>
                </tr>
                <tr>
                  <td><strong data-editable="1">Riesgo global</strong></td>
                  <td>
                    <span class="exec-risk-indicator">
                      <i class="exec-risk-dot" style="background:${syn.globalRiskColor};"></i>
                      <strong data-editable="1">${esc(syn.globalRisk)}</strong>
                    </span>
                  </td>
                  <td data-editable="1">${esc(syn.riskInterpretation)}</td>
                </tr>
              </tbody>
            </table>

            <h2 class="exec-h2" style="margin-top:28px;" data-editable="1">Qué falta y por qué es prioritario</h2>
            <p class="exec-p" data-editable="1">
              Los siguientes riesgos representan las brechas con mayor probabilidad de generar un incidente de seguridad significativo. Están organizados por severidad considerando impacto al negocio y facilidad de explotación.
            </p>

            <table class="exec-table exec-Action-table">
              <thead>
                <tr>
                  <th style="width:4%;">#</th>
                  <th style="width:22%;">Riesgo</th>
                  <th style="width:10%;">Severidad</th>
                  <th style="width:11%;">Probabilidad</th>
                  <th style="width:25%;">Impacto al negocio</th>
                  <th style="width:28%;">Recomendación</th>
                </tr>
              </thead>
              <tbody>
                ${syn.prioritizedRisks.length > 0 ? syn.prioritizedRisks.map((r, idx) => `
                  <tr>
                    <td style="text-align:center;font-weight:600;">${idx + 1}</td>
                    <td><strong data-editable="1">${esc(r.riesgo)}</strong></td>
                    <td><span class="exec-sev-tag exec-sev-${esc(r.severidad.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''))}" data-editable="1">${esc(r.severidad)}</span></td>
                    <td data-editable="1">${esc(r.probabilidad)}</td>
                    <td data-editable="1">${esc(r.impacto)}</td>
                    <td data-editable="1">${esc(r.recomendacion)}</td>
                  </tr>
                `).join('') : `
                  <tr>
                    <td colspan="6" style="text-align:center;">No se registraron incumplimientos críticos o altos en los controles evaluados.</td>
                  </tr>
                `}
              </tbody>
            </table>

            <h2 class="exec-h2" style="margin-top:28px;" data-editable="1">Conclusión</h2>
            <p class="exec-p" data-editable="1">${esc(syn.conclusionP1)}</p>
            <p class="exec-p" data-editable="1">${esc(syn.conclusionP2)}</p>
            <p class="exec-p" data-editable="1">${esc(syn.conclusionP3)}</p>

            <h2 class="exec-h2" style="margin-top:28px;" data-editable="1">Fuentes consultadas</h2>
            <table class="exec-table exec-sources-table">
              <tbody>
                <tr>
                  <td style="width:32%;"><strong>Microsoft Secure Score</strong></td>
                  <td>
                    Información oficial sobre medición de postura y benchmarking con organizaciones similares.<br />
                    <a href="https://learn.microsoft.com/es-es/defender-xdr/microsoft-secure-score" target="_blank" rel="noopener noreferrer">Microsoft Secure Score - Microsoft Defender XDR | Microsoft Learn</a>
                  </td>
                </tr>
                <tr>
                  <td><strong>Microsoft Digital Defense Report 2025</strong></td>
                  <td>
                    Tendencias globales: ransomware, extorsión, robo de datos y tácticas de ataque.<br />
                    <a href="https://www.microsoft.com/en-us/security/security-insider/microsoft-digital-defense-report" target="_blank" rel="noopener noreferrer">Microsoft Digital Defense Report - Microsoft Security Insider</a>
                  </td>
                </tr>
                <tr>
                  <td><strong>Vectores de ataque: identidad, endpoint, correo</strong></td>
                  <td>
                    Documentación oficial de Microsoft sobre tácticas de ransomware operado por humanos y acceso inicial.<br />
                    <a href="https://learn.microsoft.com/es-es/defender-xdr/human-operated-ransomware" target="_blank" rel="noopener noreferrer">Detecting human-operated ransomware attacks with Microsoft Defender XDR | Microsoft Learn</a>
                  </td>
                </tr>
                <tr>
                  <td><strong>${esc(cleanFrameworkSummary || 'Rules 365 / CIS Benchmarks')}</strong></td>
                  <td>
                    Estándar internacional de configuración segura evaluado sobre el tenant.<br />
                    <a href="https://www.cisecurity.org/benchmarks" target="_blank" rel="noopener noreferrer">Center for Internet Security (CIS) Benchmarks</a>
                  </td>
                </tr>
              </tbody>
            </table>
              </td></tr></tbody>
              <tfoot><tr><td><div class="exec-print-margin-bottom"></div></td></tr></tfoot>
            </table>
          </section>
        </div>
      </div>
    `;

    // Controles interactivos de barra superior
    const editBtn = container.querySelector('[data-role="toggle-edit-doc"]');
    const docRoot = container.querySelector('[data-role="editable-doc-root"]');
    let editing = false;

    if (editBtn) {
      editBtn.addEventListener('click', () => {
        editing = !editing;
        docRoot.classList.toggle('exec-editing', editing);
        docRoot.querySelectorAll('[data-editable="1"]').forEach((el) => {
          el.contentEditable = editing ? 'true' : 'false';
        });
        editBtn.textContent = editing ? 'Finalizar edición' : 'Editar textos';
        editBtn.classList.toggle('btn-lang-active', editing);
      });
    }

    const printBtn = container.querySelector('[data-role="print-exec-pdf"]');
    if (printBtn) {
      printBtn.addEventListener('click', () => {
        const prevTitle = document.title;
        document.title = ' ';
        document.body.classList.add('printing-exec-doc');
        window.print();
        setTimeout(() => {
          document.body.classList.remove('printing-exec-doc');
          document.title = prevTitle;
        }, 600);
      });
    }

    const logoInput = container.querySelector('[data-role="exec-client-logo-input"]');
    if (logoInput && canUploadClientLogo) {
      logoInput.addEventListener('change', () => {
        const file = logoInput.files?.[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
          options.onUploadClientLogo(String(reader.result));
        };
        reader.readAsDataURL(file);
      });
    }

    const exportHtmlBtn = container.querySelector('[data-role="export-exec-html"]');
    if (exportHtmlBtn && typeof options.onExportExecutiveHtml === 'function') {
      exportHtmlBtn.addEventListener('click', () => {
        // Capturar el HTML actual (incluyendo cualquier edicion manual hecha por el consultor)
        options.onExportExecutiveHtml(docRoot.innerHTML);
      });
    }
  }

  global.MonkeyDiagnosticEngine = {
    buildExecutiveSynthesis,
    renderExecutiveDocument
  };
})(window);

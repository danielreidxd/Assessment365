/**
 * Controlador Independiente del Modulo: Assessment de IA (Microsoft 365 Copilot)
 * Incluye Asistente Flotante Paso a Paso (B1 a B7), formularios guiados y
 * carga visual de imagenes (Clic, Drag & Drop y Pegado directo con Ctrl+V) o CSV.
 */
(function () {
  const aiState = {
    activeModule: 'cloud', // 'cloud' | 'ai'
    activeAiView: 'prep',  // 'prep' | 'console' | 'evidences' | 'analysis' | 'report'
    meta: null,
    clients: [],
    confirmedNewClientName: '',
    connectionMode: 'readonly_api', // 'readonly_api' | 'documentary'
    authMode: 'interactive',
    assessmentsList: [],
    current: null,
    blockFilter: 'ALL',
    guideOpen: false,
    guideBlockId: 'B1',
    dirty: false
  };

  function $(id) {
    return document.getElementById(id);
  }

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  const STATUS_OPTIONS = [
    { value: 'disponible', label: 'Disponible' },
    { value: 'parcial', label: 'Parcial' },
    { value: 'no_accesible', label: 'No accesible con rol actual (403)' },
    { value: 'licencia_por_verificar', label: 'No disponible / licencia por verificar' },
    { value: 'sin_evidencia', label: 'Sin evidencia' },
    { value: 'no_aplica', label: 'No aplica' }
  ];

  // -------------------------------------------------------------------------
  // Guia Exacta Paso a Paso y Campos Guiados por Bloque (B1 a B7)
  // -------------------------------------------------------------------------
  const EXACT_BLOCK_GUIDES = {
    B1: {
      portalLabel: 'Centro de administración de Microsoft 365',
      portalUrl: 'https://admin.microsoft.com',
      routes: [
        'ES: Facturación > Licencias   |   Informes > Uso > Microsoft 365 Copilot',
        'EN: Billing > Licenses        |   Reports > Usage > Microsoft 365 Copilot'
      ],
      exactSteps: [
        'Entra a admin.microsoft.com y en el menú izquierdo abre Facturación > Licencias. Localiza Microsoft 365 Copilot, la licencia base (M365 E3/E5 o Business) y si existen SharePoint Advanced Management o Purview Suite. Anota solo totales comprados vs. asignados.',
        'En el menú izquierdo abre Informes > Uso (si no aparece, pulsa "Mostrar todo"). Entra a la tarjeta Microsoft 365 Copilot.',
        'Arriba a la derecha selecciona el periodo de 30 días.',
        'En las pestañas Preparación / Adopción observa el total de usuarios habilitados vs. usuarios activos y las aplicaciones con mayor actividad (Teams, Word, Outlook, Excel, PowerPoint, Copilot Chat).',
        'Si el botón Exportar CSV está restringido o incluye nombres personales, recorta únicamente las tarjetas agregadas superiores (Win + Shift + S) y pégalas aquí mismo con Ctrl + V.'
      ],
      quickFields: [
        { metric: 'Licencias Microsoft 365 Copilot (Totales / Asignadas)', placeholder: 'Ej. 50 compradas / 42 asignadas' },
        { metric: 'Licencia base y complementos (Purview / SAM / Entra P2)', placeholder: 'Ej. M365 E3 (180), sin SharePoint Advanced Management' },
        { metric: 'Usuarios activos de Copilot (ventana 30 días)', placeholder: 'Ej. 34 usuarios activos de 42 habilitados' },
        { metric: 'Aplicaciones con uso observable', placeholder: 'Ej. Teams (31), Outlook (24), Word (18), Copilot Chat (27)' }
      ]
    },
    B2: {
      portalLabel: 'Portal de Microsoft Purview (Auditoría)',
      portalUrl: 'https://purview.microsoft.com',
      routes: [
        'ES: Soluciones > Auditoría > Búsqueda',
        'EN: Solutions > Audit > Search'
      ],
      exactSteps: [
        'Abre purview.microsoft.com y entra a Soluciones > Auditoría. Si ves un cintillo indicando que la grabación de auditoría está desactivada, NO la actives: regístralo como hallazgo.',
        'En la tabla inferior "Búsquedas recientes", revisa primero si ya existe una búsqueda histórica de Copilot.',
        'Si tu alcance permite consultar lectura: en Tipos de registro (Record types) filtra por CopilotInteraction (o carga de trabajo AIApp) para los últimos 30 días.',
        'Registra únicamente conteos agregados: total de interacciones, aplicaciones host (AppHost) y si existen eventos con XPIADetected o JailbreakDetected. Jamás copies texto de prompts.',
        'Toma captura de la barra de filtros y del conteo de resultados (Win + Shift + S) y pégala a la derecha con Ctrl + V.'
      ],
      quickFields: [
        { metric: 'Estado de Auditoría Unificada en Purview', placeholder: 'Ej. Activa (retención estándar 180 días)' },
        { metric: 'Conteo total de eventos CopilotInteraction (30 días)', placeholder: 'Ej. 1,280 eventos registrados' },
        { metric: 'Aplicaciones (AppHost) y plugins observados', placeholder: 'Ej. Teams, Outlook, M365 Chat; 0 plugins externos' },
        { metric: 'Indicadores XPIADetected / JailbreakDetected', placeholder: 'Ej. 0 eventos detectados en el periodo' }
      ]
    },
    B3: {
      portalLabel: 'Microsoft Purview — DSPM for AI',
      portalUrl: 'https://purview.microsoft.com',
      routes: [
        'ES: Soluciones > DSPM para IA > Descripción general / Evaluaciones de datos',
        'EN: Solutions > DSPM for AI > Overview / Data assessments'
      ],
      exactSteps: [
        'En purview.microsoft.com abre Soluciones > DSPM for AI. IMPORTANTE: No pulses "Comenzar", "Crear políticas con un clic" ni lances evaluaciones nuevas.',
        'En Descripción general (Overview), revisa las gráficas ya generadas sobre actividad de IA e interacciones con etiquetas sensibles.',
        'En el menú izquierdo entra a Evaluaciones de datos (Data assessments) y revisa únicamente los reportes semanales que ya existan (cantidad de sitios con riesgo de sobreexposición).',
        'Entra a Recomendaciones (Recommendations) y anota cuántas políticas sugeridas por Microsoft aparecen completadas vs. pendientes.',
        'Como este panel es visual y no exporta todo a CSV, toma captura de Overview y Data assessments (Win + Shift + S) y pégalas con Ctrl + V.'
      ],
      quickFields: [
        { metric: 'Visibilidad del panel DSPM for AI', placeholder: 'Ej. Visible con datos parciales / Sin configurar' },
        { metric: 'Evaluaciones semanales previas existentes', placeholder: 'Ej. 0 evaluaciones previas (no se lanzaron nuevas)' },
        { metric: 'Sitios o interacciones con riesgo señalados por el panel', placeholder: 'Ej. 4 sitios destacados por compartición amplia' },
        { metric: 'Estado de recomendaciones predeterminadas en DSPM', placeholder: 'Ej. 1 de 6 políticas recomendadas activa' }
      ]
    },
    B4: {
      portalLabel: 'Centro de administración de SharePoint Online',
      portalUrl: 'https://admin.microsoft.com',
      routes: [
        'ES: Centros de admin > SharePoint > Directivas > Uso compartido  |  Informes > Gobernanza de acceso a datos',
        'EN: SharePoint admin center > Policies > Sharing  |  Reports > Data access governance'
      ],
      exactSteps: [
        'Desde admin.microsoft.com abre Centros de administración > SharePoint.',
        'Ve a Directivas > Uso compartido y revisa el nivel de las barras de SharePoint y OneDrive (Cualquiera, Invitados nuevos/existentes o Solo organización) y si los vínculos expiran.',
        'Ve a Informes > Gobernanza de acceso a datos (Data access governance). Revisa SOLO reportes ya existentes de vínculos "Cualquiera" y contenido compartido con "Todos excepto usuarios externos (EEEU)". No inicies informes nuevos.',
        'En Sitios > Sitios activos verifica si hay sitios críticos sin propietario o con grupos masivos (anótalos con códigos minimizados como SITE-01, SITE-02).',
        'Pega con Ctrl + V la captura de las barras de Uso compartido y del resumen DAG (o adjunta el CSV minimizado).'
      ],
      quickFields: [
        { metric: 'Nivel de uso compartido externo (SharePoint y OneDrive)', placeholder: 'Ej. Cualquiera (Anyone) sin expiración forzosa' },
        { metric: 'Reportes existentes en Data Access Governance (DAG)', placeholder: 'Ej. Sin licencia SAM / 8 sitios con enlaces EEEU' },
        { metric: 'Sitios con audiencia interna masiva o enlaces amplios', placeholder: 'Ej. 5 sitios identificados (SITE-01 a SITE-05)' },
        { metric: 'Sitios inactivos o sin propietario activo', placeholder: 'Ej. 2 sitios sin propietario (SITE-06, SITE-07)' }
      ]
    },
    B5: {
      portalLabel: 'Microsoft Purview — Information Protection y DLP',
      portalUrl: 'https://purview.microsoft.com',
      routes: [
        'ES: Soluciones > Protección de la información > Etiquetas  |  DLP > Directivas  |  Ciclo de vida > Retención',
        'EN: Information Protection > Labels  |  Data Loss Prevention > Policies  |  Data Lifecycle > Retention'
      ],
      exactSteps: [
        'En Purview abre Protección de la información > Etiquetas de confidencialidad: cuenta cuántas etiquetas existen, cuáles están publicadas y cuáles aplican Cifrado (Copilot hereda restricciones de cifrado). No abras archivos confidenciales.',
        'Abre Prevención de pérdida de datos (DLP) > Directivas: revisa cuántas políticas están Activadas vs. En simulación.',
        'Verifica en la columna de ubicaciones de DLP si alguna política incluye explícitamente "Microsoft 365 Copilot y Copilot Chat".',
        'Abre Administración del ciclo de vida de los datos > Directivas de retención y verifica si hay retención para chats de Copilot / Teams.',
        'Pega capturas de las tablas de Etiquetas y Políticas DLP con Ctrl + V.'
      ],
      quickFields: [
        { metric: 'Etiquetas de confidencialidad creadas y publicadas', placeholder: 'Ej. 4 etiquetas creadas, publicadas a todos los usuarios' },
        { metric: 'Etiquetas con cifrado habilitado', placeholder: 'Ej. Solo la etiqueta "Altamente Confidencial" cifra' },
        { metric: 'Políticas DLP activas y cobertura de ubicación Copilot', placeholder: 'Ej. 2 políticas activas (EXO/SPO); 0 cubren ubicación Copilot' },
        { metric: 'Políticas de retención para interacciones Copilot', placeholder: 'Ej. Sin política dedicada para interacciones IA' }
      ]
    },
    B6: {
      portalLabel: 'Centro de administración de Microsoft Entra',
      portalUrl: 'https://entra.microsoft.com',
      routes: [
        'ES: Protección > Acceso condicional > Directivas  |  Métodos de autenticación > Actividad  |  Roles y administradores',
        'EN: Protection > Conditional Access > Policies  |  Authentication methods > Activity  |  Roles & admins'
      ],
      exactSteps: [
        'Entra a entra.microsoft.com > Protección > Acceso condicional > Directivas. Cuenta cuántas políticas están Activadas (On), en Solo informe (Report-only) y cuántas tienen exclusiones.',
        'Entra a Protección > Métodos de autenticación > Actividad. Toma nota únicamente del porcentaje (%) global de usuarios registrados para MFA y sin contraseña (no exportes nombres ni correos).',
        'Entra a Identidad > Roles y administradores. Busca "Administrador global" y "Administrador de IA (AI Administrator)" y anota solo el número de cuentas asignadas.',
        'Pega captura de las gráficas agregadas de Actividad MFA y de la lista general de Acceso Condicional con Ctrl + V.'
      ],
      quickFields: [
        { metric: 'Directivas de Acceso Condicional (Activas / Report-only)', placeholder: 'Ej. 4 activas, 2 en Report-only, 1 con grupo excluido' },
        { metric: 'Cobertura agregada de MFA (%)', placeholder: 'Ej. 89% con MFA registrado, 12% resistente a phishing' },
        { metric: 'Conteo de roles (Global Admin vs. AI Administrator)', placeholder: 'Ej. Global Admin: 5 cuentas | AI Admin: 0 cuentas' },
        { metric: 'Licenciamiento de identidad observado (Entra P1 / P2)', placeholder: 'Ej. Entra ID P1 activo; sin políticas de riesgo P2' }
      ]
    },
    B7: {
      portalLabel: 'Microsoft 365 Admin Center — Agentes y Conectores',
      portalUrl: 'https://admin.microsoft.com',
      routes: [
        'ES: Copilot > Configuración / Conectores  |  Agentes > Todos los agentes (o Aplicaciones integradas)',
        'EN: Copilot > Settings / Connectors  |  Agents > All agents (or Settings > Integrated apps)'
      ],
      exactSteps: [
        'En admin.microsoft.com abre Copilot > Configuración (o Configuración > Búsqueda e inteligencia) y verifica si la búsqueda web pública en Copilot está habilitada o restringida.',
        'Entra a Agentes (o Configuración > Aplicaciones integradas) e inventaría cuántos agentes o extensiones de Copilot aparecen habilitados, su origen (Microsoft, Copilot Studio o Terceros) y alcance.',
        'Entra a Copilot > Conectores (o Búsqueda e inteligencia > Orígenes de datos) y anota los Microsoft Graph Connectors registrados, su estado y última sincronización (sin abrir el contenido indexado).',
        'Pega capturas del inventario de Agentes, Conectores y del control de Búsqueda Web con Ctrl + V.'
      ],
      quickFields: [
        { metric: 'Agentes y extensiones de Copilot habilitados', placeholder: 'Ej. 3 agentes internos Copilot Studio y 2 apps terceros' },
        { metric: 'Microsoft Graph Connectors registrados', placeholder: 'Ej. 1 conector activo (Confluence / ServiceNow)' },
        { metric: 'Configuración de búsqueda web pública en Copilot', placeholder: 'Ej. Habilitada por defecto para usuarios con licencia' },
        { metric: 'Control de publicación y consentimiento de agentes', placeholder: 'Ej. Requiere aprobación de admin / Abierto a usuarios' }
      ]
    }
  };

  const CERTAINTY_OPTIONS = ['Verificado', 'Declarado', 'Inferido', 'No sustentado', 'Contradicho', 'Sin evidencia'];
  const CLASSIFICATION_OPTIONS = ['Riesgo potencial', 'Exposición observada', 'Incidente confirmado', 'Pendiente de evidencia'];
  const IMPACT_OPTIONS = ['Alto', 'Medio', 'Bajo', 'Por determinar'];
  const PROB_OPTIONS = ['Alta', 'Media', 'Baja', 'Por determinar'];
  const HORIZON_OPTIONS = ['Inmediato', 'Corto plazo', 'Mediano plazo'];

  function statusLabel(code) {
    return STATUS_OPTIONS.find((s) => s.value === code)?.label || code || 'Sin evidencia';
  }

  function formatBytes(bytes) {
    const n = Number(bytes) || 0;
    if (n < 1024) return `${n} B`;
    if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
    return `${(n / (1024 * 1024)).toFixed(2)} MB`;
  }

  function isAttachmentImage(att) {
    if (!att) return false;
    if (att.isImage) return true;
    return /\.(png|jpe?g|webp|gif|bmp|svg)$/i.test(String(att.fileName || att.originalName || ''));
  }

  function getAttachmentUrl(assessmentId, folder, att) {
    if (att.embeddedDataUri) return att.embeddedDataUri;
    return `/api/ai/assessments/${encodeURIComponent(assessmentId)}/file/${encodeURIComponent(folder)}/${encodeURIComponent(att.fileName)}`;
  }

  // -------------------------------------------------------------------------
  // Etapa 0: Conmutador entre Assessment 365 y Assessment de IA
  // -------------------------------------------------------------------------
  function switchModule(modName) {
    aiState.activeModule = modName;
    document.querySelectorAll('#moduleSwitcher .module-switch-btn').forEach((b) => {
      b.classList.toggle('active', b.getAttribute('data-module') === modName);
    });

    const isAi = modName === 'ai';
    $('cloudNavTabs').style.display = isAi ? 'none' : 'flex';
    $('cloudModuleShell').style.display = isAi ? 'none' : 'block';
    $('aiNavTabs').style.display = isAi ? 'flex' : 'none';
    $('aiModuleShell').style.display = isAi ? 'block' : 'none';
    $('mainBrandTitle').textContent = isAi
      ? 'Compucad Assessment de IA · Copilot'
      : 'Compucad Assessment 365';

    if (!isAi) closeStepGuideModal();

    if (isAi) {
      refreshAiClients();
      refreshAiAssessmentsList();
    }
  }

  function switchAiView(viewName) {
    aiState.activeAiView = viewName;
    document.querySelectorAll('#aiNavTabs [data-ai-view]').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-ai-view') === viewName);
    });
    document.querySelectorAll('#aiMountContainer .ai-studio-view').forEach((sec) => {
      sec.classList.toggle('active', sec.id === `ai-view-${viewName}`);
    });

    if (typeof document !== 'undefined' && document.body) {
      document.body.classList.toggle('exec-subtab-active', aiState.activeModule === 'ai' && viewName === 'report');
    }

    if (viewName === 'evidences') renderEvidencesWorkspace();
    if (viewName === 'analysis') renderAnalysisWorkspace();
    if (viewName === 'report') renderReportWorkspace();
  }

  // -------------------------------------------------------------------------
  // Render base de las 5 vistas + Modales Flotantes (Guia Paso a Paso y Lightbox)
  // -------------------------------------------------------------------------
  function buildShellMarkup() {
    const mount = $('aiMountContainer');
    if (!mount) return;

    const foldersHtml = (aiState.meta?.folders || []).map((f) => `
      <div class="ai-folder-chip">
        <code>${esc(f.code)}</code>
        <span>${esc(f.description)}</span>
      </div>
    `).join('');

    mount.innerHTML = `
      <!-- VISTA 1: PREPARACION Y REGISTRO INICIAL -->
      <section id="ai-view-prep" class="ai-studio-view active">
        <div class="wizard-grid">
          <div class="wizard-steps-col">
            <div class="glass-panel step-section">
              <div class="step-header">
                <div class="step-title-group">
                  <div class="step-number">01</div>
                  <div>
                    <h2 class="step-title">Preparación, cliente y límites operativos</h2>
                    <p class="step-desc">Procedimiento operativo estricto de solo lectura para Seguridad y Gobierno de Microsoft 365 Copilot.</p>
                  </div>
                </div>
              </div>

              <div class="ai-limit-banner">
                <strong>Regla operativa (Sección 1)</strong>
                Evaluación estrictamente de solo lectura: no asigna roles, no activa auditoría, no inicia evaluaciones nuevas en Purview/DAG, no modifica políticas en producción y no extrae prompts ni contenido sensible.
              </div>

              <div class="form-row">
                <div class="field" id="aiClientSelectWrap" style="display:none;">
                  <label for="aiClientSelect">Cliente <span class="req-mark">(obligatorio)</span></label>
                  <select id="aiClientSelect" class="select"></select>
                </div>
                <div class="field" id="aiClientInputWrap">
                  <label for="aiClientNameInput" id="aiClientNameLabel">Nombre del cliente <span class="req-mark">(obligatorio)</span></label>
                  <input id="aiClientNameInput" class="input" type="text" placeholder="Ej. Compucad" autocomplete="off" />
                </div>
                <div class="field">
                  <label for="aiNameInput">Nombre del assessment de IA <span class="req-mark">(obligatorio)</span></label>
                  <input id="aiNameInput" class="input" type="text" placeholder="Ej. Gobierno M365 Copilot Q4" />
                </div>
                <div class="field">
                  <label for="aiLogoInput">Logo del cliente para portada (opcional)</label>
                  <input id="aiLogoInput" class="input" type="file" accept="image/*" style="padding:6px 10px;" />
                </div>
              </div>

              <div id="aiSimilarityAlert" class="similarity-alert">
                <div>
                  <div class="eyebrow" style="color:var(--accent);">Posible coincidencia de cliente</div>
                  <p id="aiSimilarityText" style="font-size:0.83rem;color:var(--text-main);margin-top:4px;"></p>
                </div>
                <div style="display:flex;gap:8px;flex-wrap:wrap;" id="aiSimilarityActions"></div>
              </div>

              <div class="form-row">
                <div class="field">
                  <label for="aiConsultantInput">Consultor responsable</label>
                  <input id="aiConsultantInput" class="input" type="text" value="Consultoría de Seguridad e IA — Compucad" />
                </div>
                <div class="field">
                  <label for="aiPeriodInput">Periodo de observación</label>
                  <input id="aiPeriodInput" class="input" type="text" value="Últimos 30 días" />
                </div>
                <div class="field">
                  <label for="aiTimezoneInput">Zona horaria</label>
                  <input id="aiTimezoneInput" class="input" type="text" value="America/Mexico_City (UTC-6)" />
                </div>
              </div>

              <div class="form-row">
                <div class="field">
                  <label for="aiRepoInput">Repositorio autorizado de evidencias</label>
                  <input id="aiRepoInput" class="input" type="text" value="Expediente local autorizado (evidencias minimizadas)" />
                </div>
                <div class="field">
                  <label for="aiExclusionsInput">Exclusiones declaradas</label>
                  <input id="aiExclusionsInput" class="input" type="text" value="Sin cambios en producción, sin elevación de roles, sin extracción de prompts ni PII." />
                </div>
              </div>

              <div style="margin-top:14px;">
                <div class="eyebrow" style="margin-bottom:8px;">Servicios incluidos en el alcance</div>
                <div style="display:flex;gap:8px;flex-wrap:wrap;">
                  <label class="checkbox-pill"><input type="checkbox" class="ai-srv-chk" value="Microsoft 365 Copilot" checked /> <span>Microsoft 365 Copilot</span></label>
                  <label class="checkbox-pill"><input type="checkbox" class="ai-srv-chk" value="Microsoft Purview" checked /> <span>Microsoft Purview (Audit / DSPM / DLP)</span></label>
                  <label class="checkbox-pill"><input type="checkbox" class="ai-srv-chk" value="SharePoint Online" checked /> <span>SharePoint Online / DAG</span></label>
                  <label class="checkbox-pill"><input type="checkbox" class="ai-srv-chk" value="Microsoft Entra ID" checked /> <span>Microsoft Entra ID</span></label>
                  <label class="checkbox-pill"><input type="checkbox" class="ai-srv-chk" value="Agentes y Conectores" checked /> <span>Agentes y Conectores</span></label>
                </div>
              </div>
            </div>

            <div class="glass-panel step-section">
              <div class="step-header">
                <div class="step-title-group">
                  <div class="step-number">02</div>
                  <div>
                    <h2 class="step-title">Modo de recopilación y acceso</h2>
                    <p class="step-desc">Elige recolección automática por API o abre el asistente flotante paso a paso para captura manual/visual.</p>
                  </div>
                </div>
              </div>

              <div class="platform-cards" id="aiConnModeCards" style="grid-template-columns:repeat(auto-fit,minmax(240px,1fr));">
                <div class="platform-card selected" data-ai-conn="readonly_api">
                  <div class="platform-tag">Híbrido recomendado</div>
                  <h3>Lectura automática Graph + Estación B1–B7</h3>
                  <p>Ejecuta consultas GET de solo lectura (licencias, auditoría existente, SharePoint, Purview, Entra y conectores) y complementa con capturas donde aplique.</p>
                </div>
                <div class="platform-card" data-ai-conn="documentary">
                  <div class="platform-tag">Guía interactiva paso a paso</div>
                  <h3>Modo guiado manual / visual (Sin conexión API)</h3>
                  <p>Abre directamente la ventana flotante con la ruta exacta de cada portal Microsoft para capturar indicadores y pegar capturas de pantalla (Ctrl + V) o CSV.</p>
                </div>
              </div>

              <div id="aiAuthControlsWrap" style="margin-top:16px;">
                <div class="auth-pills" id="aiAuthPills">
                  <button type="button" class="auth-pill selected" data-ai-auth="interactive">
                    <strong>Interactiva</strong><span>Cuenta nominativa</span>
                  </button>
                  <button type="button" class="auth-pill" data-ai-auth="devicecode">
                    <strong>Device code</strong><span>Código de navegador</span>
                  </button>
                  <button type="button" class="auth-pill" data-ai-auth="clientsecret">
                    <strong>Client secret</strong><span>App solo lectura</span>
                  </button>
                  <button type="button" class="auth-pill" data-ai-auth="certificate">
                    <strong>Certificado</strong><span>Archivo .pfx</span>
                  </button>
                </div>

                <div class="form-row">
                  <div class="field">
                    <label for="aiTenantInput">Tenant ID o dominio (opcional en interactiva)</label>
                    <input id="aiTenantInput" class="input" type="text" placeholder="contoso.onmicrosoft.com" />
                  </div>
                  <div class="field ai-auth-extra ai-auth-interactive">
                    <label for="aiUpnInput">Usuario nominativo sugerido (opcional)</label>
                    <input id="aiUpnInput" class="input" type="email" placeholder="lector.auditoria@cliente.com" />
                  </div>
                  <div class="field ai-auth-extra ai-auth-sp" style="display:none;">
                    <label for="aiAppIdInput">Application (client) ID</label>
                    <input id="aiAppIdInput" class="input" type="text" placeholder="00000000-0000-0000-0000-000000000000" />
                  </div>
                  <div class="field ai-auth-extra ai-auth-secret" style="display:none;">
                    <label for="aiSecretInput">Client secret</label>
                    <input id="aiSecretInput" class="input" type="password" />
                  </div>
                  <div class="field ai-auth-extra ai-auth-cert" style="display:none;">
                    <label for="aiCertPathInput">Ruta del certificado .pfx</label>
                    <input id="aiCertPathInput" class="input" type="text" placeholder="C:\\Certificados\\certificado.pfx" />
                  </div>
                  <div class="field ai-auth-extra ai-auth-cert" style="display:none;">
                    <label for="aiCertPassInput">Contraseña del certificado</label>
                    <input id="aiCertPassInput" class="input" type="password" />
                  </div>
                </div>
              </div>
            </div>

            <div class="glass-panel step-section">
              <div class="eyebrow">Estructura estandarizada del expediente (Sección 2)</div>
              <h3 class="step-title" style="margin-top:4px;">Carpetas creadas automáticamente por expediente</h3>
              <div class="ai-folder-grid">${foldersHtml}</div>
            </div>
          </div>

          <aside class="glass-panel summary-sticky">
            <div>
              <div class="eyebrow">Expediente de IA</div>
              <h3 class="step-title" style="margin-top:4px;">Resumen de preparación</h3>
            </div>
            <dl class="summary-list">
              <div><dt>Cliente</dt><dd id="aiSumClient">Pendiente</dd></div>
              <div><dt>Assessment</dt><dd id="aiSumTitle">Pendiente</dd></div>
              <div><dt>Modo</dt><dd id="aiSumMode">Lectura automática + Guiada</dd></div>
              <div><dt>Evidencias</dt><dd>Imágenes (Ctrl+V / PNG / JPG) y CSV</dd></div>
              <div><dt>Bloques</dt><dd>B1 a B7 (Evidencias E1–E7)</dd></div>
              <div><dt>Carpetas</dt><dd>00_Control a 09_Informe</dd></div>
            </dl>
            <button type="button" class="btn btn-primary btn-block" id="aiStartBtn">Crear expediente e iniciar</button>
            <button type="button" class="btn btn-ghost btn-block" id="aiPreviewGuideBtn">Explorar guía paso a paso (B1–B7)</button>
            <button type="button" class="btn btn-ghost btn-block" id="aiOpenDemoBtn">Ver expediente de demostración</button>
          </aside>
        </div>
      </section>

      <!-- VISTA 2: CONSOLA DE RECOLECCION DE SOLO LECTURA -->
      <section id="ai-view-console" class="ai-studio-view">
        <div class="glass-panel step-section">
          <div class="step-header">
            <div>
              <div class="eyebrow">Recolección de solo lectura</div>
              <h2 class="step-title" style="margin-top:4px;">Consultando estado observable de Microsoft 365 Copilot</h2>
              <p class="step-desc" id="aiConsoleStatus">Sin recolecciones activas.</p>
            </div>
            <div style="display:flex;gap:10px;flex-wrap:wrap;">
              <button type="button" class="btn btn-primary" id="aiGoEvidencesAfterRunBtn" style="display:none;">Continuar a Evidencias B1–B7</button>
              <button type="button" class="btn btn-danger" id="aiStopRunBtn" style="display:none;">Detener</button>
            </div>
          </div>

          <div id="aiDeviceCodeBanner" class="device-code-banner" style="display:none;">
            <div>
              <strong style="font-weight:600;">Autenticación con código de dispositivo</strong>
              <p class="step-desc">Ingresa este código en el portal de Microsoft con la cuenta de lectura asignada.</p>
            </div>
            <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap;">
              <span class="device-code-value" id="aiDeviceCodeValue">--------</span>
              <button type="button" class="btn btn-primary btn-sm" id="aiCopyDeviceCodeBtn">Copiar y abrir portal</button>
            </div>
          </div>

          <div class="console-box" id="aiConsoleBox">
            <div class="log-line studio">[AI-STUDIO] Configura los datos iniciales en "Preparación" para iniciar la recopilación de solo lectura.</div>
          </div>
        </div>
      </section>

      <!-- VISTA 3: ESTACION DE EVIDENCIAS B1 A B7 -->
      <section id="ai-view-evidences" class="ai-studio-view">
        <div id="aiEvidencesMount"></div>
      </section>

      <!-- VISTA 4: CONSOLIDACION, MATRIZ H-01..H-n, BITACORA, ANEXO B Y CHECKLIST -->
      <section id="ai-view-analysis" class="ai-studio-view">
        <div id="aiAnalysisMount"></div>
      </section>

      <!-- VISTA 5: INFORME EJECUTIVO DE GOBIERNO COPILOT + ZIP + HISTORIAL -->
      <section id="ai-view-report" class="ai-studio-view">
        <div id="aiReportMount"></div>
      </section>

      <!-- ===================================================================
           VENTANA FLOTANTE: GUIA EXACTA PASO A PASO Y CAPTURA VISUAL (B1-B7)
           =================================================================== -->
      <div class="ai-guide-backdrop no-print ai-no-print" id="aiStepGuideBackdrop">
        <div class="ai-guide-window" id="aiStepGuideWindow"></div>
      </div>

      <!-- VISOR FLOTANTE DE CAPTURAS EN TAMAÑO COMPLETO (LIGHTBOX) -->
      <div class="ai-lightbox-backdrop no-print ai-no-print" id="aiLightboxBackdrop">
        <div class="ai-lightbox-card">
          <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;">
            <strong id="aiLightboxTitle" style="font-size:0.86rem;color:#f6f3ee;">Vista previa de evidencia</strong>
            <button type="button" class="btn btn-ghost btn-sm" id="aiCloseLightboxBtn">Cerrar</button>
          </div>
          <img id="aiLightboxImg" src="" alt="Evidencia visual" />
          <div id="aiLightboxCaption" style="font-size:0.78rem;color:var(--text-muted);"></div>
        </div>
      </div>
    `;

    bindPrepEvents();
    bindGlobalGuideModalEvents();
  }

  // -------------------------------------------------------------------------
  // Visor Lightbox para ampliar imagenes de evidencia
  // -------------------------------------------------------------------------
  function openImageLightbox(src, title, caption) {
    $('aiLightboxTitle').textContent = title || 'Captura de evidencia';
    $('aiLightboxImg').src = src;
    $('aiLightboxCaption').textContent = caption || '';
    $('aiLightboxBackdrop').classList.add('open');
  }

  function closeImageLightbox() {
    $('aiLightboxBackdrop').classList.remove('open');
    $('aiLightboxImg').src = '';
  }

  // -------------------------------------------------------------------------
  // Subida Multiple de Imagenes (PNG/JPG/WEBP), Pegado Ctrl+V y CSV/PDF
  // -------------------------------------------------------------------------
  function readFileAsDataUrl(file) {
    return new Promise((resolve) => {
      if (!file) return resolve('');
      const r = new FileReader();
      r.onload = () => resolve(String(r.result || ''));
      r.onerror = () => resolve('');
      r.readAsDataURL(file);
    });
  }

  async function uploadFilesToBlock(blockId, fileList, noteText = '') {
    const cur = aiState.current;
    if (!cur || cur.isDemo) {
      alert('Para subir capturas o archivos, primero crea un expediente del cliente en "Preparación".');
      return;
    }
    const files = Array.from(fileList || []).filter(Boolean);
    if (!files.length) return;

    if (aiState.dirty) {
      await saveCurrentAssessment(true);
    }

    for (const file of files) {
      const b64 = await readFileAsDataUrl(file);
      const isImg = (file.type || '').startsWith('image/') || /\.(png|jpe?g|webp|gif|bmp|svg)$/i.test(file.name || '');
      const cleanName = file.name && file.name !== 'image.png'
        ? file.name
        : `captura_${blockId}_${new Date().toISOString().slice(11, 19).replace(/:/g, '-')}.png`;

      const autoNote = noteText.trim() || (isImg
        ? `Captura visual registrada (${cleanName}) en sustitución o respaldo de exportación`
        : `Archivo de evidencia registrado (${cleanName})`);

      const res = await fetch(`/api/ai/assessments/${encodeURIComponent(cur.id)}/evidence-file`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          blockId,
          fileName: cleanName,
          base64Data: b64,
          note: autoNote
        })
      });
      const out = await res.json();
      if (!res.ok) {
        alert(out.error || `Error al subir ${cleanName}`);
        break;
      }
      aiState.current = out;
    }

    if (aiState.activeAiView === 'evidences') renderEvidencesWorkspace();
    if (aiState.guideOpen) renderStepGuideModal();
  }

  async function deleteAttachmentFromBlock(blockId, fileName) {
    const cur = aiState.current;
    if (!cur || cur.isDemo) return;
    const res = await fetch(`/api/ai/assessments/${encodeURIComponent(cur.id)}/evidence-file`, {
      method: 'DELETE',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ blockId, fileName })
    });
    const out = await res.json();
    if (!res.ok) {
      alert(out.error || 'No se pudo eliminar el adjunto.');
      return;
    }
    aiState.current = out;
    if (aiState.activeAiView === 'evidences') renderEvidencesWorkspace();
    if (aiState.guideOpen) renderStepGuideModal();
  }

  function renderAttachmentsGalleryHtml(cur, block) {
    const list = block.attachments || [];
    if (!list.length) {
      return `<div style="font-size:0.78rem;color:var(--text-dim);margin-top:8px;">Aún no hay capturas ni archivos adjuntos en <code>${esc(block.folder)}</code> (solo <code>evidencia_${esc(block.evidenceId)}.json</code>).</div>`;
    }

    return `
      <div class="ai-thumb-grid">
        ${list.map((att) => {
          const isImg = isAttachmentImage(att);
          const fileUrl = getAttachmentUrl(cur.id, block.folder, att);
          const extLabel = (att.originalName || att.fileName || 'FILE').split('.').pop().toUpperCase().slice(0, 5);
          return `
            <div class="ai-thumb-card">
              <div class="ai-thumb-preview" ${isImg
                ? `data-zoom-src="${esc(fileUrl)}" data-zoom-title="${esc(block.blockId)} · ${esc(att.originalName || att.fileName)}" data-zoom-note="${esc(att.note || '')}"`
                : `onclick="window.open('${esc(fileUrl)}', '_blank')"`
              }>
                ${isImg
                  ? `<img src="${esc(fileUrl)}" alt="${esc(att.originalName || att.fileName)}" loading="lazy" />`
                  : `<span class="ai-thumb-filebadge">${esc(extLabel)}</span>`
                }
              </div>
              <div class="ai-thumb-meta">
                <div class="ai-thumb-name" title="${esc(att.originalName || att.fileName)}">${esc(att.originalName || att.fileName)}</div>
                <div style="display:flex;align-items:center;justify-content:space-between;gap:4px;">
                  <span>${formatBytes(att.sizeBytes)}</span>
                  ${!cur.isDemo ? `<button type="button" class="btn btn-ghost btn-sm" style="padding:2px 7px;font-size:0.69rem;" data-del-att="${esc(block.blockId)}::${esc(att.fileName)}">Quitar</button>` : ''}
                </div>
              </div>
            </div>
          `;
        }).join('')}
      </div>
    `;
  }

  function bindGalleryEvents(rootEl) {
    rootEl.querySelectorAll('[data-zoom-src]').forEach((el) => {
      el.addEventListener('click', () => {
        openImageLightbox(
          el.getAttribute('data-zoom-src'),
          el.getAttribute('data-zoom-title'),
          el.getAttribute('data-zoom-note')
        );
      });
    });

    rootEl.querySelectorAll('[data-del-att]').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const [bId, fName] = btn.getAttribute('data-del-att').split('::');
        deleteAttachmentFromBlock(bId, fName);
      });
    });
  }

  // -------------------------------------------------------------------------
  // Ventana Flotante Interactiva: Guia Exacta Paso a Paso (B1 a B7)
  // -------------------------------------------------------------------------
  function openStepGuideModal(blockId = 'B1') {
    aiState.guideBlockId = blockId || 'B1';
    aiState.guideOpen = true;
    $('aiStepGuideBackdrop').classList.add('open');
    renderStepGuideModal();
  }

  function closeStepGuideModal() {
    aiState.guideOpen = false;
    const bd = $('aiStepGuideBackdrop');
    if (bd) bd.classList.remove('open');
  }

  function dotClassForStatus(st) {
    if (st === 'disponible') return 'done';
    if (st === 'parcial') return 'partial';
    if (st === 'no_accesible' || st === 'licencia_por_verificar') return 'blocked';
    return '';
  }

  function renderStepGuideModal() {
    const win = $('aiStepGuideWindow');
    if (!win) return;

    const cur = aiState.current;
    const blockIds = ['B1', 'B2', 'B3', 'B4', 'B5', 'B6', 'B7'];
    const currentIdx = Math.max(0, blockIds.indexOf(aiState.guideBlockId));
    const bId = blockIds[currentIdx];
    const guide = EXACT_BLOCK_GUIDES[bId] || EXACT_BLOCK_GUIDES.B1;
    const block = (cur?.blocks || []).find((x) => x.blockId === bId) || {
      blockId: bId,
      evidenceId: `E${currentIdx + 1}`,
      folder: `0${currentIdx + 1}_Evidencia`,
      title: bId,
      interpretationLimit: '',
      status: 'sin_evidencia',
      autoSummary: [],
      attachments: [],
      limitations: '',
      consultantNotes: ''
    };
    const readOnlyDemo = !cur || Boolean(cur.isDemo);

    // Mapear valores ya guardados para prellenar los campos guiados
    const existingMetricMap = new Map((block.autoSummary || []).map((m) => [m.metric, m.value]));

    win.innerHTML = `
      <div class="ai-guide-header">
        <div>
          <div class="eyebrow">Guía operativa paso a paso · Captura manual y visual</div>
          <h3 class="step-title" style="margin-top:2px;font-size:1.06rem;">
            ${esc(block.blockId)} (${esc(block.evidenceId)}) — ${esc(block.title)}
            <span class="pill-badge" style="margin-left:8px;">Carpeta <code>${esc(block.folder)}</code></span>
          </h3>
        </div>
        <div style="display:flex;align-items:center;gap:10px;">
          <span class="ai-status-pill ai-st-${esc(block.status)}">${esc(statusLabel(block.status))}</span>
          <button type="button" class="btn btn-ghost btn-sm" id="aiCloseGuideBtn">Cerrar ventana</button>
        </div>
      </div>

      <div class="ai-guide-stepper">
        ${blockIds.map((id) => {
          const blkObj = (cur?.blocks || []).find((x) => x.blockId === id);
          const dCls = dotClassForStatus(blkObj?.status);
          return `
            <button type="button" class="ai-step-tab ${id === bId ? 'active' : ''}" data-guide-tab="${id}">
              <i class="ai-step-dot ${dCls}"></i>
              <span>${id}</span>
            </button>
          `;
        }).join('')}
      </div>

      <div class="ai-guide-body">
        <!-- COLUMNA IZQUIERDA: DONDE SACAR LA INFORMACION PASO A PASO -->
        <div>
          <div class="ai-portal-box">
            <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;">
              <div>
                <div class="eyebrow">Portal oficial Microsoft</div>
                <strong style="font-size:0.9rem;color:#f6f3ee;">${esc(guide.portalLabel)}</strong>
              </div>
              <a href="${esc(guide.portalUrl)}" target="_blank" rel="noopener noreferrer" class="btn btn-primary btn-sm">
                Abrir ${esc(guide.portalUrl.replace('https://', ''))} &nearr;
              </a>
            </div>
            <div class="ai-portal-route-line">
              ${guide.routes.map((r) => `<div>${esc(r)}</div>`).join('')}
            </div>
          </div>

          <div class="eyebrow">Instrucciones exactas de consulta (Solo lectura)</div>
          <div class="ai-exact-steps">
            ${guide.exactSteps.map((stepTxt, sIdx) => `
              <div class="ai-exact-step">
                <span class="ai-exact-step-num">${sIdx + 1}</span>
                <div>${esc(stepTxt)}</div>
              </div>
            `).join('')}
          </div>

          ${block.interpretationLimit ? `
            <div class="ai-limit-banner">
              <strong>Límite de interpretación (${esc(block.blockId)})</strong>
              ${esc(block.interpretationLimit)}
            </div>
          ` : ''}

          ${!readOnlyDemo ? `
            <div style="margin-top:14px;">
              <div class="eyebrow" style="margin-bottom:7px;">Atajos rápidos si encuentras un bloqueo (Sección 4)</div>
              <div style="display:flex;gap:7px;flex-wrap:wrap;">
                <button type="button" class="btn btn-ghost btn-sm" data-quick-block="no_accesible">Acceso denegado (403)</button>
                <button type="button" class="btn btn-ghost btn-sm" data-quick-block="licencia_por_verificar">No aparece / Licencia por verificar</button>
                <button type="button" class="btn btn-ghost btn-sm" data-quick-block="sin_evidencia">Sin reportes previos</button>
              </div>
            </div>
          ` : ''}
        </div>

        <!-- COLUMNA DERECHA: CAPTURA RAPIDA DE DATOS E IMAGENES (CTRL+V / DRAG & DROP) -->
        <div>
          ${readOnlyDemo ? `
            <div class="ai-limit-banner" style="margin-top:0;">
              <strong>Modo consulta (Expediente Demo)</strong>
              Estás viendo la guía interactiva sobre el expediente de demostración. Crea un expediente real en "Preparación" para guardar indicadores y pegar o subir tus propias imágenes.
            </div>
          ` : ''}

          <div class="glass-card" style="padding:14px 16px;margin-bottom:14px;">
            <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:10px;">
              <span class="eyebrow">1. Datos clave a anotar en ${esc(block.evidenceId)}</span>
              <select class="select" id="aiModalStatusSelect" style="padding:4px 8px;font-size:0.77rem;" ${readOnlyDemo ? 'disabled' : ''}>
                ${STATUS_OPTIONS.map((opt) => `<option value="${opt.value}" ${block.status === opt.value ? 'selected' : ''}>${esc(opt.label)}</option>`).join('')}
              </select>
            </div>

            <div style="display:flex;flex-direction:column;gap:9px;">
              ${guide.quickFields.map((qf, qIdx) => `
                <div class="field">
                  <label style="font-size:0.75rem;">${esc(qf.metric)}</label>
                  <input type="text" class="input ai-guided-qf" data-qf-metric="${esc(qf.metric)}" data-qf-idx="${qIdx}"
                    placeholder="${esc(qf.placeholder)}"
                    value="${esc(existingMetricMap.get(qf.metric) || '')}"
                    ${readOnlyDemo ? 'disabled' : ''} />
                </div>
              `).join('')}

              <div class="field">
                <label style="font-size:0.75rem;">Limitaciones o notas del consultor</label>
                <textarea class="textarea-input" id="aiModalNotesInput" style="min-height:50px;"
                  placeholder="Ej. Se validó en pantalla sin permiso de exportación CSV; se adjunta captura."
                  ${readOnlyDemo ? 'disabled' : ''}>${esc(block.consultantNotes || '')}</textarea>
              </div>
            </div>

            ${!readOnlyDemo ? `
              <div style="display:flex;justify-content:flex-end;margin-top:10px;">
                <button type="button" class="btn btn-primary btn-sm" id="aiSaveGuidedMetricsBtn">Guardar datos en ${esc(block.evidenceId)}</button>
              </div>
            ` : ''}
          </div>

          <!-- ZONA DE IMAGENES (CTRL+V / DRAG & DROP) Y CSV -->
          <div class="glass-card" style="padding:14px 16px;">
            <div class="eyebrow" style="margin-bottom:8px;">2. Evidencia visual (Imágenes) o exportación CSV</div>

            ${!readOnlyDemo ? `
              <div class="field" style="margin-bottom:8px;">
                <input type="text" class="input" id="aiModalAttNote" placeholder="Descripción opcional para la bitácora (ej. Captura panel DSPM 30 días)" />
              </div>

              <div class="ai-dropzone" id="aiModalDropzone">
                <div class="ai-dropzone-title">Haz clic, arrastra imágenes/CSV o presiona <code>Ctrl + V</code> para pegar captura</div>
                <div class="ai-dropzone-sub">Soporta capturas de pantalla (.PNG, .JPG, .WEBP) cuando no es posible exportar .CSV, además de .CSV y .PDF</div>
                <input type="file" id="aiModalFileInput" multiple accept="image/*,.csv,.pdf,.txt,.json" style="display:none;" />
              </div>
            ` : ''}

            ${cur ? renderAttachmentsGalleryHtml(cur, block) : ''}
          </div>
        </div>
      </div>

      <div class="ai-guide-footer">
        <button type="button" class="btn btn-ghost btn-sm" id="aiPrevGuideBlockBtn" ${currentIdx === 0 ? 'disabled' : ''}>
          &larr; Bloque anterior
        </button>
        <span style="font-size:0.78rem;color:var(--text-muted);">
          Bloque ${currentIdx + 1} de 7 · Las imágenes se guardan en <code>${esc(block.folder)}</code> y se incluyen en el ZIP e Informe Ejecutivo
        </span>
        <button type="button" class="btn btn-primary btn-sm" id="aiNextGuideBlockBtn">
          ${currentIdx < 6 ? `Siguiente: ${blockIds[currentIdx + 1]} &rarr;` : 'Finalizar guía e ir a Matriz H-01 &rarr;'}
        </button>
      </div>
    `;

    win.querySelector('#aiCloseGuideBtn').addEventListener('click', closeStepGuideModal);

    win.querySelectorAll('[data-guide-tab]').forEach((tab) => {
      tab.addEventListener('click', () => {
        aiState.guideBlockId = tab.getAttribute('data-guide-tab');
        renderStepGuideModal();
      });
    });

    win.querySelector('#aiPrevGuideBlockBtn').addEventListener('click', () => {
      if (currentIdx > 0) {
        aiState.guideBlockId = blockIds[currentIdx - 1];
        renderStepGuideModal();
      }
    });

    win.querySelector('#aiNextGuideBlockBtn').addEventListener('click', async () => {
      if (!readOnlyDemo) await persistGuidedFieldsFromModal(bId, true);
      if (currentIdx < 6) {
        aiState.guideBlockId = blockIds[currentIdx + 1];
        renderStepGuideModal();
      } else {
        closeStepGuideModal();
        switchAiView('analysis');
      }
    });

    if (!readOnlyDemo) {
      win.querySelector('#aiModalStatusSelect').addEventListener('change', async (e) => {
        block.status = e.target.value;
        await saveCurrentAssessment(true);
        if (aiState.activeAiView === 'evidences') renderEvidencesWorkspace();
        renderStepGuideModal();
      });

      win.querySelector('#aiSaveGuidedMetricsBtn').addEventListener('click', async (e) => {
        const btn = e.currentTarget;
        await persistGuidedFieldsFromModal(bId, false);
        btn.textContent = 'Guardado en expediente';
        setTimeout(() => {
          if (aiState.guideOpen) renderStepGuideModal();
        }, 900);
      });

      win.querySelectorAll('[data-quick-block]').forEach((qBtn) => {
        qBtn.addEventListener('click', async () => {
          const code = qBtn.getAttribute('data-quick-block');
          block.status = code;
          if (code === 'no_accesible') {
            block.limitations = `Acceso denegado (403) en ${guide.portalLabel} con el rol actual. Conforme a la Sección 4, no se solicitó elevación de privilegios.`;
          } else if (code === 'licencia_por_verificar') {
            block.limitations = `Función o vista ausente en ${guide.portalLabel}; marcado como "No disponible / licencia por verificar" sin inferir ausencia de control.`;
          } else if (code === 'sin_evidencia') {
            block.limitations = `No existen reportes previos generados en ${guide.portalLabel}; conforme al procedimiento de solo lectura no se lanzaron análisis nuevos.`;
          }
          cur.bitacora = cur.bitacora || [];
          cur.bitacora.push({
            timestamp: `${new Date().toISOString().replace('T', ' ').slice(0, 16)} (${cur.timezone || 'Local'})`,
            block: block.blockId,
            portalFilter: guide.portalLabel,
            evidence: block.evidenceId,
            observation: block.limitations
          });
          await saveCurrentAssessment(true);
          if (aiState.activeAiView === 'evidences') renderEvidencesWorkspace();
          renderStepGuideModal();
        });
      });

      const dz = win.querySelector('#aiModalDropzone');
      const fInp = win.querySelector('#aiModalFileInput');
      const noteInp = win.querySelector('#aiModalAttNote');

      dz.addEventListener('click', () => fInp.click());
      fInp.addEventListener('change', () => {
        if (fInp.files?.length) uploadFilesToBlock(bId, fInp.files, noteInp.value);
      });

      dz.addEventListener('dragover', (ev) => {
        ev.preventDefault();
        dz.classList.add('dragover');
      });
      dz.addEventListener('dragleave', () => dz.classList.remove('dragover'));
      dz.addEventListener('drop', (ev) => {
        ev.preventDefault();
        dz.classList.remove('dragover');
        if (ev.dataTransfer?.files?.length) {
          uploadFilesToBlock(bId, ev.dataTransfer.files, noteInp.value);
        }
      });
    }

    bindGalleryEvents(win);
  }

  async function persistGuidedFieldsFromModal(blockId, silent = true) {
    const cur = aiState.current;
    if (!cur || cur.isDemo) return;
    const block = (cur.blocks || []).find((x) => x.blockId === blockId);
    if (!block) return;

    const guide = EXACT_BLOCK_GUIDES[blockId];
    const win = $('aiStepGuideWindow');
    if (!win) return;

    const guidedNames = new Set((guide?.quickFields || []).map((q) => q.metric));
    const preservedOtherMetrics = (block.autoSummary || []).filter((m) => !guidedNames.has(m.metric));

    const newGuidedMetrics = [];
    win.querySelectorAll('.ai-guided-qf').forEach((inp) => {
      const val = inp.value.trim();
      const metricName = inp.getAttribute('data-qf-metric');
      if (val) {
        newGuidedMetrics.push({
          metric: metricName,
          value: val,
          source: `Captura guiada (${guide?.portalLabel || block.portalRoute})`
        });
      }
    });

    block.autoSummary = [...preservedOtherMetrics, ...newGuidedMetrics];
    const notesEl = win.querySelector('#aiModalNotesInput');
    if (notesEl) block.consultantNotes = notesEl.value.trim();

    const stEl = win.querySelector('#aiModalStatusSelect');
    if (stEl) block.status = stEl.value;
    if (newGuidedMetrics.length > 0 && block.status === 'sin_evidencia') {
      block.status = 'disponible';
    }

    await saveCurrentAssessment(silent);
    if (aiState.activeAiView === 'evidences') renderEvidencesWorkspace();
  }

  function bindGlobalGuideModalEvents() {
    $('aiStepGuideBackdrop').addEventListener('click', (e) => {
      if (e.target.id === 'aiStepGuideBackdrop') closeStepGuideModal();
    });

    $('aiCloseLightboxBtn').addEventListener('click', closeImageLightbox);
    $('aiLightboxBackdrop').addEventListener('click', (e) => {
      if (e.target.id === 'aiLightboxBackdrop') closeImageLightbox();
    });

    // Soporte global de Ctrl + V para pegar capturas de pantalla directamente en la ventana flotante
    window.addEventListener('paste', (ev) => {
      if (!aiState.guideOpen || aiState.activeModule !== 'ai') return;
      const items = ev.clipboardData?.items;
      if (!items) return;
      const imageFiles = [];
      for (const item of items) {
        if (item.kind === 'file' && item.type.startsWith('image/')) {
          const f = item.getAsFile();
          if (f) imageFiles.push(f);
        }
      }
      if (imageFiles.length > 0) {
        ev.preventDefault();
        const noteEl = document.getElementById('aiModalAttNote');
        uploadFilesToBlock(aiState.guideBlockId, imageFiles, noteEl ? noteEl.value : '');
      }
    });

    window.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape') {
        if ($('aiLightboxBackdrop')?.classList.contains('open')) closeImageLightbox();
        else if (aiState.guideOpen) closeStepGuideModal();
      }
    });
  }

  // -------------------------------------------------------------------------
  // Gestion de Clientes compartida con detector de similitud
  // -------------------------------------------------------------------------
  async function refreshAiClients(preferredId = null) {
    try {
      const res = await fetch('/api/clients');
      const data = await res.json();
      aiState.clients = data.clients || [];
    } catch {
      aiState.clients = [];
    }
    renderAiClientSelector(preferredId);
  }

  function renderAiClientSelector(preferredId = null) {
    const selWrap = $('aiClientSelectWrap');
    const inpWrap = $('aiClientInputWrap');
    const sel = $('aiClientSelect');
    if (!sel) return;

    const list = aiState.clients;
    if (!list.length) {
      selWrap.style.display = 'none';
      inpWrap.style.display = 'flex';
    } else {
      selWrap.style.display = 'flex';
      const prev = preferredId || sel.value;
      sel.innerHTML = [
        ...list.map((c) => `<option value="${esc(c.id)}">${esc(c.name)}</option>`),
        `<option value="__new__">+ Registrar nuevo cliente...</option>`
      ].join('');
      sel.value = prev && (prev === '__new__' || list.some((c) => c.id === prev)) ? prev : list[0].id;
      inpWrap.style.display = sel.value === '__new__' ? 'flex' : 'none';
    }
    updatePrepSummary();
  }

  function getSelectedPrepClient() {
    const sel = $('aiClientSelect');
    if (aiState.clients.length > 0 && sel && sel.value !== '__new__') {
      const found = aiState.clients.find((c) => c.id === sel.value);
      return { clientId: sel.value, clientName: found ? found.name : '', forceNewClient: false };
    }
    const typed = ($('aiClientNameInput')?.value || '').trim();
    return {
      clientId: null,
      clientName: typed,
      forceNewClient: aiState.confirmedNewClientName.toLowerCase() === typed.toLowerCase() && typed.length > 0
    };
  }

  function updatePrepSummary() {
    const cli = getSelectedPrepClient();
    const title = ($('aiNameInput')?.value || '').trim();
    if ($('aiSumClient')) $('aiSumClient').textContent = cli.clientName || 'Sin especificar';
    if ($('aiSumTitle')) $('aiSumTitle').textContent = title || 'Sin asignar';
    if ($('aiSumMode')) {
      $('aiSumMode').textContent = aiState.connectionMode === 'documentary'
        ? 'Asistente paso a paso (Manual / Visual)'
        : `Lectura Graph (${aiState.authMode}) + Asistente`;
    }
  }

  function bindPrepEvents() {
    $('aiClientSelect').addEventListener('change', (e) => {
      const isNew = e.target.value === '__new__';
      $('aiClientInputWrap').style.display = isNew ? 'flex' : 'none';
      if (!isNew) $('aiSimilarityAlert').classList.remove('visible');
      updatePrepSummary();
    });

    let simTimer = null;
    $('aiClientNameInput').addEventListener('input', () => {
      aiState.confirmedNewClientName = '';
      updatePrepSummary();
      clearTimeout(simTimer);
      simTimer = setTimeout(async () => {
        const val = $('aiClientNameInput').value.trim();
        const alertBox = $('aiSimilarityAlert');
        if (val.length < 3 || !aiState.clients.length) {
          alertBox.classList.remove('visible');
          return;
        }
        try {
          const res = await fetch('/api/clients/check', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ name: val })
          });
          const data = await res.json();
          if (data.exactMatch) {
            $('aiSimilarityText').innerHTML = `El cliente <strong>"${esc(data.exactMatch.name)}"</strong> ya existe.`;
            $('aiSimilarityActions').innerHTML = `<button type="button" class="btn btn-primary btn-sm" id="aiUseExactCli">Usar "${esc(data.exactMatch.name)}"</button>`;
            alertBox.classList.add('visible');
            $('aiUseExactCli').onclick = () => {
              alertBox.classList.remove('visible');
              $('aiClientNameInput').value = '';
              renderAiClientSelector(data.exactMatch.id);
            };
          } else if (data.similarMatches?.length) {
            const best = data.similarMatches[0].client;
            $('aiSimilarityText').innerHTML = `Ya existe <strong>"${esc(best.name)}"</strong>, muy parecido a <strong>"${esc(val)}"</strong>. ¿Es el mismo cliente?`;
            $('aiSimilarityActions').innerHTML = `
              <button type="button" class="btn btn-primary btn-sm" id="aiSimUseBtn">Sí, usar "${esc(best.name)}"</button>
              <button type="button" class="btn btn-ghost btn-sm" id="aiSimNewBtn">No, crear "${esc(val)}"</button>
            `;
            alertBox.classList.add('visible');
            $('aiSimUseBtn').onclick = () => {
              alertBox.classList.remove('visible');
              $('aiClientNameInput').value = '';
              renderAiClientSelector(best.id);
            };
            $('aiSimNewBtn').onclick = () => {
              aiState.confirmedNewClientName = val;
              alertBox.classList.remove('visible');
            };
          } else {
            alertBox.classList.remove('visible');
          }
        } catch {
          // Ignorar fallo temporal
        }
      }, 260);
    });

    $('aiNameInput').addEventListener('input', updatePrepSummary);

    document.querySelectorAll('#aiConnModeCards .platform-card').forEach((card) => {
      card.addEventListener('click', () => {
        document.querySelectorAll('#aiConnModeCards .platform-card').forEach((c) => c.classList.remove('selected'));
        card.classList.add('selected');
        aiState.connectionMode = card.getAttribute('data-ai-conn');
        $('aiAuthControlsWrap').style.display = aiState.connectionMode === 'readonly_api' ? 'block' : 'none';
        updatePrepSummary();
      });
    });

    document.querySelectorAll('#aiAuthPills .auth-pill').forEach((pill) => {
      pill.addEventListener('click', () => {
        document.querySelectorAll('#aiAuthPills .auth-pill').forEach((p) => p.classList.remove('selected'));
        pill.classList.add('selected');
        aiState.authMode = pill.getAttribute('data-ai-auth');
        document.querySelectorAll('.ai-auth-extra').forEach((el) => (el.style.display = 'none'));
        if (aiState.authMode === 'interactive') {
          document.querySelectorAll('.ai-auth-interactive').forEach((el) => (el.style.display = 'flex'));
        } else if (aiState.authMode === 'clientsecret') {
          document.querySelectorAll('.ai-auth-sp, .ai-auth-secret').forEach((el) => (el.style.display = 'flex'));
        } else if (aiState.authMode === 'certificate') {
          document.querySelectorAll('.ai-auth-sp, .ai-auth-cert').forEach((el) => (el.style.display = 'flex'));
        }
        updatePrepSummary();
      });
    });

    $('aiPreviewGuideBtn').addEventListener('click', () => {
      openStepGuideModal('B1');
    });

    $('aiOpenDemoBtn').addEventListener('click', async () => {
      await loadAiAssessment('demo-ai-copilot-contoso');
      switchAiView('evidences');
    });

    $('aiStartBtn').addEventListener('click', startNewAiAssessment);
    $('aiStopRunBtn').addEventListener('click', () => fetch('/api/ai/assessments/stop', { method: 'POST' }));
  }

  async function startNewAiAssessment() {
    const cli = getSelectedPrepClient();
    const name = $('aiNameInput').value.trim();
    if (!cli.clientName) {
      alert('Ingresa o selecciona el nombre del cliente antes de iniciar.');
      $('aiClientNameInput').focus();
      return;
    }
    if (!name) {
      alert('Asigna un nombre al assessment de IA antes de iniciar.');
      $('aiNameInput').focus();
      return;
    }

    if (
      aiState.connectionMode === 'readonly_api' &&
      (aiState.authMode === 'clientsecret' || aiState.authMode === 'certificate') &&
      (!$('aiTenantInput').value.trim() || !$('aiAppIdInput').value.trim())
    ) {
      alert('Para usar Service Principal de lectura ingresa el Tenant ID y el Application (client) ID.');
      return;
    }

    const logoDataUri = await readFileAsDataUrl($('aiLogoInput').files?.[0] || null);
    const includedServices = [...document.querySelectorAll('.ai-srv-chk:checked')].map((c) => c.value);

    const payload = {
      clientId: cli.clientId,
      clientName: cli.clientName,
      forceNewClient: cli.forceNewClient,
      clientLogo: logoDataUri || undefined,
      name,
      consultantName: $('aiConsultantInput').value.trim(),
      observationPeriod: $('aiPeriodInput').value.trim(),
      timezone: $('aiTimezoneInput').value.trim(),
      authorizedRepo: $('aiRepoInput').value.trim(),
      exclusions: $('aiExclusionsInput').value.trim(),
      includedServices,
      connectionMode: aiState.connectionMode,
      authMode: aiState.authMode,
      tenantId: $('aiTenantInput').value.trim(),
      userPrincipalName: $('aiUpnInput').value.trim(),
      appClientId: $('aiAppIdInput').value.trim(),
      clientSecret: $('aiSecretInput').value,
      certificatePath: $('aiCertPathInput').value.trim(),
      certificatePassword: $('aiCertPassInput').value
    };

    const res = await fetch('/api/ai/assessments/start', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    const out = await res.json();

    if (res.status === 409 && out.needsClientConfirmation) {
      const best = out.similarMatches[0];
      $('aiSimilarityText').innerHTML = `Ya existe el cliente <strong>"${esc(best.name)}"</strong>, similar a <strong>"${esc(out.proposedName)}"</strong>. Confirma antes de crear el expediente:`;
      $('aiSimilarityActions').innerHTML = `
        <button type="button" class="btn btn-primary btn-sm" id="aiConfirmSameBtn">Usar "${esc(best.name)}"</button>
        <button type="button" class="btn btn-ghost btn-sm" id="aiConfirmDiffBtn">Crear "${esc(out.proposedName)}"</button>
      `;
      $('aiSimilarityAlert').classList.add('visible');
      $('aiConfirmSameBtn').onclick = () => {
        $('aiSimilarityAlert').classList.remove('visible');
        $('aiClientNameInput').value = '';
        renderAiClientSelector(best.id);
        startNewAiAssessment();
      };
      $('aiConfirmDiffBtn').onclick = () => {
        $('aiSimilarityAlert').classList.remove('visible');
        aiState.confirmedNewClientName = out.proposedName;
        startNewAiAssessment();
      };
      return;
    }

    if (!res.ok) {
      alert(out.error || 'No se pudo iniciar el expediente de IA.');
      return;
    }

    await refreshAiClients(cli.clientId || null);
    await refreshAiAssessmentsList();

    if (out.mode === 'documentary') {
      await loadAiAssessment(out.assessmentId);
      switchAiView('evidences');
      // Abrir directamente la ventana flotante paso a paso en B1 para guiar toda la captura
      openStepGuideModal('B1');
    } else {
      switchAiView('console');
    }
  }

  // -------------------------------------------------------------------------
  // Streaming SSE de ejecucion de solo lectura (/api/ai/stream)
  // -------------------------------------------------------------------------
  function appendAiConsoleLine(text) {
    const box = $('aiConsoleBox');
    if (!box) return;
    const div = document.createElement('div');
    let cls = 'log-line';
    if (text.includes('[ERROR]')) cls += ' err';
    else if (text.includes('[WARN]')) cls += ' warn';
    else if (text.includes('[AI-STUDIO]')) cls += ' studio';
    div.className = cls;
    div.textContent = text;
    box.appendChild(div);
    box.scrollTop = box.scrollHeight;
  }

  function connectAiSse() {
    const ev = new EventSource('/api/ai/stream');

    ev.addEventListener('state', (e) => {
      const st = JSON.parse(e.data);
      if ($('aiLiveBadge')) $('aiLiveBadge').style.display = st.running ? 'inline-block' : 'none';
      if ($('aiStopRunBtn')) $('aiStopRunBtn').style.display = st.running ? 'inline-flex' : 'none';
      if (Array.isArray(st.logs) && st.logs.length && $('aiConsoleBox')) {
        $('aiConsoleBox').innerHTML = '';
        st.logs.forEach((l) => appendAiConsoleLine(l.text));
      }
      if (st.deviceCode) showAiDeviceCode(st.deviceCode);
    });

    ev.addEventListener('started', () => {
      if ($('aiConsoleBox')) $('aiConsoleBox').innerHTML = '';
      $('aiDeviceCodeBanner').style.display = 'none';
      $('aiGoEvidencesAfterRunBtn').style.display = 'none';
      $('aiLiveBadge').style.display = 'inline-block';
      $('aiStopRunBtn').style.display = 'inline-flex';
      $('aiConsoleStatus').textContent = 'Ejecutando consultas GET de solo lectura sobre Microsoft 365 y Entra ID...';
    });

    ev.addEventListener('log', (e) => {
      appendAiConsoleLine(JSON.parse(e.data).text);
    });

    ev.addEventListener('devicecode', (e) => {
      showAiDeviceCode(JSON.parse(e.data));
    });

    ev.addEventListener('finished', async (e) => {
      const data = JSON.parse(e.data);
      $('aiLiveBadge').style.display = 'none';
      $('aiStopRunBtn').style.display = 'none';
      $('aiDeviceCodeBanner').style.display = 'none';

      await refreshAiAssessmentsList();
      if (data.resultAssessmentId) {
        await loadAiAssessment(data.resultAssessmentId);
        $('aiConsoleStatus').textContent = data.error
          ? `Finalizado con aviso (${data.error}). Puedes completar la evidencia con la guía paso a paso en B1–B7.`
          : 'Recolección de solo lectura completada. Evidencias E1–E7 y Bitácora actualizadas.';
        const btn = $('aiGoEvidencesAfterRunBtn');
        btn.style.display = 'inline-flex';
        btn.onclick = () => switchAiView('evidences');
      } else {
        $('aiConsoleStatus').textContent = data.error || 'Ejecución finalizada.';
      }
    });
  }

  function showAiDeviceCode(dc) {
    if (!dc || !dc.code) return;
    $('aiDeviceCodeValue').textContent = dc.code;
    $('aiDeviceCodeBanner').style.display = 'flex';
    $('aiCopyDeviceCodeBtn').onclick = async () => {
      await navigator.clipboard.writeText(dc.code);
      window.open(dc.url || 'https://microsoft.com/devicelogin', '_blank');
    };
  }

  // -------------------------------------------------------------------------
  // Carga y Guardado del Expediente de IA Activo
  // -------------------------------------------------------------------------
  async function refreshAiAssessmentsList() {
    try {
      const res = await fetch('/api/ai/assessments');
      const data = await res.json();
      aiState.assessmentsList = data.assessments || [];
      if (!aiState.current && aiState.assessmentsList.length > 0) {
        await loadAiAssessment(aiState.assessmentsList[0].id);
      }
    } catch {
      aiState.assessmentsList = [];
    }
  }

  async function loadAiAssessment(id) {
    if (!id) return;
    const res = await fetch(`/api/ai/assessments/${encodeURIComponent(id)}`);
    if (!res.ok) return;
    aiState.current = await res.json();
    aiState.dirty = false;
    if (aiState.activeAiView === 'evidences') renderEvidencesWorkspace();
    if (aiState.activeAiView === 'analysis') renderAnalysisWorkspace();
    if (aiState.activeAiView === 'report') renderReportWorkspace();
    if (aiState.guideOpen) renderStepGuideModal();
  }

  async function saveCurrentAssessment(silent = false) {
    const cur = aiState.current;
    if (!cur) return;
    if (cur.isDemo) {
      if (!silent) alert('Este es el expediente de demostración. Crea un expediente nuevo en "Preparación" para guardar modificaciones en disco.');
      return;
    }
    const res = await fetch(`/api/ai/assessments/${encodeURIComponent(cur.id)}`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(cur)
    });
    const out = await res.json();
    if (!res.ok) {
      if (!silent) alert(out.error || 'Error al guardar el expediente.');
      return;
    }
    aiState.current = out;
    aiState.dirty = false;
    await refreshAiAssessmentsList();
  }

  function renderExpeditionTopSelectorBar(contextActionsHtml = '') {
    const cur = aiState.current;
    const grouped = new Map();
    for (const item of aiState.assessmentsList) {
      const cName = item.clientName || 'General';
      if (!grouped.has(cName)) grouped.set(cName, []);
      grouped.get(cName).push(item);
    }

    const optionsHtml = [...grouped.entries()].map(([cName, arr]) => `
      <optgroup label="Cliente: ${esc(cName)}">
        ${arr.map((a) => {
          const dt = new Date(a.createdAt).toLocaleDateString('es-MX');
          return `<option value="${esc(a.id)}" ${cur && cur.id === a.id ? 'selected' : ''}>${esc(a.name)} — ${esc(dt)}</option>`;
        }).join('')}
      </optgroup>
    `).join('');

    return `
      <div class="glass-panel ai-no-print" style="padding:12px 18px;margin-bottom:16px;display:flex;align-items:center;justify-content:space-between;gap:14px;flex-wrap:wrap;">
        <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap;flex:1;">
          <span class="eyebrow">Expediente IA</span>
          <select class="select" data-role="ai-exp-selector" style="min-width:290px;">${optionsHtml}</select>
          ${cur?.isDemo ? '<span class="pill-badge gold">Demostración</span>' : ''}
        </div>
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          ${contextActionsHtml}
        </div>
      </div>
    `;
  }

  function bindExpeditionSelector(container) {
    const sel = container.querySelector('[data-role="ai-exp-selector"]');
    if (sel) {
      sel.addEventListener('change', (e) => loadAiAssessment(e.target.value));
    }
  }

  // -------------------------------------------------------------------------
  // Etapa 3: Estacion Limpia de Evidencias B1 a B7 + Lanzador de Guia Flotante
  // -------------------------------------------------------------------------
  function renderEvidencesWorkspace() {
    const mount = $('aiEvidencesMount');
    if (!mount) return;
    const cur = aiState.current;
    if (!cur) {
      mount.innerHTML = `<div class="glass-panel empty-state">Selecciona o crea un expediente de Assessment de IA.</div>`;
      return;
    }

    const actionsHtml = `
      <button type="button" class="btn btn-ghost btn-sm" data-open-guide="B1" style="border-color:rgba(201,162,90,0.45);color:#efe2c6;">
        Asistente flotante paso a paso (B1–B7)
      </button>
      ${!cur.isDemo ? `<button type="button" class="btn btn-ghost btn-sm" data-action="save-evidences">Guardar avances</button>` : ''}
      <button type="button" class="btn btn-primary btn-sm" data-action="go-analysis">Matriz H-01 y Cierre &rarr;</button>
    `;

    const filterStrip = `
      <div class="workload-filter-strip" style="margin-bottom:16px;">
        <button type="button" class="workload-pill ${aiState.blockFilter === 'ALL' ? 'active' : ''}" data-bfilter="ALL">
          <span>Todos los bloques (B1–B7)</span>
        </button>
        ${(cur.blocks || []).map((b) => `
          <button type="button" class="workload-pill ${aiState.blockFilter === b.blockId ? 'active' : ''}" data-bfilter="${esc(b.blockId)}">
            <span>${esc(b.blockId)} · ${esc(b.title)}</span>
            <span class="ai-status-pill ai-st-${esc(b.status)}" style="margin-left:4px;padding:1px 7px;font-size:0.68rem;">${esc(b.evidenceId)}</span>
          </button>
        `).join('')}
      </div>
    `;

    const visibleBlocks = (cur.blocks || []).filter((b) => aiState.blockFilter === 'ALL' || b.blockId === aiState.blockFilter);

    const blocksHtml = visibleBlocks.map((b) => {
      const realIdx = cur.blocks.findIndex((x) => x.blockId === b.blockId);
      const guide = EXACT_BLOCK_GUIDES[b.blockId] || EXACT_BLOCK_GUIDES.B1;
      return `
        <article class="glass-panel ai-block-card" data-bidx="${realIdx}">
          <!-- Cabecera limpia y directa sin muros de instrucciones en pantalla -->
          <div style="display:flex;align-items:center;justify-content:space-between;gap:14px;flex-wrap:wrap;margin-bottom:12px;">
            <div>
              <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                <span class="pill-badge gold">${esc(b.blockId)} · Evidencia ${esc(b.evidenceId)}</span>
                <span class="pill-badge">Carpeta <code>${esc(b.folder)}</code></span>
                <span class="ai-status-pill ai-st-${esc(b.status)}">${esc(statusLabel(b.status))}</span>
              </div>
              <h3 class="step-title" style="margin-top:7px;font-size:1.06rem;">${esc(b.blockId)}. ${esc(b.title)}</h3>
              <p class="step-desc" style="margin-top:2px;">Portal: ${esc(guide.portalLabel)}</p>
            </div>

            <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
              <select class="select" style="min-width:225px;" data-bfield="status" data-bidx="${realIdx}" ${cur.isDemo ? 'disabled' : ''}>
                ${STATUS_OPTIONS.map((opt) => `<option value="${opt.value}" ${b.status === opt.value ? 'selected' : ''}>${esc(opt.label)}</option>`).join('')}
              </select>
              <button type="button" class="btn btn-primary btn-sm" data-open-guide="${esc(b.blockId)}">
                Guía paso a paso y captura
              </button>
            </div>
          </div>

          <!-- Tabla limpia de indicadores -->
          <div style="margin-bottom:12px;">
            ${(b.autoSummary || []).length ? `
              <div class="resources-table-wrap">
                <table class="data-table">
                  <thead><tr><th style="width:30%;">Indicador</th><th style="width:48%;">Valor / Resultado minimizado</th><th style="width:22%;">Fuente</th></tr></thead>
                  <tbody>
                    ${b.autoSummary.map((m) => `
                      <tr>
                        <td><strong>${esc(m.metric)}</strong></td>
                        <td>${esc(m.value)}</td>
                        <td style="font-size:0.75rem;color:var(--text-muted);">${esc(m.source)}</td>
                      </tr>
                    `).join('')}
                  </tbody>
                </table>
              </div>
            ` : `
              <div style="font-size:0.81rem;color:var(--text-muted);padding:10px 12px;background:rgba(255,255,255,0.02);border:1px solid var(--line);border-radius:6px;">
                Sin métricas registradas en ${esc(b.evidenceId)}. Pulsa <strong>"Guía paso a paso y captura"</strong> para ver exactamente de dónde obtenerlas o subir capturas.
              </div>
            `}
          </div>

          ${(b.limitations || b.consultantNotes) ? `
            <div style="font-size:0.8rem;color:var(--text-muted);margin-bottom:10px;display:flex;flex-direction:column;gap:4px;">
              ${b.limitations ? `<div><strong style="color:var(--accent);">Límite / Restricción:</strong> ${esc(b.limitations)}</div>` : ''}
              ${b.consultantNotes ? `<div><strong style="color:var(--text-main);">Nota del consultor:</strong> ${esc(b.consultantNotes)}</div>` : ''}
            </div>
          ` : ''}

          <!-- Galeria visual compacta de imagenes y archivos + Subida rapida -->
          <div style="padding-top:10px;border-top:1px solid var(--line);">
            <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;">
              <span class="eyebrow">Evidencias visuales (PNG / JPG) y archivos en <code>${esc(b.folder)}</code> (${(b.attachments || []).length})</span>
              ${!cur.isDemo ? `
                <label class="btn btn-ghost btn-sm" style="cursor:pointer;">
                  <span>Subir imagen o CSV</span>
                  <input type="file" multiple accept="image/*,.csv,.pdf,.txt,.json" style="display:none;" data-upload-block="${esc(b.blockId)}" />
                </label>
              ` : ''}
            </div>
            ${renderAttachmentsGalleryHtml(cur, b)}
          </div>
        </article>
      `;
    }).join('');

    mount.innerHTML = renderExpeditionTopSelectorBar(actionsHtml) + filterStrip + blocksHtml;
    bindExpeditionSelector(mount);
    bindGalleryEvents(mount);

    mount.querySelectorAll('[data-open-guide]').forEach((btn) => {
      btn.addEventListener('click', () => openStepGuideModal(btn.getAttribute('data-open-guide')));
    });

    mount.querySelectorAll('[data-bfilter]').forEach((btn) => {
      btn.addEventListener('click', () => {
        aiState.blockFilter = btn.getAttribute('data-bfilter');
        renderEvidencesWorkspace();
      });
    });

    mount.querySelectorAll('[data-bfield="status"]').forEach((sel) => {
      sel.addEventListener('change', async () => {
        const idx = Number(sel.getAttribute('data-bidx'));
        cur.blocks[idx].status = sel.value;
        await saveCurrentAssessment(true);
        renderEvidencesWorkspace();
      });
    });

    mount.querySelectorAll('[data-upload-block]').forEach((fileInp) => {
      fileInp.addEventListener('change', () => {
        if (fileInp.files?.length) {
          uploadFilesToBlock(fileInp.getAttribute('data-upload-block'), fileInp.files, '');
        }
      });
    });

    const saveBtn = mount.querySelector('[data-action="save-evidences"]');
    if (saveBtn) {
      saveBtn.addEventListener('click', async () => {
        await saveCurrentAssessment(false);
        saveBtn.textContent = 'Guardado';
        setTimeout(() => (saveBtn.textContent = 'Guardar avances'), 1500);
      });
    }

    const goAnalysisBtn = mount.querySelector('[data-action="go-analysis"]');
    if (goAnalysisBtn) {
      goAnalysisBtn.addEventListener('click', async () => {
        if (aiState.dirty && !cur.isDemo) await saveCurrentAssessment(true);
        switchAiView('analysis');
      });
    }
  }

  // -------------------------------------------------------------------------
  // Etapa 4: Matriz H-01..H-n, Bitacora, Anexo B y Checklist
  // -------------------------------------------------------------------------
  function buildAnonymizedAnnexBPackage(cur) {
    const lines = [
      '=== PROMPT DE APOYO PARA ANALISIS (ANEXO B) ===',
      aiState.meta?.annexBPrompt || '',
      '',
      '=== RESUMEN MINIMIZADO Y ANONIMIZADO DE EVIDENCIAS (E1 A E7) ===',
      `Periodo evaluado: ${cur.observationPeriod || 'N/A'}`,
      `Alcance: ${(cur.includedServices || []).join(', ')}`,
      `Exclusiones: ${cur.exclusions || 'Solo lectura'}`,
      ''
    ];

    for (const b of cur.blocks || []) {
      lines.push(`[${b.blockId} / ${b.evidenceId}] ${b.title} — Estado: ${statusLabel(b.status)}`);
      if (b.limitations) lines.push(`  Limitaciones: ${b.limitations}`);
      for (const m of b.autoSummary || []) {
        lines.push(`  - ${m.metric}: ${m.value} (Fuente: ${m.source})`);
      }
      if (b.consultantNotes) lines.push(`  Notas objetivas: ${b.consultantNotes}`);
      if ((b.attachments || []).length) {
        lines.push(`  Archivos de evidencia en ${b.folder}: ${b.attachments.map((a) => a.fileName).join(', ')}`);
      }
      lines.push('');
    }
    return lines.join('\n');
  }

  function renderAnalysisWorkspace() {
    const mount = $('aiAnalysisMount');
    if (!mount) return;
    const cur = aiState.current;
    if (!cur) {
      mount.innerHTML = `<div class="glass-panel empty-state">Selecciona un expediente de Assessment de IA.</div>`;
      return;
    }

    const allChecked = (cur.closingChecklist || []).every((c) => c.checked);
    const checkedCount = (cur.closingChecklist || []).filter((c) => c.checked).length;

    const actionsHtml = `
      ${!cur.isDemo ? `<button type="button" class="btn btn-ghost btn-sm" data-action="save-analysis">Guardar matriz y cierre</button>` : ''}
      <button type="button" class="btn btn-primary btn-sm" data-action="go-final-report">Ver Informe Ejecutivo Final &rarr;</button>
    `;

    const findingsHtml = (cur.findings || []).map((f, idx) => `
      <div class="ai-finding-editor-card">
        <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
            <input type="text" class="input" style="width:82px;font-weight:700;" data-ffield="id" data-fidx="${idx}" value="${esc(f.id)}" ${cur.isDemo ? 'disabled' : ''} />
            <input type="text" class="input" style="width:190px;" data-ffield="domain" data-fidx="${idx}" value="${esc(f.domain)}" placeholder="Dominio (ej. SharePoint B4)" ${cur.isDemo ? 'disabled' : ''} />
            <select class="select" data-ffield="certainty" data-fidx="${idx}" ${cur.isDemo ? 'disabled' : ''} title="Grado de certeza">
              ${CERTAINTY_OPTIONS.map((o) => `<option value="${o}" ${f.certainty === o ? 'selected' : ''}>Certeza: ${o}</option>`).join('')}
            </select>
            <select class="select" data-ffield="riskClassification" data-fidx="${idx}" ${cur.isDemo ? 'disabled' : ''} title="Naturaleza de la observación">
              ${CLASSIFICATION_OPTIONS.map((o) => `<option value="${o}" ${f.riskClassification === o ? 'selected' : ''}>${o}</option>`).join('')}
            </select>
            <select class="select" data-ffield="horizon" data-fidx="${idx}" ${cur.isDemo ? 'disabled' : ''} title="Plazo de acción">
              ${HORIZON_OPTIONS.map((o) => `<option value="${o}" ${f.horizon === o ? 'selected' : ''}>Plazo: ${o}</option>`).join('')}
            </select>
          </div>
          ${!cur.isDemo ? `<button type="button" class="btn btn-danger btn-sm" data-del-finding="${idx}">Eliminar</button>` : ''}
        </div>

        <div class="form-row" style="margin-top:6px;">
          <div class="field">
            <label>Observación objetiva (diferenciar riesgo potencial de exposición observada)</label>
            <textarea class="textarea-input" data-ffield="observation" data-fidx="${idx}" ${cur.isDemo ? 'disabled' : ''}>${esc(f.observation)}</textarea>
          </div>
          <div class="field">
            <label>Recomendación propuesta (explícitamente sin ejecutar)</label>
            <textarea class="textarea-input" data-ffield="recommendation" data-fidx="${idx}" ${cur.isDemo ? 'disabled' : ''}>${esc(f.recommendation)}</textarea>
          </div>
        </div>

        <div class="form-row" style="margin-top:8px;">
          <div class="field">
            <label>Fuente exacta (E# / imagen o archivo / campo)</label>
            <input type="text" class="input" data-ffield="exactSource" data-fidx="${idx}" value="${esc(f.exactSource)}" ${cur.isDemo ? 'disabled' : ''} />
          </div>
          <div class="field">
            <label>Impacto / Probabilidad</label>
            <div style="display:flex;gap:6px;">
              <select class="select" style="flex:1;" data-ffield="impact" data-fidx="${idx}" ${cur.isDemo ? 'disabled' : ''}>
                ${IMPACT_OPTIONS.map((o) => `<option value="${o}" ${f.impact === o ? 'selected' : ''}>Impacto: ${o}</option>`).join('')}
              </select>
              <select class="select" style="flex:1;" data-ffield="probability" data-fidx="${idx}" ${cur.isDemo ? 'disabled' : ''}>
                ${PROB_OPTIONS.map((o) => `<option value="${o}" ${f.probability === o ? 'selected' : ''}>Prob: ${o}</option>`).join('')}
              </select>
            </div>
          </div>
          <div class="field">
            <label>Dependencia de licencia y aprobación</label>
            <input type="text" class="input" data-ffield="licenseDependency" data-fidx="${idx}" value="${esc(f.licenseDependency || '')}" placeholder="Licencia requerida / por verificar" ${cur.isDemo ? 'disabled' : ''} />
          </div>
          <div class="field">
            <label>Responsable sugerido</label>
            <input type="text" class="input" data-ffield="suggestedOwner" data-fidx="${idx}" value="${esc(f.suggestedOwner || '')}" ${cur.isDemo ? 'disabled' : ''} />
          </div>
        </div>
      </div>
    `).join('');

    mount.innerHTML = `
      ${renderExpeditionTopSelectorBar(actionsHtml)}

      <!-- 1. Matriz de Hallazgos H-01..H-n (Seccion 5) -->
      <div class="glass-panel step-section" style="margin-bottom:16px;">
        <div class="step-header">
          <div>
            <div class="eyebrow">Carpeta 08_Analisis · Sección 5</div>
            <h2 class="step-title" style="margin-top:4px;">Matriz de hallazgos y recomendaciones (${(cur.findings || []).length})</h2>
            <p class="step-desc">Clasifica certeza (Verificado, Declarado, Inferido, Sin evidencia) sin asignar severidad crítica automática.</p>
          </div>
          ${!cur.isDemo ? `<button type="button" class="btn btn-primary btn-sm" data-action="add-finding">+ Agregar hallazgo</button>` : ''}
        </div>
        <div>${findingsHtml || '<div class="empty-state">No hay hallazgos registrados.</div>'}</div>
      </div>

      <!-- 2. Bitacora Anexo A (00_Control) -->
      <div class="glass-panel step-section" style="margin-bottom:16px;">
        <div class="step-header">
          <div>
            <div class="eyebrow">Carpeta 00_Control · Anexo A</div>
            <h2 class="step-title" style="margin-top:4px;">Bitácora auditable de consultas (${(cur.bitacora || []).length})</h2>
          </div>
        </div>
        <div class="resources-table-wrap">
          <table class="data-table">
            <thead><tr><th>Fecha / Zona</th><th>Bloque</th><th>Portal, ruta y filtro</th><th>Evidencia</th><th>Observación / Límite</th></tr></thead>
            <tbody>
              ${(cur.bitacora || []).map((row) => `
                <tr>
                  <td style="white-space:nowrap;">${esc(row.timestamp)}</td>
                  <td><span class="pill-badge gold">${esc(row.block)}</span></td>
                  <td>${esc(row.portalFilter)}</td>
                  <td><code>${esc(row.evidence)}</code></td>
                  <td>${esc(row.observation)}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>

      <!-- 3. Anexo B Opcional: Generador de Prompt Anonimizado -->
      <div class="glass-panel step-section" style="margin-bottom:16px;">
        <div class="step-header">
          <div>
            <div class="eyebrow">Anexo B (Opcional)</div>
            <h2 class="step-title" style="margin-top:4px;">Prompt de apoyo con evidencias minimizadas</h2>
            <p class="step-desc">Usar únicamente en entorno empresarial autorizado. No incluye secretos, tokens, nombres de usuarios ni prompts.</p>
          </div>
          <button type="button" class="btn btn-ghost btn-sm" data-action="copy-annex-b">Copiar prompt + resumen anonimizado</button>
        </div>
        <pre class="code-preview" style="max-height:190px;overflow:auto;">${esc(buildAnonymizedAnnexBPackage(cur))}</pre>
      </div>

      <!-- 4. Checklist de Cierre de 7 Puntos (Seccion 7) -->
      <div class="glass-panel step-section">
        <div class="step-header">
          <div>
            <div class="eyebrow">Sección 7 · Control de calidad previo al entregable</div>
            <h2 class="step-title" style="margin-top:4px;">Checklist obligatorio de cierre (${checkedCount}/7 completados)</h2>
          </div>
          <span class="ai-status-pill ${allChecked ? 'ai-st-disponible' : 'ai-st-parcial'}">
            ${allChecked ? 'Expediente validado para entrega' : 'Revisión de cierre en progreso'}
          </span>
        </div>

        <div class="ai-checklist-list">
          ${(cur.closingChecklist || []).map((chk, cIdx) => `
            <label class="ai-checklist-item ${chk.checked ? 'checked' : ''}">
              <input type="checkbox" data-chk-idx="${cIdx}" ${chk.checked ? 'checked' : ''} ${cur.isDemo ? 'disabled' : ''} />
              <span>${esc(chk.label)}</span>
            </label>
          `).join('')}
        </div>
      </div>
    `;

    bindExpeditionSelector(mount);

    mount.querySelectorAll('[data-ffield]').forEach((el) => {
      const updateField = () => {
        const idx = Number(el.getAttribute('data-fidx'));
        const fKey = el.getAttribute('data-ffield');
        cur.findings[idx][fKey] = el.value;
        aiState.dirty = true;
      };
      el.addEventListener('change', updateField);
      el.addEventListener('input', updateField);
    });

    const addFindingBtn = mount.querySelector('[data-action="add-finding"]');
    if (addFindingBtn) {
      addFindingBtn.addEventListener('click', async () => {
        const nextNum = String((cur.findings?.length || 0) + 1).padStart(2, '0');
        cur.findings = cur.findings || [];
        cur.findings.push({
          id: `H-${nextNum}`,
          domain: 'General Copilot',
          observation: '',
          exactSource: 'E1 / 01_Uso/evidencia_E1.json',
          date: new Date().toISOString().slice(0, 10),
          scope: 'Microsoft 365 Copilot',
          certainty: 'Verificado',
          riskClassification: 'Riesgo potencial',
          impact: 'Medio',
          probability: 'Media',
          horizon: 'Corto plazo',
          recommendation: 'Propuesta (sin ejecutar): ',
          licenseDependency: 'Por verificar',
          approvalRequired: 'Requiere aprobación de Control de Cambios',
          suggestedOwner: 'Seguridad / Administración M365'
        });
        await saveCurrentAssessment(true);
        renderAnalysisWorkspace();
      });
    }

    mount.querySelectorAll('[data-del-finding]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const idx = Number(btn.getAttribute('data-del-finding'));
        cur.findings.splice(idx, 1);
        await saveCurrentAssessment(true);
        renderAnalysisWorkspace();
      });
    });

    mount.querySelector('[data-action="copy-annex-b"]').addEventListener('click', async (e) => {
      await navigator.clipboard.writeText(buildAnonymizedAnnexBPackage(cur));
      const b = e.currentTarget;
      const prev = b.textContent;
      b.textContent = 'Copiado al portapapeles';
      setTimeout(() => (b.textContent = prev), 1800);
    });

    mount.querySelectorAll('[data-chk-idx]').forEach((chkEl) => {
      chkEl.addEventListener('change', async () => {
        const cIdx = Number(chkEl.getAttribute('data-chk-idx'));
        cur.closingChecklist[cIdx].checked = chkEl.checked;
        await saveCurrentAssessment(true);
        renderAnalysisWorkspace();
      });
    });

    const saveBtn = mount.querySelector('[data-action="save-analysis"]');
    if (saveBtn) {
      saveBtn.addEventListener('click', async () => {
        await saveCurrentAssessment(false);
        saveBtn.textContent = 'Guardado';
        setTimeout(() => (saveBtn.textContent = 'Guardar matriz y cierre'), 1500);
      });
    }

    mount.querySelector('[data-action="go-final-report"]').addEventListener('click', async () => {
      if (aiState.dirty && !cur.isDemo) await saveCurrentAssessment(true);
      switchAiView('report');
    });
  }

  // -------------------------------------------------------------------------
  // Etapa 5: Informe Ejecutivo de Gobierno Copilot + ZIP (00 a 09) + Historial
  // -------------------------------------------------------------------------
  function renderReportWorkspace() {
    const mount = $('aiReportMount');
    if (!mount) return;
    const cur = aiState.current;
    if (!cur) {
      mount.innerHTML = `<div class="glass-panel empty-state">Selecciona un expediente de Assessment de IA.</div>`;
      return;
    }

    const zipActionHtml = `
      <a class="btn btn-ghost btn-sm" href="/api/ai/assessments/${encodeURIComponent(cur.id)}/export-zip">
        Descargar Expediente ZIP (00_Control a 09_Informe)
      </a>
    `;

    const grouped = new Map();
    for (const item of aiState.assessmentsList) {
      const cName = item.clientName || 'General';
      if (!grouped.has(cName)) grouped.set(cName, []);
      grouped.get(cName).push(item);
    }

    const historyHtml = `
      <div class="glass-panel step-section ai-no-print" style="margin-top:26px;">
        <div class="step-header">
          <div>
            <div class="eyebrow">Biblioteca por cliente</div>
            <h2 class="step-title" style="margin-top:4px;">Expedientes guardados de Assessment de IA</h2>
          </div>
        </div>
        <div style="display:flex;flex-direction:column;gap:12px;">
          ${[...grouped.entries()].map(([cName, list]) => `
            <div class="client-group-block">
              <div class="client-group-header">
                <div>
                  <span class="eyebrow">Cliente</span>
                  <h3 style="font-size:0.96rem;font-weight:600;color:#f6f3ee;">${esc(cName)}</h3>
                </div>
                <span class="step-desc">${list.length} expediente(s)</span>
              </div>
              <div style="display:flex;flex-direction:column;gap:8px;">
                ${list.map((it) => `
                  <div class="glass-card" style="padding:12px 16px;display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;">
                    <div>
                      <div style="font-weight:600;font-size:0.87rem;color:#f4f1ec;">
                        ${it.isDemo ? '<span class="pill-badge gold" style="margin-right:6px;">Demo</span>' : ''}${esc(it.name)}
                      </div>
                      <div style="font-size:0.75rem;color:var(--text-dim);margin-top:3px;">
                        Fecha: ${esc(new Date(it.createdAt).toLocaleString('es-MX'))} · Evidencias listas: ${it.evidenceReadyCount}/7 · Hallazgos: ${it.findingsCount} · Checklist: ${it.checklistDone ? 'Completo' : 'En revisión'}
                      </div>
                    </div>
                    <div style="display:flex;gap:8px;">
                      <button type="button" class="btn btn-primary btn-sm" data-open-ai-exp="${esc(it.id)}">Abrir</button>
                      ${!it.isDemo ? `<button type="button" class="btn btn-danger btn-sm" data-del-ai-exp="${esc(it.id)}">Eliminar</button>` : ''}
                    </div>
                  </div>
                `).join('')}
              </div>
            </div>
          `).join('')}
        </div>
      </div>
    `;

    mount.innerHTML = `
      ${renderExpeditionTopSelectorBar(zipActionHtml)}
      <div id="aiExecutiveDocRoot"></div>
      ${historyHtml}
    `;

    bindExpeditionSelector(mount);

    if (window.CompucadAiReportEngine) {
      window.CompucadAiReportEngine.renderAiExecutiveDocument($('aiExecutiveDocRoot'), cur, {
        compucadLogoLightSrc: '/compucad-logo-light.png',
        references: aiState.meta?.references || [],
        onUploadClientLogo: !cur.isDemo
          ? async (logoDataUri) => {
              cur.clientLogo = logoDataUri;
              await saveCurrentAssessment(true);
              renderReportWorkspace();
            }
          : null,
        onExportHtml: async (customDocHtml) => {
          const res = await fetch(`/api/ai/assessments/${encodeURIComponent(cur.id)}/export-html`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ assessment: cur, customDocHtml: customDocHtml || '' })
          });
          const out = await res.json();
          if (!res.ok) {
            alert(out.error || 'Error al exportar el informe HTML.');
            return;
          }
          const blob = new Blob([out.html], { type: 'text/html;charset=utf-8' });
          const url = URL.createObjectURL(blob);
          const a = document.createElement('a');
          a.href = url;
          a.download = out.fileName || 'informe-ia-copilot.html';
          document.body.appendChild(a);
          a.click();
          a.remove();
          URL.revokeObjectURL(url);
        }
      });
    }

    mount.querySelectorAll('[data-open-ai-exp]').forEach((btn) => {
      btn.addEventListener('click', () => loadAiAssessment(btn.getAttribute('data-open-ai-exp')));
    });

    mount.querySelectorAll('[data-del-ai-exp]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const id = btn.getAttribute('data-del-ai-exp');
        await fetch(`/api/ai/assessments/${encodeURIComponent(id)}`, { method: 'DELETE' });
        if (aiState.current?.id === id) aiState.current = null;
        await refreshAiAssessmentsList();
        renderReportWorkspace();
      });
    });
  }

  // -------------------------------------------------------------------------
  // Inicializacion del Modulo Independiente de IA
  // -------------------------------------------------------------------------
  (async function initAiModule() {
    document.querySelectorAll('#moduleSwitcher .module-switch-btn').forEach((btn) => {
      btn.addEventListener('click', () => switchModule(btn.getAttribute('data-module')));
    });

    document.querySelectorAll('#aiNavTabs [data-ai-view]').forEach((btn) => {
      btn.addEventListener('click', () => switchAiView(btn.getAttribute('data-ai-view')));
    });

    try {
      const metaRes = await fetch('/api/ai/meta');
      aiState.meta = await metaRes.json();
    } catch {
      aiState.meta = { folders: [], references: [], annexBPrompt: '' };
    }

    buildShellMarkup();
    await refreshAiClients();
    await refreshAiAssessmentsList();
    connectAiSse();
  })();
})();

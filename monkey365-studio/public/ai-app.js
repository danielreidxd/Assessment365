/**
 * Controlador Independiente del Modulo: Assessment de IA (Microsoft 365 Copilot)
 * Flujo completo de 6 etapas (Etapa 0 a Etapa 5) sin interferir con el modulo Cloud 365.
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
    { value: 'no_accesible', label: 'No accesible con rol actual' },
    { value: 'licencia_por_verificar', label: 'No disponible / licencia por verificar' },
    { value: 'sin_evidencia', label: 'Sin evidencia' },
    { value: 'no_aplica', label: 'No aplica' }
  ];

  const CERTAINTY_OPTIONS = ['Verificado', 'Declarado', 'Inferido', 'No sustentado', 'Contradicho', 'Sin evidencia'];
  const CLASSIFICATION_OPTIONS = ['Riesgo potencial', 'Exposición observada', 'Incidente confirmado', 'Pendiente de evidencia'];
  const IMPACT_OPTIONS = ['Alto', 'Medio', 'Bajo', 'Por determinar'];
  const PROB_OPTIONS = ['Alta', 'Media', 'Baja', 'Por determinar'];
  const HORIZON_OPTIONS = ['Inmediato', 'Corto plazo', 'Mediano plazo'];

  function statusLabel(code) {
    return STATUS_OPTIONS.find((s) => s.value === code)?.label || code || 'Sin evidencia';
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
  // Render base de las 5 vistas del modulo Assessment de IA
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
      <!-- VISTA 1: PREPARACION Y REGISTRO INICIAL (SECCION 1 Y 2) -->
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
                <strong>Regla de oro del procedimiento (Sección 1)</strong>
                Evaluación documental y técnica estrictamente de solo lectura: no asigna roles, no activa auditoría, no inicia evaluaciones nuevas en Purview/DAG, no modifica políticas en producción y no extrae prompts ni contenido sensible de usuarios.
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
                    <p class="step-desc">Usa el acceso nominativo de solo lectura ya habilitado o inicia directamente en modo documental.</p>
                  </div>
                </div>
              </div>

              <div class="platform-cards" id="aiConnModeCards" style="grid-template-columns:repeat(auto-fit,minmax(240px,1fr));">
                <div class="platform-card selected" data-ai-conn="readonly_api">
                  <div class="platform-tag">Híbrido recomendado</div>
                  <h3>Lectura automática Graph + Estación B1–B7</h3>
                  <p>Ejecuta consultas GET de solo lectura (licencias, auditoría existente, SharePoint, Purview, Entra y conectores) y prellena E1–E7.</p>
                </div>
                <div class="platform-card" data-ai-conn="documentary">
                  <div class="platform-tag">Sesión asistida</div>
                  <h3>Modo solo documental (Sin conexión API)</h3>
                  <p>Crea de inmediato las carpetas 00_Control a 09_Informe para registrar pantallas compartidas y capturas minimizadas.</p>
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
              <h3 class="step-title" style="margin-top:4px;">Carpetas que se crearán automáticamente en disco</h3>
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
              <div><dt>Operación</dt><dd>100% Solo lectura</dd></div>
              <div><dt>Bloques</dt><dd>B1 a B7 (Evidencias E1–E7)</dd></div>
              <div><dt>Carpetas</dt><dd>00_Control a 09_Informe</dd></div>
            </dl>
            <button type="button" class="btn btn-primary btn-block" id="aiStartBtn">Crear expediente e iniciar</button>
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

      <!-- VISTA 3: ESTACION GUIADA DE EVIDENCIAS B1 A B7 (E1 A E7) -->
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
    `;

    bindPrepEvents();
  }

  // -------------------------------------------------------------------------
  // Gestion de Clientes compartida con detector de similitud (Compucad/Compucat)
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
        ? 'Solo documental (sin API)'
        : `Lectura Graph (${aiState.authMode})`;
    }
  }

  function readFileAsDataUrl(file) {
    return new Promise((resolve) => {
      if (!file) return resolve('');
      const r = new FileReader();
      r.onload = () => resolve(String(r.result || ''));
      r.onerror = () => resolve('');
      r.readAsDataURL(file);
    });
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
          ? `Finalizado con aviso (${data.error}). Puedes completar la evidencia en B1–B7.`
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

  function renderExpeditionTopSelectorBar(mountEl, contextActionsHtml = '') {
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
          <select class="select" data-role="ai-exp-selector" style="min-width:300px;">${optionsHtml}</select>
          ${cur?.isDemo ? '<span class="pill-badge gold">Modo demostración</span>' : ''}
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
  // Etapa 3: Estacion Guiada de Evidencias B1 a B7 (E1 a E7)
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
      ${!cur.isDemo ? `<button type="button" class="btn btn-ghost btn-sm" data-action="save-evidences">Guardar avances</button>` : ''}
      <button type="button" class="btn btn-primary btn-sm" data-action="go-analysis">Ir a Consolidación y Matriz H-01 &rarr;</button>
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
      return `
        <article class="glass-panel ai-block-card" data-bidx="${realIdx}">
          <div style="display:flex;align-items:flex-start;justify-content:space-between;gap:14px;flex-wrap:wrap;margin-bottom:10px;">
            <div>
              <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
                <span class="pill-badge gold">${esc(b.blockId)} / Evidencia ${esc(b.evidenceId)}</span>
                <span class="pill-badge">Carpeta: <code>${esc(b.folder)}</code></span>
                <span class="ai-status-pill ai-st-${esc(b.status)}">${esc(statusLabel(b.status))}</span>
              </div>
              <h3 class="step-title" style="margin-top:8px;font-size:1.1rem;">${esc(b.blockId)}. ${esc(b.title)}</h3>
              <p class="step-desc" style="margin-top:2px;"><strong>Dónde consultar:</strong> ${esc(b.whereToConsult)}</p>
            </div>

            <div class="field" style="min-width:255px;">
              <label>Estado de la evidencia (${esc(b.evidenceId)})</label>
              <select class="select" data-bfield="status" data-bidx="${realIdx}" ${cur.isDemo ? 'disabled' : ''}>
                ${STATUS_OPTIONS.map((opt) => `<option value="${opt.value}" ${b.status === opt.value ? 'selected' : ''}>${esc(opt.label)}</option>`).join('')}
              </select>
            </div>
          </div>

          <div class="ai-limit-banner">
            <strong>Límite de interpretación (${esc(b.blockId)})</strong>
            ${esc(b.interpretationLimit)}
          </div>

          <div style="margin:10px 0 14px;font-size:0.8rem;color:var(--text-muted);">
            <strong style="color:var(--text-main);">Pasos de solo lectura:</strong>
            <ul style="margin:4px 0 0 18px;display:flex;flex-direction:column;gap:3px;">
              ${(b.steps || []).map((st) => `<li>${esc(st)}</li>`).join('')}
            </ul>
          </div>

          <!-- Tabla de indicadores observados (automaticos o manuales) -->
          <div style="margin-bottom:14px;">
            <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:6px;">
              <span class="eyebrow">Métricas e indicadores registrados (${(b.autoSummary || []).length})</span>
              ${!cur.isDemo ? `<button type="button" class="btn btn-ghost btn-sm" data-add-metric="${realIdx}">+ Agregar indicador observado</button>` : ''}
            </div>
            ${(b.autoSummary || []).length ? `
              <div class="resources-table-wrap">
                <table class="data-table">
                  <thead><tr><th style="width:28%;">Indicador</th><th style="width:48%;">Valor / Resultado minimizado</th><th style="width:20%;">Fuente</th><th></th></tr></thead>
                  <tbody>
                    ${b.autoSummary.map((m, mIdx) => `
                      <tr>
                        <td><strong>${esc(m.metric)}</strong></td>
                        <td>${esc(m.value)}</td>
                        <td style="font-size:0.75rem;color:var(--text-muted);">${esc(m.source)}</td>
                        <td style="text-align:right;">
                          ${!cur.isDemo ? `<button type="button" class="btn btn-ghost btn-sm" data-del-metric="${realIdx}:${mIdx}">Quitar</button>` : ''}
                        </td>
                      </tr>
                    `).join('')}
                  </tbody>
                </table>
              </div>
            ` : `<div style="font-size:0.8rem;color:var(--text-dim);padding:8px 0;">Sin métricas registradas aún en ${esc(b.evidenceId)}.</div>`}
          </div>

          <div class="form-row" style="margin-top:8px;">
            <div class="field">
              <label>Portal y ruta visible consultada</label>
              <input type="text" class="input" data-bfield="portalRoute" data-bidx="${realIdx}" value="${esc(b.portalRoute)}" ${cur.isDemo ? 'disabled' : ''} />
            </div>
            <div class="field">
              <label>Filtro, periodo y zona horaria</label>
              <input type="text" class="input" data-bfield="filterApplied" data-bidx="${realIdx}" value="${esc(b.filterApplied)}" ${cur.isDemo ? 'disabled' : ''} />
            </div>
          </div>

          <div class="form-row" style="margin-top:10px;">
            <div class="field">
              <label>Limitaciones / Campos ausentes / Restricciones de rol o licencia</label>
              <textarea class="textarea-input" data-bfield="limitations" data-bidx="${realIdx}" ${cur.isDemo ? 'disabled' : ''} placeholder="Ej. Sin acceso 403 a reportes DAG o licencia SAM pendiente de confirmar.">${esc(b.limitations || '')}</textarea>
            </div>
            <div class="field">
              <label>Notas objetivas del consultor (sin PII ni prompts)</label>
              <textarea class="textarea-input" data-bfield="consultantNotes" data-bidx="${realIdx}" ${cur.isDemo ? 'disabled' : ''} placeholder="Observaciones verificables asociadas a ${esc(b.evidenceId)}...">${esc(b.consultantNotes || '')}</textarea>
            </div>
          </div>

          <!-- Evidencias adjuntas guardadas en la carpeta fisica 01_Uso..07_Agentes -->
          <div style="margin-top:14px;padding-top:12px;border-top:1px solid var(--line);display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;">
            <div style="font-size:0.8rem;color:var(--text-muted);">
              <strong>Archivos en <code>${esc(b.folder)}</code>:</strong>
              <code>evidencia_${esc(b.evidenceId)}.json</code>
              ${(b.attachments || []).map((att) => ` · <span class="pill-badge">${esc(att.fileName)}</span>`).join('')}
            </div>
            ${!cur.isDemo ? `
              <label class="btn btn-ghost btn-sm" style="cursor:pointer;">
                <span>Adjuntar captura o CSV minimizado en ${esc(b.folder)}</span>
                <input type="file" style="display:none;" data-upload-block="${esc(b.blockId)}" />
              </label>
            ` : ''}
          </div>
        </article>
      `;
    }).join('');

    mount.innerHTML = renderExpeditionTopSelectorBar(mount, actionsHtml) + filterStrip + blocksHtml;
    bindExpeditionSelector(mount);

    mount.querySelectorAll('[data-bfilter]').forEach((btn) => {
      btn.addEventListener('click', () => {
        aiState.blockFilter = btn.getAttribute('data-bfilter');
        renderEvidencesWorkspace();
      });
    });

    mount.querySelectorAll('[data-bfield]').forEach((inp) => {
      const handler = () => {
        const idx = Number(inp.getAttribute('data-bidx'));
        const field = inp.getAttribute('data-bfield');
        cur.blocks[idx][field] = inp.value;
        aiState.dirty = true;
        if (field === 'status') renderEvidencesWorkspace();
      };
      inp.addEventListener('change', handler);
      if (inp.tagName !== 'SELECT') inp.addEventListener('input', () => {
        const idx = Number(inp.getAttribute('data-bidx'));
        const field = inp.getAttribute('data-bfield');
        cur.blocks[idx][field] = inp.value;
        aiState.dirty = true;
      });
    });

    mount.querySelectorAll('[data-add-metric]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const idx = Number(btn.getAttribute('data-add-metric'));
        const blk = cur.blocks[idx];
        const metric = prompt(`Nombre del indicador observado en ${blk.blockId} (${blk.title}):`, '');
        if (!metric) return;
        const value = prompt('Valor o resumen minimizado (sin datos personales ni prompts):', '');
        if (value === null) return;
        blk.autoSummary = blk.autoSummary || [];
        blk.autoSummary.push({
          metric: metric.trim(),
          value: value.trim(),
          source: `Consulta visual en ${blk.portalRoute}`
        });
        if (blk.status === 'sin_evidencia') blk.status = 'parcial';
        await saveCurrentAssessment(true);
        renderEvidencesWorkspace();
      });
    });

    mount.querySelectorAll('[data-del-metric]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const [bIdx, mIdx] = btn.getAttribute('data-del-metric').split(':').map(Number);
        cur.blocks[bIdx].autoSummary.splice(mIdx, 1);
        await saveCurrentAssessment(true);
        renderEvidencesWorkspace();
      });
    });

    mount.querySelectorAll('[data-upload-block]').forEach((fileInp) => {
      fileInp.addEventListener('change', async () => {
        const file = fileInp.files?.[0];
        if (!file) return;
        const blockId = fileInp.getAttribute('data-upload-block');
        const note = prompt('Nota breve para registrar esta evidencia en la Bitácora Anexo A:', `Captura/exportación minimizada (${file.name})`) || '';
        await saveCurrentAssessment(true);
        const b64 = await readFileAsDataUrl(file);
        const res = await fetch(`/api/ai/assessments/${encodeURIComponent(cur.id)}/evidence-file`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            blockId,
            fileName: file.name,
            base64Data: b64,
            note
          })
        });
        const out = await res.json();
        if (!res.ok) {
          alert(out.error || 'No se pudo adjuntar el archivo.');
          return;
        }
        aiState.current = out;
        renderEvidencesWorkspace();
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
  // Etapa 4: Matriz H-01..H-n, Inventario, Bitacora, Anexo B y Checklist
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
            <label>Fuente exacta (E# / archivo / campo)</label>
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
      ${renderExpeditionTopSelectorBar(mount, actionsHtml)}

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
          ${!cur.isDemo ? `<button type="button" class="btn btn-ghost btn-sm" data-action="add-bitacora">+ Registrar consulta en bitácora</button>` : ''}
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

    const addBitBtn = mount.querySelector('[data-action="add-bitacora"]');
    if (addBitBtn) {
      addBitBtn.addEventListener('click', async () => {
        const block = prompt('Bloque (ej. B3, B4, 00_Control):', 'B3');
        if (!block) return;
        const portalFilter = prompt('Portal, ruta visible y filtro/periodo:', 'Microsoft Purview > DSPM for AI');
        if (!portalFilter) return;
        const evidence = prompt('Archivo o código de evidencia (ej. E3):', 'E3');
        const observation = prompt('Observación objetiva o bloqueo encontrado:', '') || '';
        cur.bitacora = cur.bitacora || [];
        cur.bitacora.push({
          timestamp: `${new Date().toISOString().replace('T', ' ').slice(0, 16)} (${cur.timezone || 'Local'})`,
          block,
          portalFilter,
          evidence: evidence || 'N/A',
          observation
        });
        await saveCurrentAssessment(true);
        renderAnalysisWorkspace();
      });
    }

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

    // Biblioteca de expedientes guardados por cliente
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
      ${renderExpeditionTopSelectorBar(mount, zipActionHtml)}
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
            body: JSON.stringify({ assessment: cur, customDocHtml })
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

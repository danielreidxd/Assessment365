/**
 * Controlador Principal de Compucad Assessment 365
 */
(function () {
  const studioState = {
    catalog: null,
    clients: [],
    confirmedNewClientName: '',
    confirmedImportNewClientName: '',
    instance: 'Microsoft365',
    authMode: 'interactive',
    selectedServices: new Set(),
    granularMode: false,
    selectedCollectorIds: new Set(),
    collectorSearch: '',
    scans: [],
    historyClientFilter: 'all',
    currentReport: null
  };

  function $(id) {
    return document.getElementById(id);
  }

  function esc(s) {
    return String(s ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function switchView(viewName) {
    document.querySelectorAll('.nav-tab[data-view]').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-view') === viewName);
    });
    document.querySelectorAll('.studio-view').forEach((sec) => {
      sec.classList.toggle('active', sec.id === `view-${viewName}`);
    });
  }

  document.querySelectorAll('.nav-tab[data-view]').forEach((btn) => {
    btn.addEventListener('click', () => switchView(btn.getAttribute('data-view')));
  });

  // -------------------------------------------------------------------------
  // Gestion de Clientes y Deteccion de Similitud (ej. Compucad vs Compucat)
  // -------------------------------------------------------------------------
  async function loadClients(preferredClientId = null) {
    try {
      const res = await fetch('/api/clients');
      const data = await res.json();
      studioState.clients = data.clients || [];
      renderClientSelectors(preferredClientId);
    } catch {
      studioState.clients = [];
      renderClientSelectors();
    }
  }

  function renderClientSelectors(preferredClientId = null) {
    const list = studioState.clients;

    // 1. Selector del Asistente Principal
    const selectWrap = $('existingClientSelectWrap');
    const inputWrap = $('newClientInputWrap');
    const select = $('clientModeSelect');

    if (list.length === 0) {
      selectWrap.style.display = 'none';
      inputWrap.style.display = 'flex';
      $('clientNameLabel').innerHTML = 'Nombre del cliente (primera vez) <span class="req-mark">(obligatorio)</span>';
    } else {
      selectWrap.style.display = 'flex';
      $('clientNameLabel').innerHTML = 'Nuevo cliente <span class="req-mark">(obligatorio)</span>';
      const prevVal = preferredClientId || select.value;
      select.innerHTML = [
        ...list.map((c) => `<option value="${esc(c.id)}">${esc(c.name)}</option>`),
        `<option value="__new__">+ Registrar nuevo cliente...</option>`
      ].join('');

      if (prevVal && (prevVal === '__new__' || list.some((c) => c.id === prevVal))) {
        select.value = prevVal;
      } else {
        select.value = list[0].id;
      }
      inputWrap.style.display = select.value === '__new__' ? 'flex' : 'none';
    }

    // 2. Selector en Importar JSON
    const impSelectWrap = $('importClientSelectWrap');
    const impInputWrap = $('importClientInputWrap');
    const impSelect = $('importClientSelect');

    if (list.length === 0) {
      impSelectWrap.style.display = 'none';
      impInputWrap.style.display = 'flex';
    } else {
      impSelectWrap.style.display = 'flex';
      const prevImp = preferredClientId || impSelect.value;
      impSelect.innerHTML = [
        ...list.map((c) => `<option value="${esc(c.id)}">${esc(c.name)}</option>`),
        `<option value="__new__">+ Registrar nuevo cliente...</option>`
      ].join('');
      if (prevImp && (prevImp === '__new__' || list.some((c) => c.id === prevImp))) {
        impSelect.value = prevImp;
      } else {
        impSelect.value = list[0].id;
      }
      impInputWrap.style.display = impSelect.value === '__new__' ? 'flex' : 'none';
    }

    updateSummaryAndPreview();
  }

  function getSelectedWizardClient() {
    if (studioState.clients.length > 0 && $('clientModeSelect').value !== '__new__') {
      const id = $('clientModeSelect').value;
      const found = studioState.clients.find((c) => c.id === id);
      return { clientId: id, clientName: found ? found.name : '', isNew: false };
    }
    const typed = $('clientNameInput').value.trim();
    return {
      clientId: null,
      clientName: typed,
      isNew: true,
      forceNewClient: studioState.confirmedNewClientName.toLowerCase() === typed.toLowerCase() && typed.length > 0
    };
  }

  function getSelectedImportClient() {
    if (studioState.clients.length > 0 && $('importClientSelect').value !== '__new__') {
      const id = $('importClientSelect').value;
      const found = studioState.clients.find((c) => c.id === id);
      return { clientId: id, clientName: found ? found.name : '', isNew: false };
    }
    const typed = $('importClientName').value.trim();
    return {
      clientId: null,
      clientName: typed,
      isNew: true,
      forceNewClient: studioState.confirmedImportNewClientName.toLowerCase() === typed.toLowerCase() && typed.length > 0
    };
  }

  function setupSimilarityChecker({ inputId, selectId, alertId, textId, actionsId, onConfirmNew, onUseExisting }) {
    let timer = null;
    const input = $(inputId);
    const alertBox = $(alertId);
    const textEl = $(textId);
    const actionsEl = $(actionsId);

    async function runCheck() {
      const val = input.value.trim();
      if (val.length < 3 || studioState.clients.length === 0) {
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
          textEl.innerHTML = `El cliente <strong>"${esc(data.exactMatch.name)}"</strong> ya existe. Se seleccionará su expediente existente.`;
          actionsEl.innerHTML = `<button type="button" class="btn btn-primary btn-sm" data-use-id="${esc(data.exactMatch.id)}">Seleccionar "${esc(data.exactMatch.name)}"</button>`;
          alertBox.classList.add('visible');
        } else if (Array.isArray(data.similarMatches) && data.similarMatches.length > 0) {
          const best = data.similarMatches[0].client;
          textEl.innerHTML = `Ya existe registrado el cliente <strong>"${esc(best.name)}"</strong> y es muy similar a <strong>"${esc(val)}"</strong>. ¿Se trata del mismo cliente o es un cliente diferente?`;
          actionsEl.innerHTML = `
            <button type="button" class="btn btn-primary btn-sm" data-use-id="${esc(best.id)}">Es el mismo: usar "${esc(best.name)}"</button>
            <button type="button" class="btn btn-ghost btn-sm" data-keep-new="1">Es otro cliente: registrar "${esc(val)}"</button>
          `;
          alertBox.classList.add('visible');
        } else {
          alertBox.classList.remove('visible');
        }

        actionsEl.querySelectorAll('[data-use-id]').forEach((btn) => {
          btn.addEventListener('click', () => {
            const existingId = btn.getAttribute('data-use-id');
            alertBox.classList.remove('visible');
            input.value = '';
            onUseExisting(existingId);
          });
        });

        const keepBtn = actionsEl.querySelector('[data-keep-new]');
        if (keepBtn) {
          keepBtn.addEventListener('click', () => {
            onConfirmNew(val);
            alertBox.classList.remove('visible');
          });
        }
      } catch {
        // Ignorar errores de red temporales
      }
    }

    input.addEventListener('input', () => {
      onConfirmNew('');
      clearTimeout(timer);
      timer = setTimeout(runCheck, 260);
    });

    if (selectId) {
      $(selectId).addEventListener('change', (e) => {
        const isNew = e.target.value === '__new__';
        input.closest('.field').style.display = isNew ? 'flex' : 'none';
        if (!isNew) alertBox.classList.remove('visible');
        else input.focus();
        updateSummaryAndPreview();
      });
    }
  }

  setupSimilarityChecker({
    inputId: 'clientNameInput',
    selectId: 'clientModeSelect',
    alertId: 'clientSimilarityAlert',
    textId: 'clientSimilarityText',
    actionsId: 'clientSimilarityActions',
    onConfirmNew: (name) => {
      studioState.confirmedNewClientName = name;
      updateSummaryAndPreview();
    },
    onUseExisting: (id) => {
      renderClientSelectors(id);
    }
  });

  setupSimilarityChecker({
    inputId: 'importClientName',
    selectId: 'importClientSelect',
    alertId: 'importSimilarityAlert',
    textId: 'importSimilarityText',
    actionsId: 'importSimilarityActions',
    onConfirmNew: (name) => {
      studioState.confirmedImportNewClientName = name;
    },
    onUseExisting: (id) => {
      $('importClientSelect').value = id;
      $('importClientInputWrap').style.display = 'none';
    }
  });

  // -------------------------------------------------------------------------
  // Carga del Catalogo real de Monkey365 (Collectors + Rulesets)
  // -------------------------------------------------------------------------
  async function loadCatalog() {
    try {
      const res = await fetch('/api/catalog');
      const catalog = await res.json();
      studioState.catalog = catalog;

      const statusLabel = $('engineStatusLabel');
      if (catalog.engineFound) {
        statusLabel.textContent = `${catalog.collectors.length} collectors · ${catalog.rulesets.length} rulesets disponibles`;
      } else {
        statusLabel.textContent = 'Modo visor (motor local no detectado)';
      }

      syncPlatformUI();
    } catch (err) {
      $('engineStatusLabel').textContent = `Error al cargar catálogo: ${err.message}`;
    }
  }

  function getRelevantProviders() {
    if (studioState.instance === 'FullStack') {
      return ['EntraID', 'Microsoft365', 'Azure'];
    }
    if (studioState.instance === 'Azure') {
      return $('includeEntraCheck').checked ? ['Azure', 'EntraID'] : ['Azure'];
    }
    if (studioState.instance === 'Microsoft365') {
      return $('includeEntraCheck').checked ? ['Microsoft365', 'EntraID'] : ['Microsoft365'];
    }
    return ['EntraID'];
  }

  function getAvailableServices() {
    if (!studioState.catalog) return [];
    const byProv = studioState.catalog.servicesByProvider || {};
    if (studioState.instance === 'FullStack') {
      return [...new Set([...(byProv.Microsoft365 || []), ...(byProv.Azure || [])])].sort();
    }
    if (studioState.instance === 'Azure') return byProv.Azure || [];
    if (studioState.instance === 'Microsoft365') return byProv.Microsoft365 || [];
    return byProv.EntraID || [];
  }

  function getAvailableCollectors() {
    if (!studioState.catalog) return [];
    const provs = new Set(getRelevantProviders());
    return (studioState.catalog.collectors || []).filter((c) => provs.has(c.provider));
  }

  function syncPlatformUI() {
    const inst = studioState.instance;
    $('azureScopeRow').style.display = inst === 'Azure' || inst === 'FullStack' ? 'grid' : 'none';
    $('m365ScopeRow').style.display = inst === 'Microsoft365' || inst === 'FullStack' ? 'grid' : 'none';
    $('includeEntraWrap').style.display = inst === 'EntraID' || inst === 'FullStack' ? 'none' : 'flex';

    const services = getAvailableServices();
    studioState.selectedServices = new Set(services);

    const collectors = getAvailableCollectors();
    studioState.selectedCollectorIds = new Set(collectors.map((c) => c.id));

    renderServiceChips();
    renderCollectorsGrid();
    renderRulesetOptions();
    updateSummaryAndPreview();
  }

  function renderServiceChips() {
    const container = $('serviceChipsContainer');
    const services = getAvailableServices();
    if (!services.length) {
      container.innerHTML = `<span class="step-desc">Todos los collectors de identidad de Entra ID están incluidos.</span>`;
      return;
    }

    container.innerHTML = services
      .map((srv) => {
        const active = studioState.selectedServices.has(srv);
        return `<button type="button" class="service-chip ${active ? 'selected' : ''}" data-srv="${esc(srv)}">${esc(srv)}</button>`;
      })
      .join('');

    container.querySelectorAll('[data-srv]').forEach((chip) => {
      chip.addEventListener('click', () => {
        const s = chip.getAttribute('data-srv');
        if (studioState.selectedServices.has(s)) studioState.selectedServices.delete(s);
        else studioState.selectedServices.add(s);
        renderServiceChips();
        renderCollectorsGrid();
        updateSummaryAndPreview();
      });
    });
  }

  function renderCollectorsGrid() {
    const grid = $('collectorsGrid');
    if (!studioState.granularMode) return;

    const q = studioState.collectorSearch.trim().toLowerCase();
    const list = getAvailableCollectors().filter((c) => {
      if (studioState.instance !== 'EntraID' && c.provider === studioState.instance) {
        const matchesService = c.groups.some((g) => studioState.selectedServices.has(g));
        if (!matchesService && studioState.selectedServices.size > 0) return false;
      }
      if (!q) return true;
      return (
        c.id.toLowerCase().includes(q) ||
        c.collectorName.toLowerCase().includes(q) ||
        c.description.toLowerCase().includes(q) ||
        c.resource.toLowerCase().includes(q)
      );
    });

    grid.innerHTML = list
      .map((c) => {
        const checked = studioState.selectedCollectorIds.has(c.id);
        return `
          <label class="collector-item ${checked ? 'checked' : ''}">
            <input type="checkbox" data-cid="${esc(c.id)}" ${checked ? 'checked' : ''} />
            <div>
              <div class="collector-meta-title">${esc(c.resource)} · <code>${esc(c.id)}</code></div>
              <div class="collector-meta-sub">${esc(c.description)}</div>
            </div>
          </label>`;
      })
      .join('');

    grid.querySelectorAll('[data-cid]').forEach((chk) => {
      chk.addEventListener('change', () => {
        const cid = chk.getAttribute('data-cid');
        if (chk.checked) studioState.selectedCollectorIds.add(cid);
        else studioState.selectedCollectorIds.delete(cid);
        chk.closest('.collector-item').classList.toggle('checked', chk.checked);
        updateSummaryAndPreview();
      });
    });
  }

  function renderRulesetOptions() {
    const select = $('rulesetSelect');
    if (!studioState.catalog) return;

    if (studioState.instance === 'FullStack') {
      select.innerHTML = `<option value="ALL_BENCHMARKS" data-label="Todos (Rules 365 + CIS M365 v7.0 + CIS Azure v6.0)">Automático: Rules 365 + CIS M365 v7.0 + CIS Azure v6.0 (todas las reglas)</option>`;
      return;
    }

    const allRulesets = studioState.catalog.rulesets || [];
    const sorted = [...allRulesets].sort((a, b) => {
      const aMatch = a.targetInstance === studioState.instance ? 0 : 1;
      const bMatch = b.targetInstance === studioState.instance ? 0 : 1;
      return aMatch - bMatch;
    });

    select.innerHTML = sorted
      .map((r) => {
        const displayFw = r.frameworkName === 'Rules 365' || !r.version
          ? r.frameworkName
          : `${r.frameworkName} v${r.version}`;
        return `<option value="${esc(r.fullPath)}" data-label="${esc(displayFw)}">${esc(displayFw)} (${r.ruleCount} reglas)</option>`;
      })
      .join('');
  }

  // -------------------------------------------------------------------------
  // Construccion de Configuracion y Vista Previa PowerShell
  // -------------------------------------------------------------------------
  function collectWizardConfig() {
    const allServices = getAvailableServices();
    const byProv = studioState.catalog?.servicesByProvider || {};
    let collectGroups = [];
    let m365CollectGroups = [];
    let azureCollectGroups = ['All'];

    if (studioState.instance === 'FullStack') {
      const m365All = byProv.Microsoft365 || [];
      const azAll = byProv.Azure || [];
      m365CollectGroups = m365All.filter((s) => studioState.selectedServices.has(s));
      const azSel = azAll.filter((s) => studioState.selectedServices.has(s));
      azureCollectGroups = azSel.length === azAll.length || azSel.length === 0 ? ['All'] : azSel;
      collectGroups = studioState.selectedServices.size === allServices.length ? ['All'] : [...studioState.selectedServices];
    } else if (studioState.instance === 'Azure') {
      if (studioState.selectedServices.size === allServices.length || studioState.selectedServices.size === 0) {
        collectGroups = ['All'];
      } else {
        collectGroups = [...studioState.selectedServices];
      }
    } else if (studioState.instance === 'Microsoft365') {
      collectGroups = [...studioState.selectedServices];
    }

    let includeCollectors = [];
    if (studioState.granularMode) {
      includeCollectors = [...studioState.selectedCollectorIds];
    }

    const extraExports = [...document.querySelectorAll('.extra-export:checked')].map((el) => el.value);
    const clientInfo = getSelectedWizardClient();

    return {
      clientId: clientInfo.clientId,
      clientName: clientInfo.clientName,
      forceNewClient: Boolean(clientInfo.forceNewClient),
      scanTitle: $('scanTitleInput').value.trim(),
      instance: studioState.instance,
      environment: $('environmentSelect').value,
      includeEntraID: studioState.instance === 'EntraID' || studioState.instance === 'FullStack' ? true : $('includeEntraCheck').checked,
      allSubscriptions: $('allSubscriptionsCheck').checked,
      subscriptions: $('subscriptionsInput').value.trim(),
      resourceGroups: $('resourceGroupsInput').value.trim(),
      spoSites: $('spoSitesInput').value.trim(),
      authMode: studioState.authMode,
      tenantId: $('tenantIdInput').value.trim(),
      userPrincipalName: $('upnInput').value.trim(),
      clientIdApp: $('clientIdInput').value.trim(),
      clientSecret: $('clientSecretInput').value,
      certificatePath: $('certPathInput').value.trim(),
      certificatePassword: $('certPassInput').value,
      collectGroups,
      m365CollectGroups,
      azureCollectGroups,
      includeCollectors,
      rulesetPath: $('rulesetSelect').value,
      threads: Number($('threadsInput').value) || 2,
      auditorName: $('auditorInput').value.trim(),
      exportFormats: ['JSON', ...extraExports],
      compress: $('compressCheck').checked
    };
  }

  let previewTimer = null;
  function updateSummaryAndPreview() {
    const cfg = collectWizardConfig();
    const authNames = {
      interactive: 'Interactiva',
      devicecode: 'Device code',
      clientsecret: 'Client secret',
      certificate: 'Certificado (.pfx)'
    };

    $('sumClient').textContent = cfg.clientName || 'Sin especificar';
    $('sumTitle').textContent = cfg.scanTitle || 'Sin asignar';
    $('sumInstance').textContent =
      cfg.instance === 'FullStack'
        ? 'Completo (Entra ID + M365 + Azure)'
        : cfg.instance === 'EntraID'
          ? 'Microsoft Entra ID'
          : `${cfg.instance}${cfg.includeEntraID ? ' + Entra ID' : ''}`;
    $('sumAuth').textContent = authNames[cfg.authMode] || cfg.authMode;
    $('sumCollectors').textContent = studioState.granularMode
      ? `${cfg.includeCollectors.length} collector(s)`
      : cfg.collectGroups.includes('All')
        ? 'Todos los servicios'
        : `${cfg.collectGroups.length || 'Todos'} servicio(s)`;

    const selOpt = $('rulesetSelect').selectedOptions[0];
    $('sumRuleset').textContent = selOpt ? selOpt.getAttribute('data-label') : 'Predeterminado';

    clearTimeout(previewTimer);
    previewTimer = setTimeout(async () => {
      try {
        const res = await fetch('/api/assessment/preview', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ ...cfg, clientId: cfg.clientIdApp })
        });
        const data = await res.json();
        $('psPreviewBox').textContent = data.command || '';
      } catch {
        // Ignorar fallos temporales
      }
    }, 120);
  }

  // Eventos del Wizard
  document.querySelectorAll('#platformCards .platform-card').forEach((card) => {
    card.addEventListener('click', () => {
      document.querySelectorAll('#platformCards .platform-card').forEach((c) => c.classList.remove('selected'));
      card.classList.add('selected');
      studioState.instance = card.getAttribute('data-instance');
      syncPlatformUI();
    });
  });

  document.querySelectorAll('#authModePills .auth-pill').forEach((pill) => {
    pill.addEventListener('click', () => {
      document.querySelectorAll('#authModePills .auth-pill').forEach((p) => p.classList.remove('selected'));
      pill.classList.add('selected');
      const mode = pill.getAttribute('data-auth');
      studioState.authMode = mode;

      document.querySelectorAll('.auth-extra').forEach((el) => (el.style.display = 'none'));
      if (mode === 'interactive') {
        document.querySelectorAll('.auth-interactive').forEach((el) => (el.style.display = 'flex'));
      } else if (mode === 'clientsecret') {
        document.querySelectorAll('.auth-sp, .auth-secret').forEach((el) => (el.style.display = 'flex'));
      } else if (mode === 'certificate') {
        document.querySelectorAll('.auth-sp, .auth-cert').forEach((el) => (el.style.display = 'flex'));
      }
      updateSummaryAndPreview();
    });
  });

  $('allSubscriptionsCheck').addEventListener('change', (e) => {
    $('specificSubsField').style.display = e.target.checked ? 'none' : 'flex';
    updateSummaryAndPreview();
  });

  $('includeEntraCheck').addEventListener('change', () => {
    renderCollectorsGrid();
    updateSummaryAndPreview();
  });

  $('selectAllServicesBtn').addEventListener('click', () => {
    studioState.selectedServices = new Set(getAvailableServices());
    studioState.selectedCollectorIds = new Set(getAvailableCollectors().map((c) => c.id));
    renderServiceChips();
    renderCollectorsGrid();
    updateSummaryAndPreview();
  });

  $('clearServicesBtn').addEventListener('click', () => {
    studioState.selectedServices.clear();
    studioState.selectedCollectorIds.clear();
    renderServiceChips();
    renderCollectorsGrid();
    updateSummaryAndPreview();
  });

  $('granularCollectorsToggle').addEventListener('change', (e) => {
    studioState.granularMode = e.target.checked;
    $('granularCollectorsWrap').style.display = studioState.granularMode ? 'block' : 'none';
    if (studioState.granularMode) renderCollectorsGrid();
    updateSummaryAndPreview();
  });

  $('collectorSearchInput').addEventListener('input', (e) => {
    studioState.collectorSearch = e.target.value;
    if (!studioState.granularMode && studioState.collectorSearch.trim()) {
      studioState.granularMode = true;
      $('granularCollectorsToggle').checked = true;
      $('granularCollectorsWrap').style.display = 'block';
    }
    renderCollectorsGrid();
  });

  $('clientNameInput').addEventListener('input', () => {
    $('clientNameInput').classList.remove('input-invalid');
    $('clientValidationMsg').classList.remove('visible');
    updateSummaryAndPreview();
  });

  $('scanTitleInput').addEventListener('input', () => {
    $('scanTitleInput').classList.remove('input-invalid');
    $('titleValidationMsg').classList.remove('visible');
    updateSummaryAndPreview();
  });

  [
    'environmentSelect', 'subscriptionsInput', 'resourceGroupsInput',
    'spoSitesInput', 'tenantIdInput', 'upnInput', 'clientIdInput', 'certPathInput',
    'rulesetSelect', 'threadsInput', 'auditorInput', 'compressCheck'
  ].forEach((id) => {
    const el = $(id);
    if (el) el.addEventListener('input', updateSummaryAndPreview);
    if (el) el.addEventListener('change', updateSummaryAndPreview);
  });

  document.querySelectorAll('.extra-export').forEach((chk) => {
    chk.addEventListener('change', updateSummaryAndPreview);
  });

  $('copyPsCmdBtn').addEventListener('click', async () => {
    await navigator.clipboard.writeText($('psPreviewBox').textContent);
    $('copyPsCmdBtn').textContent = 'Copiado';
    setTimeout(() => ($('copyPsCmdBtn').textContent = 'Copiar'), 1500);
  });

  $('quickDemoBtn').addEventListener('click', () => {
    switchView('dashboard');
    if (studioState.scans.length) {
      openScanInDashboard(studioState.scans[0].id);
    }
  });

  // -------------------------------------------------------------------------
  // Ejecucion en Vivo y Validacion Obligatoria antes de Iniciar
  // -------------------------------------------------------------------------
  function appendConsoleLine(text) {
    const box = $('liveConsoleBox');
    const div = document.createElement('div');
    let cls = 'log-line';
    if (text.includes('[ERROR]')) cls += ' err';
    else if (text.includes('[WARN]')) cls += ' warn';
    else if (text.includes('[STUDIO')) cls += ' studio';
    div.className = cls;
    div.textContent = text;
    box.appendChild(div);
    box.scrollTop = box.scrollHeight;
  }

  function connectSse() {
    const ev = new EventSource('/api/assessment/stream');

    ev.addEventListener('state', (e) => {
      const st = JSON.parse(e.data);
      $('liveBadge').style.display = st.running ? 'inline-block' : 'none';
      $('stopAssessmentBtn').style.display = st.running ? 'inline-flex' : 'none';
      if (Array.isArray(st.logs) && st.logs.length) {
        $('liveConsoleBox').innerHTML = '';
        st.logs.forEach((l) => appendConsoleLine(l.text));
      }
      if (st.deviceCode) showDeviceCode(st.deviceCode);
    });

    ev.addEventListener('started', () => {
      $('liveConsoleBox').innerHTML = '';
      $('deviceCodeBanner').style.display = 'none';
      $('openFinishedReportBtn').style.display = 'none';
      $('liveBadge').style.display = 'inline-block';
      $('stopAssessmentBtn').style.display = 'inline-flex';
      $('consoleStatusText').textContent = 'Ejecutando evaluación en segundo plano.';
    });

    ev.addEventListener('log', (e) => {
      const payload = JSON.parse(e.data);
      appendConsoleLine(payload.text);
    });

    ev.addEventListener('devicecode', (e) => {
      showDeviceCode(JSON.parse(e.data));
    });

    ev.addEventListener('finished', async (e) => {
      const data = JSON.parse(e.data);
      $('liveBadge').style.display = 'none';
      $('stopAssessmentBtn').style.display = 'none';
      $('deviceCodeBanner').style.display = 'none';

      if (data.resultScanId) {
        $('consoleStatusText').textContent = 'Ejecución finalizada. El reporte se guardó en el expediente del cliente.';
        await loadClients();
        await refreshScansList();
        const btn = $('openFinishedReportBtn');
        btn.style.display = 'inline-flex';
        btn.onclick = () => {
          switchView('dashboard');
          openScanInDashboard(data.resultScanId);
        };
      } else {
        $('consoleStatusText').textContent = data.error || 'Ejecución finalizada.';
      }
    });
  }

  function showDeviceCode(dc) {
    if (!dc || !dc.code) return;
    $('deviceCodeValue').textContent = dc.code;
    $('deviceCodeBanner').style.display = 'flex';
    $('copyDeviceCodeBtn').onclick = async () => {
      await navigator.clipboard.writeText(dc.code);
      window.open(dc.url || 'https://microsoft.com/devicelogin', '_blank');
    };
  }

  function readFileAsDataUrl(file) {
    return new Promise((resolve) => {
      if (!file) return resolve('');
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ''));
      reader.onerror = () => resolve('');
      reader.readAsDataURL(file);
    });
  }

  $('startAssessmentBtn').addEventListener('click', async () => {
    const cfg = collectWizardConfig();
    let hasError = false;

    if (!cfg.clientName) {
      $('clientNameInput').classList.add('input-invalid');
      $('clientValidationMsg').classList.add('visible');
      hasError = true;
    }
    if (!cfg.scanTitle) {
      $('scanTitleInput').classList.add('input-invalid');
      $('titleValidationMsg').classList.add('visible');
      hasError = true;
    }

    if (hasError) {
      const targetEl = !cfg.clientName ? $('clientNameInput') : $('scanTitleInput');
      targetEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
      targetEl.focus();
      return;
    }

    if ((cfg.authMode === 'clientsecret' || cfg.authMode === 'certificate') && (!cfg.tenantId || !cfg.clientIdApp)) {
      alert('Para usar Service Principal debes ingresar el Tenant ID y el Application (Client) ID.');
      return;
    }

    try {
      const logoFile = $('clientLogoFileInput')?.files?.[0] || null;
      const clientLogo = await readFileAsDataUrl(logoFile);

      const payload = {
        ...cfg,
        clientId: cfg.clientId,
        clientLogo: clientLogo || undefined,
        appClientId: cfg.clientIdApp
      };
      // Compatibilidad con ps-runner.ps1 que lee cfg.clientId para SP cuando aplica
      if (cfg.authMode === 'clientsecret' || cfg.authMode === 'certificate') {
        payload.spClientId = cfg.clientIdApp;
      }

      const res = await fetch('/api/assessment/start', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
      });
      const out = await res.json();

      if (res.status === 409 && out.needsClientConfirmation) {
        // Mostrar confirmacion de coincidencia aproximada (ej. Compucad vs Compucat)
        const best = out.similarMatches[0];
        $('clientSimilarityText').innerHTML =
          `Ya existe registrado el cliente <strong>"${esc(best.name)}"</strong> y es muy parecido a <strong>"${esc(out.proposedName)}"</strong>. Confirma antes de iniciar:`;
        $('clientSimilarityActions').innerHTML = `
          <button type="button" class="btn btn-primary btn-sm" id="confirmSameClientBtn">Es el mismo: usar "${esc(best.name)}" e iniciar</button>
          <button type="button" class="btn btn-ghost btn-sm" id="confirmDifferentClientBtn">Es otro cliente: crear "${esc(out.proposedName)}" e iniciar</button>
        `;
        const alertBox = $('clientSimilarityAlert');
        alertBox.classList.add('visible');
        alertBox.scrollIntoView({ behavior: 'smooth', block: 'center' });

        $('confirmSameClientBtn').onclick = async () => {
          alertBox.classList.remove('visible');
          $('clientNameInput').value = '';
          renderClientSelectors(best.id);
          $('startAssessmentBtn').click();
        };
        $('confirmDifferentClientBtn').onclick = async () => {
          alertBox.classList.remove('visible');
          studioState.confirmedNewClientName = out.proposedName;
          $('startAssessmentBtn').click();
        };
        return;
      }

      if (!res.ok) {
        alert(out.error || 'No se pudo iniciar el escaneo.');
        return;
      }

      await loadClients(cfg.clientId || null);
      switchView('console');
    } catch (err) {
      alert(`Error al iniciar: ${err.message}`);
    }
  });

  $('stopAssessmentBtn').addEventListener('click', async () => {
    await fetch('/api/assessment/stop', { method: 'POST' });
  });

  // -------------------------------------------------------------------------
  // Historial Agrupado por Cliente con Fecha + Importador JSON
  // -------------------------------------------------------------------------
  function groupScansByClient(scans) {
    const groups = new Map();
    for (const s of scans) {
      const cName = s.clientName || (s.isDemo ? 'Ejemplos / Demostración' : 'Sin cliente asignado');
      if (!groups.has(cName)) groups.set(cName, []);
      groups.get(cName).push(s);
    }
    return [...groups.entries()];
  }

  async function refreshScansList() {
    const res = await fetch('/api/scans');
    const data = await res.json();
    studioState.scans = data.scans || [];

    const grouped = groupScansByClient(studioState.scans);

    // 1. Selector en Resultados agrupado por Cliente con fecha
    const sel = $('dashboardScanSelect');
    sel.innerHTML = grouped
      .map(([clientName, items]) => `
        <optgroup label="Cliente: ${esc(clientName)}">
          ${items.map((s) => {
            const dt = new Date(s.createdAt).toLocaleString('es-MX', { dateStyle: 'short', timeStyle: 'short' });
            return `<option value="${esc(s.id)}">${esc(s.name)} — ${esc(dt)}</option>`;
          }).join('')}
        </optgroup>
      `)
      .join('');

    if (studioState.currentReport?.id) {
      sel.value = studioState.currentReport.id;
    }

    // 2. Filtro de clientes en Historial
    const filterSel = $('historyClientFilter');
    const prevFilter = studioState.historyClientFilter;
    filterSel.innerHTML = [
      `<option value="all">Todos los clientes (${grouped.length})</option>`,
      ...grouped.map(([clientName, items]) => `<option value="${esc(clientName)}">${esc(clientName)} (${items.length})</option>`)
    ].join('');
    if ([...filterSel.options].some((o) => o.value === prevFilter)) {
      filterSel.value = prevFilter;
    } else {
      studioState.historyClientFilter = 'all';
    }

    renderHistoryGroups(grouped);
  }

  function renderHistoryGroups(grouped) {
    const hist = $('historyListContainer');
    const filteredGroups = studioState.historyClientFilter === 'all'
      ? grouped
      : grouped.filter(([cName]) => cName === studioState.historyClientFilter);

    if (!filteredGroups.length) {
      hist.innerHTML = `<div class="empty-state">No hay assessments registrados aún.</div>`;
      return;
    }

    hist.innerHTML = filteredGroups
      .map(([clientName, items]) => `
        <div class="client-group-block">
          <div class="client-group-header">
            <div>
              <span class="eyebrow">Cliente</span>
              <h3 style="font-size:0.98rem;font-weight:600;color:#f6f3ee;margin-top:2px;">${esc(clientName)}</h3>
            </div>
            <span class="step-desc">${items.length} assessment(s)</span>
          </div>
          <div style="display:flex;flex-direction:column;gap:8px;">
            ${items.map((s) => {
              const fullDate = new Date(s.createdAt).toLocaleString('es-MX', {
                year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit'
              });
              return `
                <div class="glass-card" style="padding:13px 16px;display:flex;align-items:center;justify-content:space-between;gap:14px;flex-wrap:wrap;">
                  <div>
                    <div style="font-weight:600;font-size:0.88rem;color:#f4f1ec;">
                      ${s.isDemo ? '<span class="pill-badge gold" style="margin-right:8px;">Demo</span>' : ''}${esc(s.name)}
                    </div>
                    <div style="font-size:0.75rem;color:var(--text-dim);margin-top:3px;">
                      Fecha: <strong style="color:var(--text-muted);font-weight:500;">${esc(fullDate)}</strong> · ${esc(s.provider)} · Tenant: ${esc(s.tenantName)} · ${s.recordCount} registros
                    </div>
                  </div>
                  <div style="display:flex;gap:8px;">
                    <button type="button" class="btn btn-primary btn-sm" data-open-scan="${esc(s.id)}">Abrir</button>
                    ${!s.isDemo ? `<button type="button" class="btn btn-danger btn-sm" data-del-scan="${esc(s.id)}">Eliminar</button>` : ''}
                  </div>
                </div>`;
            }).join('')}
          </div>
        </div>
      `)
      .join('');

    hist.querySelectorAll('[data-open-scan]').forEach((btn) => {
      btn.addEventListener('click', () => {
        switchView('dashboard');
        openScanInDashboard(btn.getAttribute('data-open-scan'));
      });
    });

    hist.querySelectorAll('[data-del-scan]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const id = btn.getAttribute('data-del-scan');
        await fetch(`/api/scans/${encodeURIComponent(id)}`, { method: 'DELETE' });
        await refreshScansList();
      });
    });
  }

  $('historyClientFilter').addEventListener('change', (e) => {
    studioState.historyClientFilter = e.target.value;
    renderHistoryGroups(groupScansByClient(studioState.scans));
  });

  function mountDashboardReport(report) {
    studioState.currentReport = report;
    window.MonkeyReportEngine.renderReport($('dashboardMountRoot'), report, {
      onUploadClientLogo: async (logoDataUri) => {
        await fetch('/api/clients/logo', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            scanId: report.id,
            clientId: report.clientId,
            clientName: report.clientName || report.tenantName,
            logoDataUri
          })
        });
        report.clientLogo = logoDataUri;
        await loadClients(report.clientId || null);
      },
      onExportExecutiveHtml: async (customDocHtml) => {
        const res = await fetch('/api/export-executive-html', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ report, customDocHtml })
        });
        const out = await res.json();
        if (!res.ok) {
          alert(`Error exportando informe: ${out.error}`);
          return;
        }
        const blob = new Blob([out.html], { type: 'text/html;charset=utf-8' });
        const blobUrl = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = blobUrl;
        a.download = out.fileName || 'informe-ejecutivo.html';
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(blobUrl);
      }
    });
  }

  async function openScanInDashboard(scanId) {
    if (!scanId) return;
    $('dashboardScanSelect').value = scanId;
    const res = await fetch(`/api/scans/${encodeURIComponent(scanId)}`);
    if (!res.ok) return;
    const report = await res.json();
    mountDashboardReport(report);
  }

  $('dashboardScanSelect').addEventListener('change', (e) => {
    openScanInDashboard(e.target.value);
  });

  $('goUploadJsonBtn').addEventListener('click', () => switchView('history'));
  $('refreshHistoryBtn').addEventListener('click', refreshScansList);

  $('importJsonBtn').addEventListener('click', async () => {
    const fileInput = $('importJsonFileInput');
    const file = fileInput.files?.[0];
    const customName = $('importCustomName').value.trim();
    const clientInfo = getSelectedImportClient();

    if (!clientInfo.clientName) {
      alert('Selecciona o escribe el nombre del cliente primero.');
      return;
    }
    if (!customName) {
      alert('Asigna un nombre al assessment antes de importarlo.');
      $('importCustomName').focus();
      return;
    }
    if (!file) {
      alert('Selecciona un archivo .json de resultados para importar.');
      return;
    }

    const content = await file.text();
    const res = await fetch('/api/scans/import', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        fileName: file.name,
        customName,
        clientId: clientInfo.clientId,
        clientName: clientInfo.clientName,
        forceNewClient: Boolean(clientInfo.forceNewClient),
        content
      })
    });
    const out = await res.json();

    if (res.status === 409 && out.needsClientConfirmation) {
      const best = out.similarMatches[0];
      $('importSimilarityText').innerHTML =
        `Ya existe el cliente <strong>"${esc(best.name)}"</strong>, muy similar a <strong>"${esc(out.proposedName)}"</strong>. ¿Cómo deseas guardarlo?`;
      $('importSimilarityActions').innerHTML = `
        <button type="button" class="btn btn-primary btn-sm" id="impUseSameBtn">Usar "${esc(best.name)}"</button>
        <button type="button" class="btn btn-ghost btn-sm" id="impCreateDiffBtn">Crear "${esc(out.proposedName)}"</button>
      `;
      $('importSimilarityAlert').classList.add('visible');
      $('impUseSameBtn').onclick = () => {
        $('importSimilarityAlert').classList.remove('visible');
        $('importClientName').value = '';
        renderClientSelectors(best.id);
        $('importJsonBtn').click();
      };
      $('impCreateDiffBtn').onclick = () => {
        $('importSimilarityAlert').classList.remove('visible');
        studioState.confirmedImportNewClientName = out.proposedName;
        $('importJsonBtn').click();
      };
      return;
    }

    if (!res.ok) {
      alert(`Error al importar JSON: ${out.error}`);
      return;
    }

    fileInput.value = '';
    $('importCustomName').value = '';
    $('importClientName').value = '';
    await loadClients(out.clientId || null);
    await refreshScansList();
    switchView('dashboard');
    $('dashboardScanSelect').value = out.id;
    mountDashboardReport(out);
  });

  // Exportacion a archivo HTML independiente
  $('exportStandaloneHtmlBtn').addEventListener('click', async () => {
    if (!studioState.currentReport) return;
    const btn = $('exportStandaloneHtmlBtn');
    const originalText = btn.textContent;
    btn.textContent = 'Generando...';

    try {
      const res = await fetch('/api/export-html', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ report: studioState.currentReport })
      });
      const out = await res.json();
      if (!res.ok) throw new Error(out.error || 'Fallo al exportar HTML');

      const blob = new Blob([out.html], { type: 'text/html;charset=utf-8' });
      const blobUrl = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = blobUrl;
      a.download = out.fileName || 'compucad-assessment-365.html';
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(blobUrl);

      btn.textContent = 'HTML descargado';
      setTimeout(() => (btn.textContent = originalText), 2000);
    } catch (err) {
      alert(`Error exportando HTML: ${err.message}`);
      btn.textContent = originalText;
    }
  });

  // Suprimir titulo en encabezados del navegador al imprimir o guardar como PDF
  const originalDocTitle = document.title;
  window.addEventListener('beforeprint', () => {
    document.title = ' ';
  });
  window.addEventListener('afterprint', () => {
    document.title = originalDocTitle;
  });

  // Inicializacion
  (async function init() {
    await loadClients();
    await loadCatalog();
    await refreshScansList();
    if (studioState.scans.length > 0) {
      await openScanInDashboard(studioState.scans[0].id);
    }
    connectSse();
  })();
})();

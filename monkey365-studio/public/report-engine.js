/**
 * MonkeyReportEngine — motor de visualizacion de resultados.
 * Se usa dentro de Compucad Assessment 365 y embebido en los archivos HTML exportados.
 */
(function (global) {
  const SEV_COLORS = {
    Critical: '#b5544c',
    High: '#bf7a45',
    Medium: '#b89a55',
    Low: '#5f86a8',
    Info: '#7d8590'
  };

  const SEV_LABELS = { Critical: 'Crítica', High: 'Alta', Medium: 'Media', Low: 'Baja', Info: 'Informativa' };
  const STATUS_LABELS = { fail: 'No cumple', pass: 'Cumple', manual: 'Revisión manual' };

  const CLIENT_FALLBACK_DICT = [
    [/\bEnsure that\b/gi, 'Asegurar que'],
    [/\bEnsure\b/gi, 'Asegurar que'],
    [/\bis enabled for all\b/gi, 'esté habilitado para todos los'],
    [/\bis enabled\b/gi, 'esté habilitado'],
    [/\bare enabled\b/gi, 'estén habilitados'],
    [/\bis disabled\b/gi, 'esté deshabilitado'],
    [/\bare disabled\b/gi, 'estén deshabilitados'],
    [/\bis set to\b/gi, 'esté configurado en'],
    [/\bare set to\b/gi, 'estén configurados en'],
    [/\bis configured\b/gi, 'esté configurado'],
    [/\bis restricted\b/gi, 'esté restringido'],
    [/\bare restricted\b/gi, 'estén restringidos'],
    [/\bdo not allow\b/gi, 'no permitan'],
    [/\bcannot\b/gi, 'no puedan'],
    [/\bmultifactor authentication\b/gi, 'la autenticación multifactor (MFA)'],
    [/\bmulti-factor authentication\b/gi, 'la autenticación multifactor (MFA)'],
    [/\bGlobal Administrators\b/gi, 'Administradores Globales'],
    [/\bConditional Access policy\b/gi, 'la directiva de Acceso Condicional'],
    [/\bLegacy Authentication\b/gi, 'autenticación heredada (Legacy)'],
    [/\bSign in to\b/gi, 'Inicie sesión en'],
    [/\bNavigate to\b/gi, 'Navegue a'],
    [/\bBrowse to\b/gi, 'Diríjase a'],
    [/\bSelect\b/gi, 'Seleccione'],
    [/\bClick\b/gi, 'Haga clic en'],
    [/\bSave\b/gi, 'Guardar']
  ];

  function localFallbackTranslate(txt) {
    if (!txt) return '';
    let out = String(txt);
    for (const [re, rep] of CLIENT_FALLBACK_DICT) out = out.replace(re, rep);
    return out;
  }

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function sevLabel(s) { return SEV_LABELS[s] || s; }

  function cleanVisualFramework(str) {
    if (!str) return '';
    return String(str)
      .replace(/monkey\s*365(\s+for\s+entra\s+id)?(\s+v[0-9.]+)?/gi, 'Rules 365')
      .replace(/monkey\s+entra(\s+v[0-9.]+)?/gi, 'Rules 365');
  }

  function cleanEventCode(code) {
    return String(code || '').replace(/^Monkey365--?/i, 'rules365_');
  }

  function inferWorkload(provider, service) {
    const s = String(service || '').toLowerCase();
    const p = String(provider || '').toLowerCase();
    if (s.includes('exchange')) return 'Exchange Online';
    if (s.includes('teams')) return 'Microsoft Teams';
    if (s.includes('defender')) return 'Defender';
    if (s.includes('purview')) return 'Purview';
    if (s.includes('sharepoint') || s.includes('onedrive')) return 'SharePoint Online';
    if (s.includes('fabric') || s.includes('powerbi')) return 'Microsoft Fabric';
    if (s.includes('sway')) return 'Microsoft Sway';
    if (p === 'entraid' || s.includes('entra') || s.includes('conditional access')) return 'Entra ID';
    if (p === 'azure') return 'Azure';
    return service || provider || 'General';
  }

  function buildDonutSvg(bySeverity, totalFails) {
    const order = ['Critical', 'High', 'Medium', 'Low', 'Info'];
    const r = 66;
    const stroke = 10;
    const circ = 2 * Math.PI * r;
    const gap = totalFails > 1 ? 3 : 0;
    let offset = 0;

    const center = `
      <text x="90" y="88" text-anchor="middle" fill="#f6f3ee" font-size="30" font-weight="300" font-family="Segoe UI, sans-serif">${totalFails}</text>
      <text x="90" y="108" text-anchor="middle" fill="#737b88" font-size="9" letter-spacing="2" font-family="Segoe UI, sans-serif">HALLAZGOS</text>`;

    if (!totalFails) {
      return `<svg width="180" height="180" viewBox="0 0 180 180">
        <circle cx="90" cy="90" r="${r}" fill="none" stroke="rgba(255,255,255,0.07)" stroke-width="${stroke}" />
        ${center}</svg>`;
    }

    const slices = order.map((sev) => {
      const count = bySeverity[sev] || 0;
      if (!count) return '';
      const len = Math.max(0, (count / totalFails) * circ - gap);
      const s = `<circle data-filter-sev="${sev}" cx="90" cy="90" r="${r}" fill="none"
        stroke="${SEV_COLORS[sev]}" stroke-width="${stroke}"
        stroke-dasharray="${len} ${circ - len}" stroke-dashoffset="${-offset}"
        transform="rotate(-90 90 90)" style="cursor:pointer;" />`;
      offset += len + gap;
      return s;
    }).join('');

    return `<svg width="180" height="180" viewBox="0 0 180 180">
      <circle cx="90" cy="90" r="${r}" fill="none" stroke="rgba(255,255,255,0.05)" stroke-width="${stroke}" />
      ${slices}${center}</svg>`;
  }

  function renderReport(container, report, options = {}) {
    if (!container || !report) return;

    const findingsAll = (report.findings || []).map((f) => ({
      ...f,
      workload: f.workload || inferWorkload(f.provider, f.service)
    }));
    const findingById = new Map(findingsAll.map((f) => [f.id, f]));

    const workloadMap = new Map();
    for (const f of findingsAll) {
      if (!workloadMap.has(f.workload)) {
        workloadMap.set(f.workload, { workload: f.workload, fail: 0, pass: 0, manual: 0, total: 0 });
      }
      const w = workloadMap.get(f.workload);
      w[f.statusCode] = (w[f.statusCode] || 0) + 1;
      w.total++;
    }
    const workloadsList = [...workloadMap.values()].sort((a, b) => b.fail - a.fail || b.total - a.total);

    const state = {
      activeSubTab: 'findings',
      chartGrouping: workloadsList.length > 1 ? 'workloads' : 'subservices',
      lang: 'en', // 'en' (original) | 'es' (traduccion opcional bajo demanda)
      translating: false,
      search: '',
      status: 'all',
      severity: 'all',
      workload: 'all',
      service: 'all',
      expandedIds: new Set()
    };

    function getFieldText(f, field) {
      if (state.lang === 'es') {
        if (f.es && f.es[field]) return f.es[field];
        return localFallbackTranslate(f[field] || '');
      }
      return f[field] || '';
    }

    const sum = report.summary || {};
    const dateFormatted = report.createdAt ? new Date(report.createdAt).toLocaleString('es-MX') : '';
    const totalControls = (report.complianceFrameworks || []).reduce((acc, f) => acc + f.controls.length, 0);
    const clientBadgeLabel = report.clientName ? `Cliente: ${report.clientName}` : report.tenantName;

    container.innerHTML = `
      <div class="glass-panel report-hero">
        <div>
          <div class="eyebrow">Reporte de seguridad${report.isDemo ? ' · Demostración' : ''}</div>
          <h2 class="report-name">${esc(report.name)}</h2>
          <div class="report-badges">
            <span class="pill-badge gold">${esc(clientBadgeLabel)}</span>
            <span class="pill-badge">Tenant: ${esc(report.tenantName)}</span>
            <span class="pill-badge">${esc(report.tenantId)}</span>
            <span class="pill-badge">${esc(report.provider)}</span>
            <span class="pill-badge">${esc(cleanVisualFramework(report.frameworkSummary))}</span>
            <span class="pill-badge">Fecha: ${esc(dateFormatted)}</span>
          </div>
        </div>
        <div class="score-block">
          <div class="eyebrow">Índice de cumplimiento</div>
          <div class="score-value">${sum.securityScore ?? 0}<small>%</small></div>
        </div>
      </div>

      <div class="kpi-grid">
        <div class="glass-card kpi-card" data-quick-status="all">
          <div class="kpi-label">Reglas evaluadas</div>
          <div class="kpi-value">${sum.totalRules || 0}</div>
          <div class="kpi-sub">${sum.rawEventsCount || 0} registros analizados</div>
        </div>
        <div class="glass-card kpi-card" data-quick-status="fail">
          <div class="kpi-label"><span class="kpi-mark" style="background:var(--st-fail)"></span>No cumple</div>
          <div class="kpi-value">${sum.fail || 0}</div>
          <div class="kpi-sub">${sum.bySeverity?.Critical || 0} críticas, ${sum.bySeverity?.High || 0} altas</div>
        </div>
        <div class="glass-card kpi-card" data-quick-status="pass">
          <div class="kpi-label"><span class="kpi-mark" style="background:var(--st-pass)"></span>Cumple</div>
          <div class="kpi-value">${sum.pass || 0}</div>
          <div class="kpi-sub">Configuración validada</div>
        </div>
        <div class="glass-card kpi-card" data-quick-status="manual">
          <div class="kpi-label"><span class="kpi-mark" style="background:var(--st-manual)"></span>Revisión manual</div>
          <div class="kpi-value">${sum.manual || 0}</div>
          <div class="kpi-sub">Requiere verificación</div>
        </div>
        <div class="glass-card kpi-card" data-quick-status="fail">
          <div class="kpi-label">Recursos afectados</div>
          <div class="kpi-value">${sum.affectedResourcesTotal || 0}</div>
          <div class="kpi-sub">Objetos en hallazgos</div>
        </div>
      </div>

      <div class="charts-row">
        <div class="glass-panel chart-box">
          <div class="chart-title"><span>Hallazgos por severidad</span><span class="hint">Selecciona para filtrar</span></div>
          <div class="donut-wrap">
            ${buildDonutSvg(sum.bySeverity || {}, sum.fail || 0)}
            <div class="donut-legend">
              ${['Critical', 'High', 'Medium', 'Low'].map((sev) => `
                <div class="legend-item" data-filter-sev="${sev}">
                  <span><i class="legend-dot" style="background:${SEV_COLORS[sev]}"></i>${sevLabel(sev)}</span>
                  <strong>${sum.bySeverity?.[sev] || 0}</strong>
                </div>`).join('')}
            </div>
          </div>
        </div>

        <div class="glass-panel chart-box">
          <div class="chart-title">
            <span>Estado por servicio</span>
            <div style="display:flex;align-items:center;gap:10px;">
              ${workloadsList.length > 1 ? `
                <div class="chart-mode-switch">
                  <button type="button" class="chart-mode-btn active" data-cmode="workloads">Servicios (${workloadsList.length})</button>
                  <button type="button" class="chart-mode-btn" data-cmode="subservices">Subcategorías (${report.byService?.length || 0})</button>
                </div>` : '<span class="hint">Selecciona un servicio para filtrar</span>'}
            </div>
          </div>
          <div class="service-bars" data-role="service-chart-bars"></div>
        </div>
      </div>

      <div class="report-subtabs">
        <div class="nav-tabs">
          <button type="button" class="nav-tab active" data-rsub="findings">Hallazgos <span style="color:var(--text-dim)" data-role="shown-findings-count">${findingsAll.length}</span></button>
          <button type="button" class="nav-tab" data-rsub="executive">Informe ejecutivo</button>
          <button type="button" class="nav-tab" data-rsub="compliance">Cumplimiento <span style="color:var(--text-dim)">${totalControls}</span></button>
          <button type="button" class="nav-tab" data-rsub="services">Servicios <span style="color:var(--text-dim)">${report.byService?.length || 0}</span></button>
        </div>
        <div style="display:flex;gap:6px;flex-wrap:wrap;">
          <button type="button" class="btn btn-ghost btn-sm" data-action="toggle-translate" title="Traducir los hallazgos al español solo si lo requieres">
            Traducir al español
          </button>
          <button type="button" class="btn btn-ghost btn-sm" data-action="expand-all">Expandir</button>
          <button type="button" class="btn btn-ghost btn-sm" data-action="collapse-all">Contraer</button>
          <button type="button" class="btn btn-ghost btn-sm" data-action="reset-filters">Limpiar filtros</button>
        </div>
      </div>

      <div class="workload-filter-strip" data-role="workload-strip"></div>

      <div class="glass-panel filter-bar" data-role="filter-bar">
        <input type="text" class="input" data-role="search-input" style="flex:1;min-width:230px;" placeholder="Buscar por título, regla, control CIS o recurso" />
        <select class="select" data-role="status-select">
          <option value="all">Todos los estados</option>
          <option value="fail">No cumple</option>
          <option value="manual">Revisión manual</option>
          <option value="pass">Cumple</option>
        </select>
        <select class="select" data-role="sev-select">
          <option value="all">Todas las severidades</option>
          <option value="Critical">Crítica</option>
          <option value="High">Alta</option>
          <option value="Medium">Media</option>
          <option value="Low">Baja</option>
        </select>
        <select class="select" data-role="service-select"></select>
      </div>

      <div data-role="subview-body"></div>

      <div class="json-modal-backdrop" data-role="json-modal">
        <div class="glass-panel json-modal">
          <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;">
            <div>
              <div class="eyebrow">Inspector</div>
              <h3 class="step-title" style="margin-top:2px;" data-role="modal-title">Recurso</h3>
            </div>
            <button type="button" class="btn btn-ghost btn-sm" data-role="close-modal">Cerrar</button>
          </div>
          <pre data-role="modal-json"></pre>
        </div>
      </div>
    `;

    const body = container.querySelector('[data-role="subview-body"]');
    const chartBars = container.querySelector('[data-role="service-chart-bars"]');
    const workloadStrip = container.querySelector('[data-role="workload-strip"]');
    const shownCountEl = container.querySelector('[data-role="shown-findings-count"]');
    const translateBtn = container.querySelector('[data-action="toggle-translate"]');
    const searchInput = container.querySelector('[data-role="search-input"]');
    const statusSelect = container.querySelector('[data-role="status-select"]');
    const sevSelect = container.querySelector('[data-role="sev-select"]');
    const serviceSelect = container.querySelector('[data-role="service-select"]');
    const filterBar = container.querySelector('[data-role="filter-bar"]');
    const modal = container.querySelector('[data-role="json-modal"]');
    const modalTitle = container.querySelector('[data-role="modal-title"]');
    const modalJson = container.querySelector('[data-role="modal-json"]');

    function renderServiceChart() {
      if (state.chartGrouping === 'workloads' && workloadsList.length > 1) {
        chartBars.innerHTML = workloadsList.map((w) => {
          const t = Math.max(1, w.total);
          return `
            <div class="srv-bar-row" data-chart-wl="${esc(w.workload)}">
              <div class="srv-bar-name" title="${esc(w.workload)}">${esc(w.workload)}</div>
              <div class="srv-bar-track">
                <div class="srv-seg-fail" style="width:${(w.fail / t) * 100}%"></div>
                <div class="srv-seg-manual" style="width:${(w.manual / t) * 100}%"></div>
                <div class="srv-seg-pass" style="width:${(w.pass / t) * 100}%"></div>
              </div>
              <div class="srv-bar-counts">${w.fail} / ${w.total}</div>
            </div>`;
        }).join('');

        chartBars.querySelectorAll('[data-chart-wl]').forEach((row) => {
          row.addEventListener('click', () => {
            goFindings({ workload: row.getAttribute('data-chart-wl'), service: 'all' });
          });
        });
      } else {
        chartBars.innerHTML = (report.byService || []).map((s) => {
          const t = Math.max(1, s.total);
          return `
            <div class="srv-bar-row" data-chart-srv="${esc(s.service)}">
              <div class="srv-bar-name" title="${esc(s.service)}">${esc(s.service)}</div>
              <div class="srv-bar-track">
                <div class="srv-seg-fail" style="width:${(s.fail / t) * 100}%"></div>
                <div class="srv-seg-manual" style="width:${(s.manual / t) * 100}%"></div>
                <div class="srv-seg-pass" style="width:${(s.pass / t) * 100}%"></div>
              </div>
              <div class="srv-bar-counts">${s.fail} / ${s.total}</div>
            </div>`;
        }).join('');

        chartBars.querySelectorAll('[data-chart-srv]').forEach((row) => {
          row.addEventListener('click', () => {
            goFindings({ workload: 'all', service: row.getAttribute('data-chart-srv') });
          });
        });
      }
    }

    function renderWorkloadPills() {
      const pillsHtml = [
        `<button type="button" class="workload-pill ${state.workload === 'all' ? 'active' : ''}" data-wl="all">
          <span>Todos los servicios</span>
          <span class="workload-count">${sum.fail || 0}/${findingsAll.length}</span>
        </button>`,
        ...workloadsList.map((w) => `
          <button type="button" class="workload-pill ${state.workload === w.workload ? 'active' : ''}" data-wl="${esc(w.workload)}">
            <span>${esc(w.workload)}</span>
            <span class="workload-count">${w.fail}/${w.total}</span>
          </button>`)
      ].join('');

      workloadStrip.innerHTML = pillsHtml;
      workloadStrip.querySelectorAll('[data-wl]').forEach((btn) => {
        btn.addEventListener('click', () => {
          state.workload = btn.getAttribute('data-wl');
          state.service = 'all';
          syncFilterInputs();
          renderWorkloadPills();
          render();
        });
      });
    }

    function populateSubserviceDropdown() {
      const availableSubservices = [...new Set(
        findingsAll
          .filter((f) => state.workload === 'all' || f.workload === state.workload)
          .map((f) => f.service)
      )].sort();

      serviceSelect.innerHTML = [
        `<option value="all">${state.workload === 'all' ? 'Todas las subcategorías' : `Subcategorías de ${esc(state.workload)}`}</option>`,
        ...availableSubservices.map((srv) => `<option value="${esc(srv)}">${esc(srv)}</option>`)
      ].join('');

      if (!availableSubservices.includes(state.service)) {
        state.service = 'all';
      }
      serviceSelect.value = state.service;
    }

    function syncFilterInputs() {
      searchInput.value = state.search;
      statusSelect.value = state.status;
      sevSelect.value = state.severity;
      populateSubserviceDropdown();
      renderWorkloadPills();
    }

    function syncSubtabButtons() {
      container.querySelectorAll('[data-rsub]').forEach((b) => {
        b.classList.toggle('active', b.getAttribute('data-rsub') === state.activeSubTab);
      });
    }

    function syncTranslateButton() {
      if (state.translating) {
        translateBtn.textContent = 'Traduciendo hallazgos...';
        translateBtn.disabled = true;
        return;
      }
      translateBtn.disabled = false;
      if (state.lang === 'es') {
        translateBtn.textContent = 'Ver en inglés original';
        translateBtn.classList.add('btn-lang-active');
      } else {
        translateBtn.textContent = 'Traducir al español';
        translateBtn.classList.remove('btn-lang-active');
      }
    }

    function getFiltered() {
      const q = state.search.trim().toLowerCase();
      return findingsAll.filter((f) => {
        if (state.workload !== 'all' && f.workload !== state.workload) return false;
        if (state.status !== 'all' && f.statusCode !== state.status) return false;
        if (state.severity !== 'all' && f.severity !== state.severity) return false;
        if (state.service !== 'all' && f.service !== state.service) return false;
        if (!q) return true;
        const fieldsToSearch = [
          f.title, f.es?.title, f.eventCode, f.service, f.workload,
          f.description, f.es?.description
        ];
        if (fieldsToSearch.some((v) => String(v || '').toLowerCase().includes(q))) return true;
        if ((f.compliance || []).some((c) => `${c.name} ${c.reference}`.toLowerCase().includes(q))) return true;
        return (f.affectedResources || []).some((r) => `${r.name} ${r.id}`.toLowerCase().includes(q));
      });
    }

    function renderFindings() {
      filterBar.style.display = 'flex';
      workloadStrip.style.display = 'flex';
      const list = getFiltered();
      shownCountEl.textContent = list.length === findingsAll.length ? `${list.length}` : `${list.length} de ${findingsAll.length}`;

      if (!list.length) {
        body.innerHTML = `<div class="glass-panel empty-state">No hay hallazgos que coincidan con los filtros actuales.</div>`;
        return;
      }

      body.innerHTML = `<div class="findings-list">${list.map((f, fIdx) => {
        const open = state.expandedIds.has(f.id);
        const cis = (f.compliance || []).slice(0, 2)
          .map((c) => `<span class="meta-sep">/</span><span>${esc(cleanVisualFramework(c.name))} ${esc(c.reference)}</span>`).join('');

        const serviceTag = f.workload && f.workload !== f.service
          ? `${esc(f.workload)} · ${esc(f.service)}`
          : esc(f.service);

        const dispTitle = getFieldText(f, 'title');
        const dispDesc = getFieldText(f, 'description');
        const dispRat = getFieldText(f, 'rationale');
        const dispRem = getFieldText(f, 'remediation');

        const resources = f.affectedResources?.length ? `
          <div class="section-label">Recursos (${f.affectedResources.length})</div>
          <div class="resources-table-wrap">
            <table class="data-table">
              <thead><tr><th>Recurso</th><th>Tipo</th><th>Región</th><th></th></tr></thead>
              <tbody>
                ${f.affectedResources.map((r, rIdx) => `
                  <tr>
                    <td>${esc(r.name)}${r.id ? `<div class="sub">${esc(r.id)}</div>` : ''}</td>
                    <td>${esc(r.type)}</td>
                    <td>${esc(r.region)}</td>
                    <td style="text-align:right;"><button type="button" class="btn btn-ghost btn-sm" data-inspect-f="${fIdx}" data-inspect-r="${rIdx}">Ver objeto</button></td>
                  </tr>`).join('')}
              </tbody>
            </table>
          </div>` : '';

        const refs = f.references?.length ? `
          <div class="ref-links">
            ${f.references.map((u, i) => `<a href="${esc(u)}" target="_blank" rel="noopener noreferrer">Referencia ${i + 1}</a>`).join('')}
          </div>` : '';

        return `
          <article class="finding-card ${open ? 'expanded' : ''}" data-fid="${esc(f.id)}" data-sev="${esc(f.severity)}" data-status="${esc(f.statusCode)}">
            <div class="finding-summary" data-toggle-fid="${esc(f.id)}">
              <div class="finding-title-wrap">
                <div class="finding-title">${esc(dispTitle)}</div>
                <div class="finding-meta-row">
                  <span class="status-badge st-${esc(f.statusCode)}">${STATUS_LABELS[f.statusCode] || f.statusCode}</span>
                  <span class="meta-sep">/</span>
                  <span class="sev-badge sev-${esc(f.severity)}">${sevLabel(f.severity)}</span>
                  <span class="meta-sep">/</span>
                  <span style="color:#d4d0c9;">${serviceTag}</span>
                  ${f.affectedResources?.length ? `<span class="meta-sep">/</span><span>${f.affectedResources.length} recurso(s)</span>` : ''}
                  ${cis}
                </div>
              </div>
              <span class="chevron"></span>
            </div>
            <div class="finding-details">
              <div class="detail-columns">
                <div class="detail-block">
                  <h4>Descripción</h4>
                  <p>${esc(dispDesc || 'Sin descripción.')}</p>
                  ${dispRat ? `<h4 style="margin-top:14px;">Justificación</h4><p>${esc(dispRat)}</p>` : ''}
                </div>
                <div class="detail-block">
                  <h4>Remediación</h4>
                  <pre>${esc(dispRem || 'Revisar la configuración en el portal de administración.')}</pre>
                </div>
              </div>
              <div class="section-label">Regla</div>
              <code>${esc(cleanEventCode(f.eventCode))}</code>
              ${resources}
              ${refs}
            </div>
          </article>`;
      }).join('')}</div>`;

      body.querySelectorAll('[data-toggle-fid]').forEach((el) => {
        el.addEventListener('click', () => {
          const id = el.getAttribute('data-toggle-fid');
          state.expandedIds.has(id) ? state.expandedIds.delete(id) : state.expandedIds.add(id);
          render();
        });
      });

      body.querySelectorAll('[data-inspect-f]').forEach((btn) => {
        btn.addEventListener('click', (ev) => {
          ev.stopPropagation();
          const r = list[Number(btn.dataset.inspectF)]?.affectedResources?.[Number(btn.dataset.inspectR)];
          if (!r) return;
          modalTitle.textContent = r.name;
          modalJson.textContent = JSON.stringify(r.metadata || r, null, 2);
          modal.classList.add('open');
        });
      });
    }

    function renderCompliance() {
      filterBar.style.display = 'none';
      workloadStrip.style.display = 'none';
      const frameworks = report.complianceFrameworks || [];
      if (!frameworks.length) {
        body.innerHTML = `<div class="glass-panel empty-state">Este reporte no contiene controles de marcos normativos.</div>`;
        return;
      }

      body.innerHTML = frameworks.map((fw) => {
        const total = Math.max(1, fw.pass + fw.fail + fw.manual);
        const pct = Math.round((fw.pass / Math.max(1, fw.pass + fw.fail)) * 100);
        return `
          <div class="glass-panel" style="padding:24px;margin-bottom:16px;">
            <div class="framework-head">
              <div>
                <div class="eyebrow">Marco normativo</div>
                <h3 class="step-title" style="margin-top:4px;">${esc(cleanVisualFramework(fw.framework))}</h3>
                <p class="step-desc">${fw.pass} cumplen, ${fw.fail} no cumplen, ${fw.manual} en revisión manual</p>
              </div>
              <div class="framework-score">${pct}<small style="font-size:0.9rem;color:var(--text-dim);">%</small></div>
            </div>
            <div class="srv-bar-track" style="margin-bottom:18px;">
              <div class="srv-seg-pass" style="width:${(fw.pass / total) * 100}%"></div>
              <div class="srv-seg-manual" style="width:${(fw.manual / total) * 100}%"></div>
              <div class="srv-seg-fail" style="width:${(fw.fail / total) * 100}%"></div>
            </div>
            <div class="resources-table-wrap">
              <table class="data-table">
                <thead><tr><th>Control</th><th>Perfil</th><th>Título</th><th>Servicio</th><th>Severidad</th><th>Estado</th><th></th></tr></thead>
                <tbody>
                  ${fw.controls.map((c) => {
                    const linkedFinding = findingById.get(c.findingId);
                    const cTitle = linkedFinding ? getFieldText(linkedFinding, 'title') : c.title;
                    return `
                      <tr>
                        <td style="color:#f4f1ec;font-variant-numeric:tabular-nums;">${esc(c.reference)}</td>
                        <td>${esc(c.profile)}</td>
                        <td>${esc(cTitle)}</td>
                        <td>${esc(c.service)}</td>
                        <td><span class="sev-badge sev-${esc(c.severity)}">${sevLabel(c.severity)}</span></td>
                        <td><span class="status-badge st-${esc(c.statusCode)}">${STATUS_LABELS[c.statusCode]}</span></td>
                        <td style="text-align:right;"><button type="button" class="btn btn-ghost btn-sm" data-jump-finding="${esc(c.findingId)}">Detalle</button></td>
                      </tr>`;
                  }).join('')}
                </tbody>
              </table>
            </div>
          </div>`;
      }).join('');

      body.querySelectorAll('[data-jump-finding]').forEach((btn) => {
        btn.addEventListener('click', () => {
          const fid = btn.getAttribute('data-jump-finding');
          Object.assign(state, { activeSubTab: 'findings', workload: 'all', status: 'all', severity: 'all', service: 'all', search: '' });
          state.expandedIds.add(fid);
          syncSubtabButtons();
          syncFilterInputs();
          render();
          const card = body.querySelector(`[data-fid="${CSS.escape(fid)}"]`);
          if (card) card.scrollIntoView({ behavior: 'smooth', block: 'center' });
        });
      });
    }

    function renderServices() {
      filterBar.style.display = 'none';
      workloadStrip.style.display = 'none';
      body.innerHTML = `<div class="service-grid">
        ${(report.byService || []).map((s) => {
          const score = s.fail + s.pass > 0 ? Math.round((s.pass / (s.fail + s.pass)) * 100) : 100;
          const t = Math.max(1, s.total);
          return `
            <div class="glass-card" style="cursor:pointer;" data-open-service="${esc(s.service)}">
              <div style="display:flex;justify-content:space-between;align-items:baseline;margin-bottom:6px;">
                <h3 style="font-size:0.9rem;font-weight:600;">${esc(s.service)}</h3>
                <span style="font-size:1.1rem;font-weight:300;">${score}%</span>
              </div>
              <p class="step-desc" style="margin-bottom:14px;">${s.fail} no cumplen (${s.criticalOrHigh} críticas o altas), ${s.pass} cumplen, ${s.manual} manuales</p>
              <div class="srv-bar-track">
                <div class="srv-seg-fail" style="width:${(s.fail / t) * 100}%"></div>
                <div class="srv-seg-manual" style="width:${(s.manual / t) * 100}%"></div>
                <div class="srv-seg-pass" style="width:${(s.pass / t) * 100}%"></div>
              </div>
            </div>`;
        }).join('')}
      </div>`;

      body.querySelectorAll('[data-open-service]').forEach((card) => {
        card.addEventListener('click', () => {
          goFindings({ workload: 'all', service: card.getAttribute('data-open-service') });
        });
      });
    }

    function renderExecutive() {
      filterBar.style.display = 'none';
      workloadStrip.style.display = 'none';
      if (global.MonkeyDiagnosticEngine) {
        global.MonkeyDiagnosticEngine.renderExecutiveDocument(body, report, {
          standalone: Boolean(options.standalone),
          compucadLogoLightSrc: options.compucadLogoLightSrc || '/compucad-logo-light.png',
          onUploadClientLogo: options.onUploadClientLogo
            ? async (dataUri) => {
                await options.onUploadClientLogo(dataUri);
                report.clientLogo = dataUri;
                renderExecutive();
              }
            : null,
          onExportExecutiveHtml: options.onExportExecutiveHtml || null
        });
      } else {
        body.innerHTML = `<div class="glass-panel empty-state">El módulo de informe ejecutivo no está cargado.</div>`;
      }
    }

    function render() {
      syncTranslateButton();
      if (typeof document !== 'undefined' && document.body) {
        document.body.classList.toggle('exec-subtab-active', state.activeSubTab === 'executive');
      }
      if (state.activeSubTab === 'executive') renderExecutive();
      else if (state.activeSubTab === 'compliance') renderCompliance();
      else if (state.activeSubTab === 'services') renderServices();
      else renderFindings();
    }

    function goFindings(patch) {
      Object.assign(state, patch, { activeSubTab: 'findings' });
      syncSubtabButtons();
      syncFilterInputs();
      render();
    }

    // Evento de traduccion bajo demanda (opcional para el usuario)
    translateBtn.addEventListener('click', async () => {
      if (state.lang === 'es') {
        state.lang = 'en';
        render();
        return;
      }

      const missingTranslation = findingsAll.some((f) => !f.es || !f.es.title);
      if (missingTranslation && !options.standalone) {
        state.translating = true;
        syncTranslateButton();
        try {
          const res = await fetch('/api/translate', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ scanId: report.id, findings: findingsAll })
          });
          if (res.ok) {
            const data = await res.json();
            const map = data.translations || {};
            findingsAll.forEach((f, idx) => {
              if (map[f.id]) {
                f.es = map[f.id];
                if (report.findings && report.findings[idx]) {
                  report.findings[idx].es = map[f.id];
                }
              }
            });
          }
        } catch {
          // Si no hay red, se usa el diccionario tecnico local integrado
        } finally {
          state.translating = false;
        }
      }

      state.lang = 'es';
      render();
    });

    container.querySelectorAll('[data-cmode]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.chartGrouping = btn.getAttribute('data-cmode');
        container.querySelectorAll('[data-cmode]').forEach((b) => {
          b.classList.toggle('active', b.getAttribute('data-cmode') === state.chartGrouping);
        });
        renderServiceChart();
      });
    });

    container.querySelectorAll('[data-rsub]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.activeSubTab = btn.getAttribute('data-rsub');
        syncSubtabButtons();
        render();
      });
    });

    searchInput.addEventListener('input', () => { state.search = searchInput.value; render(); });
    statusSelect.addEventListener('change', () => { state.status = statusSelect.value; render(); });
    sevSelect.addEventListener('change', () => { state.severity = sevSelect.value; render(); });
    serviceSelect.addEventListener('change', () => { state.service = serviceSelect.value; render(); });

    container.querySelectorAll('[data-quick-status]').forEach((card) => {
      card.addEventListener('click', () => goFindings({ status: card.getAttribute('data-quick-status'), severity: 'all' }));
    });

    container.querySelectorAll('[data-filter-sev]').forEach((el) => {
      el.addEventListener('click', () => goFindings({ severity: el.getAttribute('data-filter-sev'), status: 'fail' }));
    });

    container.querySelector('[data-action="expand-all"]').addEventListener('click', () => {
      getFiltered().forEach((f) => state.expandedIds.add(f.id));
      render();
    });
    container.querySelector('[data-action="collapse-all"]').addEventListener('click', () => {
      state.expandedIds.clear();
      render();
    });
    container.querySelector('[data-action="reset-filters"]').addEventListener('click', () => {
      Object.assign(state, { search: '', workload: 'all', status: 'all', severity: 'all', service: 'all' });
      syncFilterInputs();
      render();
    });

    container.querySelector('[data-role="close-modal"]').addEventListener('click', () => modal.classList.remove('open'));
    modal.addEventListener('click', (e) => { if (e.target === modal) modal.classList.remove('open'); });

    renderServiceChart();
    syncFilterInputs();
    render();
  }

  global.MonkeyReportEngine = { renderReport };
})(window);

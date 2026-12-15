/**
 * CompucadAiReportEngine — Generador del Entregable Final (09_Informe)
 * Seguridad y Gobierno de Microsoft 365 Copilot (Procedimiento de Solo Lectura v1.0)
 * Incluye Portada Compucad + Resumen Ejecutivo + Matriz E1-E7 + Controles/Licencias +
 * Matriz de Hallazgos con Grado de Certeza + Plan Priorizado + Checklist + Bitacora Anexo A.
 */
(function (global) {
  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  const STATUS_LABELS = {
    disponible: 'Disponible',
    parcial: 'Parcial',
    no_accesible: 'No accesible con rol actual',
    licencia_por_verificar: 'No disponible / licencia por verificar',
    sin_evidencia: 'Sin evidencia',
    no_aplica: 'No aplica'
  };

  const DEFAULT_REFERENCES = [
    {
      title: 'Seguridad y gobierno fundacional de Microsoft 365 Copilot',
      url: 'https://learn.microsoft.com/en-us/microsoft-365/copilot/secure-govern-copilot-foundational-deployment-guidance'
    },
    {
      title: 'Auditoría de interacciones de Microsoft 365 Copilot en Microsoft Purview',
      url: 'https://learn.microsoft.com/en-us/purview/audit-copilot'
    },
    {
      title: 'Microsoft Purview Data Security Posture Management (DSPM) for AI',
      url: 'https://learn.microsoft.com/en-us/purview/ai-m365-copilot'
    },
    {
      title: 'SharePoint Advanced Management y gobierno de acceso a datos (DAG)',
      url: 'https://learn.microsoft.com/en-us/sharepoint/advanced-management'
    },
    {
      title: 'Informe de uso de Microsoft 365 Copilot en Microsoft 365 Admin Center',
      url: 'https://learn.microsoft.com/en-us/microsoft-365/admin/activity-reports/microsoft-365-copilot-usage'
    },
    {
      title: 'Modelo de responsabilidad compartida de Microsoft para IA',
      url: 'https://learn.microsoft.com/en-us/azure/security/fundamentals/shared-responsibility-ai'
    }
  ];

  function badgeClassForCertainty(cert) {
    const c = String(cert || '').toLowerCase();
    if (c.includes('verificado')) return 'exec-sev-baja';
    if (c.includes('declarado') || c.includes('inferido')) return 'exec-sev-media';
    if (c.includes('contradicho')) return 'exec-sev-critica';
    return 'exec-sev-alta';
  }

  function badgeClassForHorizon(h) {
    const val = String(h || '').toLowerCase();
    if (val.includes('inmediato')) return 'exec-sev-critica';
    if (val.includes('corto')) return 'exec-sev-alta';
    return 'exec-sev-baja';
  }

  function buildExecutiveNarrative(data) {
    const blocks = data.blocks || [];
    const findings = data.findings || [];
    const dispCount = blocks.filter((b) => b.status === 'disponible').length;
    const partCount = blocks.filter((b) => b.status === 'parcial').length;
    const blockedCount = blocks.filter((b) => b.status === 'no_accesible' || b.status === 'licencia_por_verificar' || b.status === 'sin_evidencia').length;

    const verifiedFindings = findings.filter((f) => f.certainty === 'Verificado');
    const pendingFindings = findings.filter((f) => f.certainty === 'Sin evidencia' || f.riskClassification === 'Pendiente de evidencia');

    const clientDisplay = data.clientName && data.clientName !== 'Ejemplos / Demostración'
      ? data.clientName
      : data.tenantName || 'la organización evaluada';

    const p1 =
      `Se llevó a cabo la evaluación documental y técnica del estado observable de seguridad y gobierno de Microsoft 365 Copilot para ${clientDisplay} ` +
      `(tenant ${data.tenantName || 'N/A'}), correspondiente al periodo "${data.observationPeriod || 'observado'}" bajo un procedimiento estricto de solo lectura. ` +
      `Conforme a los límites metodológicos establecidos, todas las verificaciones se ejecutaron utilizando exclusivamente accesos nominativos existentes, sin realizar modificaciones en producción, sin solicitar elevación de privilegios, sin activar análisis nuevos y sin extraer contenido de prompts ni datos personales sensibles.`;

    const p2 =
      `En términos de cobertura sobre los 7 bloques estándar (evidencias E1 a E7), se obtuvo visibilidad completa en ${dispCount} bloque(s), cobertura parcial en ${partCount} bloque(s) y ${blockedCount} bloque(s) quedaron clasificados con restricción de acceso, validación de licenciamiento pendiente o sin evidencia histórica previa. ` +
      `Del análisis consolidado se documentaron ${findings.length} observaciones (${verifiedFindings.length} sustentadas con grado de certeza Verificado y ${pendingFindings.length} sujetas a confirmación documental o de licenciamiento posterior), diferenciando de forma explícita entre riesgo potencial de sobreexposición, exposición observada y controles pendientes.`;

    return { clientDisplay, p1, p2, dispCount, partCount, blockedCount };
  }

  function renderAiExecutiveDocument(container, data, options = {}) {
    if (!container || !data) return;

    const syn = buildExecutiveNarrative(data);
    const compucadLogoSrc = options.compucadLogoLightSrc || '/compucad-logo-light.png';
    const clientLogoSrc = data.clientLogo || '';
    const canUploadLogo = typeof options.onUploadClientLogo === 'function' && !options.standalone;
    const refs = Array.isArray(options.references) && options.references.length ? options.references : DEFAULT_REFERENCES;

    const horizonOrder = { 'Inmediato': 1, 'Corto plazo': 2, 'Mediano plazo': 3 };
    const sortedPlan = [...(data.findings || [])].sort(
      (a, b) => (horizonOrder[a.horizon] || 9) - (horizonOrder[b.horizon] || 9)
    );

    const checklistDoneCount = (data.closingChecklist || []).filter((c) => c.checked).length;
    const checklistTotal = (data.closingChecklist || []).length || 7;

    // Recopilar capturas de pantalla / imagenes adjuntas en los bloques B1..B7
    const visualEvidences = [];
    for (const b of data.blocks || []) {
      for (const att of b.attachments || []) {
        const isImg = att.isImage || /\.(png|jpe?g|webp|gif|bmp|svg)$/i.test(String(att.fileName || att.originalName || ''));
        if (isImg) {
          const imgSrc = att.embeddedDataUri ||
            `/api/ai/assessments/${encodeURIComponent(data.id)}/file/${encodeURIComponent(b.folder)}/${encodeURIComponent(att.fileName)}`;
          visualEvidences.push({
            blockId: b.blockId,
            evidenceId: b.evidenceId,
            blockTitle: b.title,
            folder: b.folder,
            fileName: att.originalName || att.fileName,
            uploadedAt: att.uploadedAt || '',
            note: att.note || '',
            imgSrc
          });
        }
      }
    }

    container.innerHTML = `
      <div class="exec-report-wrapper">
        ${!options.standaloneDocOnly ? `
        <div class="glass-panel exec-toolbar no-print ai-no-print">
          <div>
            <div class="eyebrow">Carpeta 09_Informe · Entregable estandarizado</div>
            <span style="font-size:0.83rem;color:var(--text-muted);">
              Checklist de cierre: <strong>${checklistDoneCount}/${checklistTotal}</strong> puntos verificados.
            </span>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            ${canUploadLogo ? `
              <label class="btn btn-ghost btn-sm" style="cursor:pointer;">
                <span>${clientLogoSrc ? 'Cambiar logo cliente' : 'Subir logo cliente'}</span>
                <input type="file" accept="image/*" style="display:none;" data-role="ai-client-logo-file" />
              </label>
            ` : ''}
            <button type="button" class="btn btn-ghost btn-sm" data-role="ai-toggle-edit">Editar textos</button>
            ${typeof options.onExportHtml === 'function' ? `
              <button type="button" class="btn btn-ghost btn-sm" data-role="ai-export-html">Descargar Informe HTML</button>
            ` : ''}
            <button type="button" class="btn btn-primary btn-sm" data-role="ai-print-pdf">Imprimir / Guardar PDF</button>
          </div>
        </div>
        ` : ''}

        <div class="exec-document-canvas" data-role="ai-editable-root">
          <!-- ================================================================
               HOJA 1: PORTADA EXCLUSIVA (SIN ENCABEZADOS NI PIES DE PAGINA)
               ================================================================ -->
          <section class="exec-page exec-cover-page">
            <div class="exec-cover-top">
              <img src="${esc(compucadLogoSrc)}" alt="Compucad" class="exec-compucad-logo" />
            </div>

            <div class="exec-cover-center">
              <h1 class="exec-avant-title" data-editable="1">Assessment de Seguridad y Gobierno Microsoft 365 Copilot</h1>

              <div class="exec-client-brand-box">
                ${clientLogoSrc
                  ? `<img src="${esc(clientLogoSrc)}" alt="${esc(syn.clientDisplay)}" class="exec-client-logo" />`
                  : `<div class="exec-client-name-fallback" data-editable="1">${esc(syn.clientDisplay)}</div>`
                }
              </div>
            </div>
          </section>

          <!-- ================================================================
               HOJA 2+: DIAGNOSTICO DE GOBIERNO E IA (MARGENES LIMPIOS POR HOJA)
               ================================================================ -->
          <section class="exec-page exec-body-page">
            <table class="exec-print-frame">
              <thead><tr><td><div class="exec-print-margin-top"></div></td></tr></thead>
              <tbody><tr><td class="exec-print-body-cell">

                <!-- 1. RESUMEN EJECUTIVO -->
                <h2 class="exec-h2" data-editable="1">1. Resumen Ejecutivo y Límites Operativos</h2>
                <p class="exec-p" data-editable="1">${esc(syn.p1)}</p>
                <p class="exec-p" data-editable="1">${esc(syn.p2)}</p>

                <table class="exec-table">
                  <thead>
                    <tr>
                      <th style="width:28%;">Parámetro de Control</th>
                      <th style="width:72%;">Detalle Registrado en Expediente (00_Control)</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td><strong>Organización / Tenant</strong></td>
                      <td data-editable="1">${esc(syn.clientDisplay)} (${esc(data.tenantId || 'N/A')})</td>
                    </tr>
                    <tr>
                      <td><strong>Consultor y Periodo</strong></td>
                      <td data-editable="1">${esc(data.consultantName || 'N/A')} · Periodo: ${esc(data.observationPeriod || 'N/A')} · Zona: ${esc(data.timezone || 'Local')}</td>
                    </tr>
                    <tr>
                      <td><strong>Servicios en Alcance</strong></td>
                      <td data-editable="1">${esc((data.includedServices || []).join(', '))}</td>
                    </tr>
                    <tr>
                      <td><strong>Exclusiones y Límites</strong></td>
                      <td data-editable="1">${esc(data.exclusions || 'Operación estricta de solo lectura sin cambios en producción.')}</td>
                    </tr>
                    <tr>
                      <td><strong>Cobertura de Evidencias (E1–E7)</strong></td>
                      <td data-editable="1">${syn.dispCount} Disponibles · ${syn.partCount} Parciales · ${syn.blockedCount} Con restricción de rol, licencia por verificar o sin evidencia previa</td>
                    </tr>
                  </tbody>
                </table>

                <!-- 2. MATRIZ DE EVIDENCIAS E1 A E7 -->
                <h2 class="exec-h2" style="margin-top:26px;" data-editable="1">2. Matriz de Evidencias E1 a E7 (Bloques B1 a B7)</h2>
                <p class="exec-p" data-editable="1">
                  Resumen del estado de recopilación documental y técnica en modo de solo lectura. Cuando una consulta presentó restricción de permisos (403), ausencia de reporte histórico o licencia pendiente de confirmar, se consignó explícitamente sin inferir ausencia de control.
                </p>

                <table class="exec-table">
                  <thead>
                    <tr>
                      <th style="width:9%;">Código</th>
                      <th style="width:18%;">Bloque / Carpeta</th>
                      <th style="width:18%;">Estado</th>
                      <th style="width:55%;">Indicadores Observados y Limitaciones</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${(data.blocks || []).map((b) => {
                      const metricsText = (b.autoSummary || []).map((m) => `${m.metric}: ${m.value}`).join(' · ');
                      const combined = [metricsText, b.limitations ? `Límite/Nota: ${b.limitations}` : '', b.consultantNotes || '']
                        .filter(Boolean)
                        .join(' | ');
                      return `
                        <tr>
                          <td><strong>${esc(b.evidenceId)}</strong></td>
                          <td data-editable="1"><strong>${esc(b.blockId)}. ${esc(b.title)}</strong><br/><span style="font-size:0.74rem;color:#64748b;">${esc(b.folder)}</span></td>
                          <td data-editable="1"><strong>${esc(STATUS_LABELS[b.status] || b.status)}</strong></td>
                          <td data-editable="1">${esc(combined || 'Sin datos registrados.')}</td>
                        </tr>
                      `;
                    }).join('')}
                  </tbody>
                </table>

                <!-- 3. INVENTARIO DE CONTROLES Y LICENCIAS -->
                <h2 class="exec-h2" style="margin-top:26px;" data-editable="1">3. Inventario de Controles y Licencias Observables</h2>
                <table class="exec-table">
                  <thead>
                    <tr>
                      <th style="width:26%;">Control / Capacidad</th>
                      <th style="width:16%;">Visibilidad</th>
                      <th style="width:22%;">Estado Configurado</th>
                      <th style="width:16%;">Efectividad</th>
                      <th style="width:20%;">Licencia / Capacidad Adicional</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${(data.controlsInventory || []).map((c) => `
                      <tr>
                        <td><strong data-editable="1">${esc(c.control)}</strong></td>
                        <td data-editable="1">${esc(c.visibility)}</td>
                        <td data-editable="1">${esc(c.configState)}</td>
                        <td data-editable="1">${esc(c.effectiveness)}</td>
                        <td data-editable="1">${esc(c.licenseNote)}</td>
                      </tr>
                    `).join('')}
                  </tbody>
                </table>

                <!-- 4. MATRIZ DE HALLAZGOS CON FUENTE EXACTA Y GRADO DE CERTEZA -->
                <h2 class="exec-h2" style="margin-top:26px;" data-editable="1">4. Matriz de Hallazgos y Grado de Certeza</h2>
                <p class="exec-p" data-editable="1">
                  Cada observación distingue entre hechos verificados, declaraciones, inferencias o dominios sin evidencia, evitando asignar severidad crítica automática y separando riesgos potenciales de exposiciones observadas.
                </p>

                <table class="exec-table">
                  <thead>
                    <tr>
                      <th style="width:7%;">ID</th>
                      <th style="width:15%;">Dominio</th>
                      <th style="width:36%;">Observación Objetiva</th>
                      <th style="width:18%;">Certeza y Tipo</th>
                      <th style="width:14%;">Fuente Exacta</th>
                      <th style="width:10%;">Impacto / Prob.</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${(data.findings || []).length ? (data.findings || []).map((f) => `
                      <tr>
                        <td><strong data-editable="1">${esc(f.id)}</strong></td>
                        <td data-editable="1">${esc(f.domain)}</td>
                        <td data-editable="1">${esc(f.observation)}</td>
                        <td>
                          <span class="exec-sev-tag ${badgeClassForCertainty(f.certainty)}" data-editable="1">${esc(f.certainty)}</span>
                          <div style="font-size:0.75rem;color:#475569;margin-top:4px;" data-editable="1">${esc(f.riskClassification)}</div>
                        </td>
                        <td style="font-size:0.76rem;" data-editable="1">${esc(f.exactSource)}</td>
                        <td style="font-size:0.76rem;" data-editable="1">${esc(f.impact)} / ${esc(f.probability)}</td>
                      </tr>
                    `).join('') : `
                      <tr><td colspan="6" style="text-align:center;">No se registraron observaciones en este expediente.</td></tr>
                    `}
                  </tbody>
                </table>

                <!-- 5. PLAN PRIORIZADO DE RECOMENDACIONES (SIN EJECUTAR) -->
                <h2 class="exec-h2" style="margin-top:26px;" data-editable="1">5. Plan Priorizado de Recomendaciones (Propuestas No Ejecutadas)</h2>
                <p class="exec-p" data-editable="1">
                  Las siguientes actividades constituyen propuestas técnicas de mitigación y gobierno organizadas por horizonte de adopción. Ninguna acción fue ejecutada en producción durante el assessment; su implementación futura requiere validación de licenciamiento y aprobación formal de cambios.
                </p>

                <table class="exec-table">
                  <thead>
                    <tr>
                      <th style="width:7%;">ID</th>
                      <th style="width:13%;">Horizonte</th>
                      <th style="width:38%;">Recomendación Propuesta</th>
                      <th style="width:26%;">Dependencia de Licencia y Aprobación</th>
                      <th style="width:16%;">Responsable Sugerido</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${sortedPlan.map((f) => `
                      <tr>
                        <td><strong data-editable="1">${esc(f.id)}</strong></td>
                        <td><span class="exec-sev-tag ${badgeClassForHorizon(f.horizon)}" data-editable="1">${esc(f.horizon)}</span></td>
                        <td data-editable="1">${esc(f.recommendation)}</td>
                        <td data-editable="1">
                          <strong>Licencia:</strong> ${esc(f.licenseDependency || 'Por verificar')}<br/>
                          <strong>Aprobación:</strong> ${esc(f.approvalRequired || 'Control de cambios')}
                        </td>
                        <td data-editable="1">${esc(f.suggestedOwner || 'TI / Seguridad')}</td>
                      </tr>
                    `).join('')}
                  </tbody>
                </table>

                <!-- 6. CHECKLIST DE CIERRE (SECCION 7) -->
                <h2 class="exec-h2" style="margin-top:26px;" data-editable="1">6. Constancia de Checklist de Cierre</h2>
                <table class="exec-table">
                  <thead>
                    <tr>
                      <th style="width:16%;">Estado</th>
                      <th style="width:84%;">Control de Calidad del Procedimiento de Solo Lectura</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${(data.closingChecklist || []).map((chk) => `
                      <tr>
                        <td><strong>${chk.checked ? 'Verificado' : 'Pendiente'}</strong></td>
                        <td data-editable="1">${esc(chk.label)}</td>
                      </tr>
                    `).join('')}
                  </tbody>
                </table>

                ${visualEvidences.length > 0 ? `
                  <!-- ANEXO VISUAL DE EVIDENCIAS GRAFICAS (CAPTURAS) -->
                  <h2 class="exec-h2" style="margin-top:26px;" data-editable="1">Anexo Visual. Capturas y Evidencias Gráficas Registradas</h2>
                  <p class="exec-p" data-editable="1">
                    Respaldo visual minimizado capturado directamente en los portales administrativos en cumplimiento de las restricciones de exportación y solo lectura.
                  </p>
                  <div class="exec-visual-grid">
                    ${visualEvidences.map((ve) => `
                      <div class="exec-visual-card">
                        <div class="exec-visual-head">
                          <div>
                            <strong>[${esc(ve.evidenceId)} · ${esc(ve.blockId)}. ${esc(ve.blockTitle)}]</strong>
                            <span style="color:#475569;margin-left:6px;" data-editable="1">${esc(ve.note || ve.fileName)}</span>
                          </div>
                          <span style="font-size:0.73rem;color:#64748b;">${esc(ve.folder)} · ${esc(ve.uploadedAt)}</span>
                        </div>
                        <div class="exec-visual-img-wrap">
                          <img src="${esc(ve.imgSrc)}" alt="${esc(ve.fileName)}" />
                        </div>
                      </div>
                    `).join('')}
                  </div>
                ` : ''}

                <!-- 7. ANEXO A: BITACORA Y ANEXO C: REFERENCIAS OFICIALES -->
                <h2 class="exec-h2" style="margin-top:26px;" data-editable="1">Anexo A. Bitácora de Recopilación</h2>
                <table class="exec-table">
                  <thead>
                    <tr>
                      <th style="width:19%;">Fecha / Zona</th>
                      <th style="width:10%;">Bloque</th>
                      <th style="width:27%;">Portal y Filtro</th>
                      <th style="width:18%;">Evidencia</th>
                      <th style="width:26%;">Observación / Límite</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${(data.bitacora || []).map((row) => `
                      <tr>
                        <td data-editable="1">${esc(row.timestamp)}</td>
                        <td><strong>${esc(row.block)}</strong></td>
                        <td data-editable="1">${esc(row.portalFilter)}</td>
                        <td style="font-size:0.75rem;" data-editable="1">${esc(row.evidence)}</td>
                        <td data-editable="1">${esc(row.observation)}</td>
                      </tr>
                    `).join('')}
                  </tbody>
                </table>

                <h2 class="exec-h2" style="margin-top:26px;" data-editable="1">Anexo C. Referencias Oficiales Consultadas</h2>
                <table class="exec-table exec-sources-table">
                  <tbody>
                    ${refs.map((r) => `
                      <tr>
                        <td style="width:36%;"><strong>${esc(r.title)}</strong></td>
                        <td><a href="${esc(r.url)}" target="_blank" rel="noopener noreferrer">${esc(r.url)}</a></td>
                      </tr>
                    `).join('')}
                  </tbody>
                </table>
                <p class="exec-p" style="font-size:0.78rem;color:#64748b;margin-top:8px;" data-editable="1">
                  Nota metodológica: rutas, licencias y campos de portales Microsoft 365 pueden cambiar según el anillo de actualización del tenant. Confirmar disponibilidad vigente antes de ejecutar cambios futuros en producción.
                </p>

              </td></tr></tbody>
              <tfoot><tr><td><div class="exec-print-margin-bottom"></div></td></tr></tfoot>
            </table>
          </section>
        </div>
      </div>
    `;

    // Eventos de edicion, carga de logo, impresion PDF limpia y exportacion HTML
    const docRoot = container.querySelector('[data-role="ai-editable-root"]');
    const editBtn = container.querySelector('[data-role="ai-toggle-edit"]');
    let editing = false;
    let hasManualEdits = false;

    if (editBtn) {
      editBtn.addEventListener('click', () => {
        editing = !editing;
        if (editing) hasManualEdits = true;
        docRoot.classList.toggle('exec-editing', editing);
        docRoot.querySelectorAll('[data-editable="1"]').forEach((el) => {
          el.contentEditable = editing ? 'true' : 'false';
        });
        editBtn.textContent = editing ? 'Finalizar edición' : 'Editar textos';
        editBtn.classList.toggle('btn-lang-active', editing);
      });
    }

    const printBtn = container.querySelector('[data-role="ai-print-pdf"]');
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

    const logoInp = container.querySelector('[data-role="ai-client-logo-file"]');
    if (logoInp && canUploadLogo) {
      logoInp.addEventListener('change', () => {
        const file = logoInp.files?.[0];
        if (!file) return;
        const r = new FileReader();
        r.onload = () => options.onUploadClientLogo(String(r.result || ''));
        r.readAsDataURL(file);
      });
    }

    const exportHtmlBtn = container.querySelector('[data-role="ai-export-html"]');
    if (exportHtmlBtn && typeof options.onExportHtml === 'function') {
      exportHtmlBtn.addEventListener('click', () => {
        options.onExportHtml(hasManualEdits ? docRoot.innerHTML : '');
      });
    }
  }

  global.CompucadAiReportEngine = {
    renderAiExecutiveDocument
  };
})(window);

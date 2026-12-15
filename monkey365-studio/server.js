const http = require('http');
const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');
const { DEMO_SCANS } = require('./sample-data/demo-scans');
const { slugify, createClientManager, createTranslationManager } = require('./lib/studio-services');
const { createAiAssessmentManager } = require('./lib/ai-assessment-service');

const PORT = process.env.PORT ? Number(process.env.PORT) : 3650;
const STUDIO_ROOT = __dirname;
const PUBLIC_DIR = path.join(STUDIO_ROOT, 'public');
const SCANS_DIR = path.join(STUDIO_ROOT, 'scans');
const AI_SCANS_DIR = path.join(STUDIO_ROOT, 'scans-ai');
const EXPORTS_DIR = path.join(STUDIO_ROOT, 'exports');
const TEMP_DIR = path.join(STUDIO_ROOT, '.tmp');
const DATA_DIR = path.join(STUDIO_ROOT, 'data');

const clientManager = createClientManager(DATA_DIR);
const translationManager = createTranslationManager(DATA_DIR);
const aiManager = createAiAssessmentManager({ aiScansDir: AI_SCANS_DIR, slugify });

const MONKEY_SRC_DIR = process.env.MONKEY365_SRC ||
  path.resolve(STUDIO_ROOT, '..', 'monkey365-main', 'src', 'monkey365');
const MONKEY_PSD1 = path.join(MONKEY_SRC_DIR, 'monkey365.psd1');

for (const dir of [SCANS_DIR, AI_SCANS_DIR, EXPORTS_DIR, TEMP_DIR]) {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
}

// ---------------------------------------------------------------------------
// Utilidades de lectura inteligente (soporta UTF-8, UTF-8 BOM y UTF-16LE de PS 5.1)
// ---------------------------------------------------------------------------
function readTextSmart(filePath) {
  const buf = fs.readFileSync(filePath);
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) {
    return buf.subarray(2).toString('utf16le');
  }
  if (buf.length >= 2 && buf[0] === 0xfe && buf[1] === 0xff) {
    return buf.subarray(2).swap16().toString('utf16le');
  }
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) {
    return buf.subarray(3).toString('utf8');
  }
  return buf.toString('utf8');
}

function parseJsonTextSmart(raw) {
  const cleaned = raw.replace(/^\uFEFF/, '').trim();
  return JSON.parse(cleaned);
}

function walkFiles(dir, ext, results = []) {
  if (!fs.existsSync(dir)) return results;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      walkFiles(full, ext, results);
    } else if (entry.isFile() && full.toLowerCase().endsWith(ext)) {
      results.push(full);
    }
  }
  return results;
}

function formatVisualFrameworkName(rawName) {
  const str = String(rawName || '').trim();
  if (!str) return 'Rules 365';
  if (/monkey\s*365|monkey/i.test(str)) {
    return 'Rules 365';
  }
  return str;
}
let cachedCatalog = null;
let cachedRuleMap = null;

function extractPsField(block, key) {
  const reStr = new RegExp(`\\b${key}\\s*=\\s*["']([^"']*)["']`, 'i');
  const m = block.match(reStr);
  return m ? m[1].trim() : '';
}

function extractPsBool(block, key, fallback = true) {
  const reBool = new RegExp(`\\b${key}\\s*=\\s*\\$(true|false)`, 'i');
  const m = block.match(reBool);
  return m ? m[1].toLowerCase() === 'true' : fallback;
}

function extractPsArray(block, key) {
  const reArr = new RegExp(`\\b${key}\\s*=\\s*@\\(([\\s\\S]*?)\\)`, 'i');
  const m = block.match(reArr);
  if (!m) return [];
  const matches = [...m[1].matchAll(/["']([^"']+)["']/g)];
  return matches.map((x) => x[1].trim()).filter(Boolean);
}

function parseCollectorFile(filePath, folderProvider) {
  try {
    const content = readTextSmart(filePath);
    const metaMatch = content.match(/\$monkey_metadata\s*=\s*@\{([\s\S]*?)\n\s*\}/i);
    if (!metaMatch) return null;
    const block = metaMatch[1];
    const id = extractPsField(block, 'Id');
    if (!id) return null;
    const provider = extractPsField(block, 'Provider') || folderProvider;
    const resource = extractPsField(block, 'Resource') || 'General';
    const collectorName = extractPsField(block, 'collectorName') || path.basename(filePath, '.ps1');
    const apiType = extractPsField(block, 'ApiType') || '';
    const description = extractPsField(block, 'description') || collectorName;
    const groups = extractPsArray(block, 'Group');
    const enabled = extractPsBool(block, 'enabled', true);
    const supportClientCredential = extractPsBool(block, 'supportClientCredential', true);

    return {
      id,
      provider,
      resource,
      collectorName,
      apiType,
      description,
      groups: groups.length ? groups : [resource],
      enabled,
      supportClientCredential
    };
  } catch {
    return null;
  }
}

function buildCatalog() {
  if (cachedCatalog && cachedRuleMap) {
    return { catalog: cachedCatalog, ruleMap: cachedRuleMap };
  }

  const collectors = [];
  const collectorsRoot = path.join(MONKEY_SRC_DIR, 'collectors');
  const providerDirs = [
    { dir: 'azure', label: 'Azure' },
    { dir: 'microsoft365', label: 'Microsoft365' },
    { dir: 'entraid', label: 'EntraID' }
  ];

  for (const p of providerDirs) {
    const files = walkFiles(path.join(collectorsRoot, p.dir), '.ps1');
    for (const f of files) {
      const parsed = parseCollectorFile(f, p.label);
      if (parsed) collectors.push(parsed);
    }
  }

  // Agrupar servicios soportados por proveedor
  const servicesByProvider = { Azure: new Set(), Microsoft365: new Set(), EntraID: new Set() };
  for (const c of collectors) {
    const bucket = servicesByProvider[c.provider] || servicesByProvider.Azure;
    for (const g of c.groups) bucket.add(g);
  }

  // Leer Rulesets
  const rulesetsDir = path.join(MONKEY_SRC_DIR, 'rules', 'rulesets');
  const rulesets = [];
  const ruleComplianceByFile = new Map();

  for (const rf of walkFiles(rulesetsDir, '.json')) {
    try {
      const json = parseJsonTextSmart(readTextSmart(rf));
      const fileName = path.basename(rf);
      const ruleEntries = json.rules ? Object.entries(json.rules) : [];

      for (const [ruleFile, configs] of ruleEntries) {
        if (Array.isArray(configs) && configs[0]) {
          const existing = ruleComplianceByFile.get(ruleFile) || { level: null, compliance: [] };
          if (configs[0].level && !existing.level) existing.level = configs[0].level;
          if (Array.isArray(configs[0].compliance)) {
            for (const comp of configs[0].compliance) {
              if (comp && comp.reference && !String(comp.reference).includes('_ARG_')) {
                existing.compliance.push(comp);
              }
            }
          }
          ruleComplianceByFile.set(ruleFile, existing);
        }
      }

      const lower = fileName.toLowerCase();
      const targetInstance = lower.includes('m365')
        ? 'Microsoft365'
        : lower.includes('entra')
          ? 'EntraID'
          : 'Azure';

      rulesets.push({
        id: fileName,
        fileName,
        fullPath: rf,
        targetInstance,
        frameworkName: formatVisualFrameworkName(json.framework?.name || fileName.replace('.json', '')),
        version: json.framework?.version || '1.0',
        about: (json.about || '').replace(/monkey\s*365/gi, 'Rules 365'),
        ruleCount: ruleEntries.length,
        extends: json.extends || []
      });
    } catch {
      // Ignorar rulesets malformados
    }
  }

  // Indexar hallazgos (rules/findings) para enriquecer cualquier JSON OCSF
  const findingsDir = path.join(MONKEY_SRC_DIR, 'rules', 'findings');
  const ruleMap = new Map();

  for (const ff of walkFiles(findingsDir, '.json')) {
    try {
      const json = parseJsonTextSmart(readTextSmart(ff));
      const baseFile = path.basename(ff);
      const fromRuleset = ruleComplianceByFile.get(baseFile);
      const cleanCompliance = [];

      if (fromRuleset && fromRuleset.compliance.length) {
        cleanCompliance.push(...fromRuleset.compliance);
      } else if (Array.isArray(json.compliance)) {
        for (const c of json.compliance) {
          if (c && c.name && (!c.reference || !String(c.reference).includes('_ARG_'))) {
            cleanCompliance.push(c);
          }
        }
      }

      const info = {
        idSuffix: json.idSuffix || json.id || baseFile.replace('.json', ''),
        level: (fromRuleset?.level || json.level || 'medium').toLowerCase(),
        serviceType: json.serviceType || json.provider || 'General',
        provider: json.provider || 'Azure',
        rationale: json.rationale && !String(json.rationale).includes('_ARG_') ? json.rationale : '',
        compliance: cleanCompliance
      };

      if (json.idSuffix) ruleMap.set(String(json.idSuffix).toLowerCase(), info);
      if (json.id) ruleMap.set(String(json.id).toLowerCase(), info);
    } catch {
      // Ignorar archivos con plantillas invalidas
    }
  }

  cachedRuleMap = ruleMap;
  cachedCatalog = {
    engineFound: fs.existsSync(MONKEY_PSD1),
    monkeySrcDir: MONKEY_SRC_DIR,
    monkeyPsd1: MONKEY_PSD1,
    collectors,
    servicesByProvider: {
      Azure: [...servicesByProvider.Azure].sort(),
      Microsoft365: [...servicesByProvider.Microsoft365].sort(),
      EntraID: [...servicesByProvider.EntraID].sort()
    },
    rulesets
  };

  return { catalog: cachedCatalog, ruleMap: cachedRuleMap };
}

// ---------------------------------------------------------------------------
// Normalizador de Reportes JSON OCSF -> Modelo Interactivo Rico
// ---------------------------------------------------------------------------
const SEVERITY_ORDER = { critical: 5, high: 4, medium: 3, low: 2, info: 1, informational: 1, good: 0, unknown: 2 };

function normalizeSeverity(rawSev, fallbackLevel, statusCode) {
  const s = String(rawSev || '').trim().toLowerCase();
  if (s && s !== 'unknown' && s !== 'other') {
    if (s === 'informational') return 'Info';
    return s.charAt(0).toUpperCase() + s.slice(1);
  }
  if (fallbackLevel) {
    const f = String(fallbackLevel).trim().toLowerCase();
    if (f && f !== 'good') return f.charAt(0).toUpperCase() + f.slice(1);
  }
  return statusCode === 'pass' ? 'Low' : 'Medium';
}

function normalizeStatus(rawStatus) {
  const st = String(rawStatus || 'fail').trim().toLowerCase();
  if (st === 'pass' || st === 'good' || st === 'healthy') return 'pass';
  if (st === 'manual' || st === 'review' || st === 'warning') return 'manual';
  return 'fail';
}

function classifyWorkload(provider, service) {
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

function mergeOcsfFiles(filePaths) {
  const merged = [];
  const seen = new Set();

  for (const fp of filePaths) {
    if (!fp || !fs.existsSync(fp)) continue;
    const raw = parseJsonTextSmart(readTextSmart(fp));
    const arr = Array.isArray(raw) ? raw : Array.isArray(raw.entries) ? raw.entries : [raw];
    for (const item of arr) {
      if (!item || typeof item !== 'object') continue;
      const code = item.metadata?.eventCode || item.findingInfo?.id || item.findingInfo?.title || '';
      const status = item.statusCode || item.status || '';
      const resKey = item.resources?.id || item.resources?.name || JSON.stringify(item.resources?.data?.[0]?.metadata || {});
      const dedupKey = `${code}|${status}|${resKey}`;
      if (seen.has(dedupKey)) continue;
      seen.add(dedupKey);
      merged.push(item);
    }
  }
  return merged;
}

function normalizeOcsfScan(scanMeta, rawEntries) {
  const { ruleMap } = buildCatalog();
  const entries = Array.isArray(rawEntries) ? rawEntries : [rawEntries];
  const findingsMap = new Map();

  let detectedTenantName = scanMeta.tenantName || '';
  let detectedTenantId = scanMeta.tenantId || '';
  let detectedProvider = scanMeta.provider || '';
  let detectedTime = scanMeta.createdAt || '';

  for (const item of entries) {
    if (!item || typeof item !== 'object') continue;

    const rawEventCode = item.metadata?.eventCode || item.findingId || item.findingInfo?.id || 'finding_rule';
    const catalogRule = ruleMap.get(String(rawEventCode).toLowerCase());
    const eventCode = String(rawEventCode).replace(/^Monkey365--?/i, 'rules365_');
    const statusCode = normalizeStatus(item.statusCode || item.status);
    const severity = normalizeSeverity(item.severity, catalogRule?.level, statusCode);
    const service =
      item.resources?.group?.name ||
      catalogRule?.serviceType ||
      item.serviceName ||
      item.unmapped?.resource ||
      item.unmapped?.provider ||
      'General';
    const provider = item.unmapped?.provider || item.cloud?.provider || catalogRule?.provider || 'Cloud';

    if (!detectedTenantName && item.cloud?.organization?.name) {
      detectedTenantName = item.cloud.organization.name;
    }
    if (!detectedTenantId && item.cloud?.organization?.id) {
      detectedTenantId = item.cloud.organization.id;
    }
    if (!detectedProvider && item.cloud?.provider) {
      detectedProvider = item.cloud.provider;
    }
    if (!detectedTime && (item.time || item.findingInfo?.createdTime)) {
      detectedTime = item.time || item.findingInfo.createdTime;
    }

    const key = `${eventCode}::${statusCode}`;
    if (!findingsMap.has(key)) {
      const compliance = [];
      const rawComp = item.unmapped?.compliance || catalogRule?.compliance || [];
      if (Array.isArray(rawComp)) {
        for (const c of rawComp) {
          if (c && (c.name || c.reference)) {
            const cleanFwName = formatVisualFrameworkName(c.name || 'Rules 365');
            compliance.push({
              name: cleanFwName,
              version: cleanFwName === 'Rules 365' ? '' : (c.version || ''),
              reference: c.reference || 'N/A',
              profile: c.profile || 'Level 1'
            });
          }
        }
      }

      findingsMap.set(key, {
        id: key,
        eventCode,
        pluginId: item.unmapped?.pluginId || '',
        title: item.findingInfo?.title || item.findingTitle || eventCode,
        description: item.findingInfo?.description || item.findingDescription || '',
        rationale: item.unmapped?.rationale || catalogRule?.rationale || item.findingRationale || '',
        remediation: item.remediation?.description || item.findingRemediation || '',
        references: Array.isArray(item.remediation?.references) ? item.remediation.references : [],
        severity,
        severityRank: SEVERITY_ORDER[severity.toLowerCase()] ?? 2,
        statusCode,
        service,
        workload: classifyWorkload(provider, service),
        provider,
        compliance,
        affectedResources: []
      });
    }

    const group = findingsMap.get(key);
    const resObj = item.resources || {};
    const rawMeta = Array.isArray(resObj.data) && resObj.data[0]?.metadata && Object.keys(resObj.data[0].metadata).length > 0
      ? resObj.data[0].metadata
      : null;

    if (resObj.name || resObj.id || rawMeta) {
      group.affectedResources.push({
        name: resObj.name || rawMeta?.name || rawMeta?.userPrincipalName || rawMeta?.id || 'Recurso evaluado',
        type: resObj.type || rawMeta?.type || service,
        id: resObj.id || rawMeta?.id || '',
        region: resObj.region || item.cloud?.region || 'global',
        metadata: rawMeta || { name: resObj.name, type: resObj.type, id: resObj.id, region: resObj.region }
      });
    }
  }

  const findings = [...findingsMap.values()].sort((a, b) => {
    const statusWeight = { fail: 3, manual: 2, pass: 1 };
    if (statusWeight[b.statusCode] !== statusWeight[a.statusCode]) {
      return statusWeight[b.statusCode] - statusWeight[a.statusCode];
    }
    return b.severityRank - a.severityRank;
  });

  // Calcular metricas globales, por servicio y por marco CIS
  let failCount = 0;
  let passCount = 0;
  let manualCount = 0;
  let affectedResourcesTotal = 0;

  const bySeverity = { Critical: 0, High: 0, Medium: 0, Low: 0, Info: 0 };
  const byServiceMap = new Map();
  const byWorkloadMap = new Map();
  const complianceMap = new Map();

  for (const f of findings) {
    affectedResourcesTotal += f.statusCode === 'fail' ? Math.max(1, f.affectedResources.length) : 0;

    if (f.statusCode === 'fail') {
      failCount++;
      bySeverity[f.severity] = (bySeverity[f.severity] || 0) + 1;
    } else if (f.statusCode === 'pass') {
      passCount++;
    } else {
      manualCount++;
    }

    const wl = f.workload || classifyWorkload(f.provider, f.service);
    if (!byWorkloadMap.has(wl)) {
      byWorkloadMap.set(wl, { workload: wl, fail: 0, pass: 0, manual: 0, total: 0 });
    }
    const wlObj = byWorkloadMap.get(wl);
    wlObj[f.statusCode]++;
    wlObj.total++;

    if (!byServiceMap.has(f.service)) {
      byServiceMap.set(f.service, { service: f.service, workload: wl, fail: 0, pass: 0, manual: 0, criticalOrHigh: 0, total: 0 });
    }
    const srv = byServiceMap.get(f.service);
    srv[f.statusCode]++;
    srv.total++;
    if (f.statusCode === 'fail' && (f.severity === 'Critical' || f.severity === 'High')) {
      srv.criticalOrHigh++;
    }

    for (const c of f.compliance) {
      const fwKey = `${c.name}${c.version ? ' v' + c.version : ''}`;
      if (!complianceMap.has(fwKey)) {
        complianceMap.set(fwKey, {
          framework: fwKey,
          pass: 0,
          fail: 0,
          manual: 0,
          controls: []
        });
      }
      const fw = complianceMap.get(fwKey);
      fw[f.statusCode]++;
      fw.controls.push({
        reference: c.reference || 'Control',
        profile: c.profile || 'Level 1',
        title: f.title,
        service: f.service,
        severity: f.severity,
        statusCode: f.statusCode,
        findingId: f.id,
        affectedCount: f.affectedResources.length
      });
    }
  }

  const evaluatedTotal = failCount + passCount;
  const securityScore = evaluatedTotal > 0 ? Math.round((passCount / evaluatedTotal) * 100) : 100;

  const byService = [...byServiceMap.values()].sort((a, b) => b.fail - a.fail || b.total - a.total);
  const byWorkload = [...byWorkloadMap.values()].sort((a, b) => b.fail - a.fail || b.total - a.total);
  const complianceFrameworks = [...complianceMap.values()].map((fw) => ({
    ...fw,
    controls: fw.controls.sort((a, b) => String(a.reference).localeCompare(String(b.reference), undefined, { numeric: true }))
  }));

  const rawFwSummary = scanMeta.frameworkSummary
    ? String(scanMeta.frameworkSummary).replace(/monkey\s*365(\s+for\s+entra\s+id)?(\s+v[0-9.]+)?/gi, 'Rules 365').replace(/monkey\s+entra/gi, 'Rules 365')
    : '';
  const fwSummary = rawFwSummary ||
    (complianceFrameworks.length > 1
      ? `${complianceFrameworks.length} marcos (${complianceFrameworks.map((f) => f.framework).join(' · ')})`
      : complianceFrameworks[0]?.framework || 'Rules 365');

  translationManager.attachCachedTranslations(findings);
  const resolvedClientName = scanMeta.clientName || (scanMeta.isDemo ? 'Demostración' : detectedTenantName || 'Sin cliente asignado');
  const resolvedClientLogo = scanMeta.clientLogo || clientManager.getClientLogo(scanMeta.clientId, resolvedClientName) || '';

  return {
    id: scanMeta.id,
    name: scanMeta.name || `Reporte ${detectedProvider || 'Cloud'} - ${detectedTenantName || 'Tenant'}`,
    clientName: resolvedClientName,
    clientId: scanMeta.clientId || null,
    clientLogo: resolvedClientLogo,
    isDemo: Boolean(scanMeta.isDemo),
    createdAt: detectedTime || new Date().toISOString(),
    provider: detectedProvider || 'Cloud',
    tenantName: detectedTenantName || 'Organización Evaluada',
    tenantId: detectedTenantId || 'N/A',
    frameworkSummary: fwSummary,
    summary: {
      totalRules: findings.length,
      fail: failCount,
      pass: passCount,
      manual: manualCount,
      securityScore,
      affectedResourcesTotal,
      rawEventsCount: entries.length,
      bySeverity
    },
    byWorkload,
    byService,
    complianceFrameworks,
    findings
  };
}

// ---------------------------------------------------------------------------
// Gestion de escaneos guardados en disco + Demos
// ---------------------------------------------------------------------------
function findScanFileById(targetId) {
  const cleanId = String(targetId || '').replace(/\.json$/i, '');
  const allJson = walkFiles(SCANS_DIR, '.json');
  for (const fullPath of allJson) {
    const base = path.basename(fullPath, '.json');
    if (base === cleanId) return fullPath;
    try {
      const raw = parseJsonTextSmart(readTextSmart(fullPath));
      if (raw && raw.id === cleanId) return fullPath;
    } catch {
      // Ignorar archivos dañados
    }
  }
  return null;
}

function listSavedScans() {
  const list = [];

  if (fs.existsSync(SCANS_DIR)) {
    const files = walkFiles(SCANS_DIR, '.json');
    for (const fullPath of files) {
      try {
        const stat = fs.statSync(fullPath);
        const raw = parseJsonTextSmart(readTextSmart(fullPath));
        const entries = Array.isArray(raw) ? raw : raw.entries || [raw];
        const first = entries[0] || {};
        const id = raw.id || path.basename(fullPath, '.json');
        const tenantName = raw.tenantName || first.cloud?.organization?.name || 'Tenant';
        const relDir = path.relative(SCANS_DIR, path.dirname(fullPath));
        const inferredClient = raw.clientName || (relDir && relDir !== '.' ? relDir : tenantName || 'Sin cliente asignado');

        list.push({
          id,
          name: raw.name || `${first.cloud?.provider || 'Cloud'} — ${tenantName}`,
          clientName: inferredClient,
          clientId: raw.clientId || null,
          isDemo: false,
          createdAt: raw.createdAt || first.time || stat.mtime.toISOString(),
          provider: raw.provider || first.cloud?.provider || 'Cloud',
          tenantName,
          recordCount: entries.length,
          fileName: path.relative(SCANS_DIR, fullPath)
        });
      } catch {
        // Ignorar archivos que no sean reportes
      }
    }
  }

  list.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

  for (const demo of Object.values(DEMO_SCANS)) {
    list.push({
      id: demo.id,
      name: demo.name,
      clientName: 'Ejemplos / Demostración',
      clientId: 'demo',
      isDemo: true,
      createdAt: demo.createdAt,
      provider: demo.provider,
      tenantName: demo.tenantName,
      recordCount: demo.entries.length
    });
  }

  return list;
}

function loadScanById(id) {
  if (DEMO_SCANS[id]) {
    const d = DEMO_SCANS[id];
    return normalizeOcsfScan({ ...d, clientName: 'Ejemplos / Demostración' }, d.entries);
  }
  const filePath = findScanFileById(id);
  if (!filePath || !fs.existsSync(filePath)) return null;

  const raw = parseJsonTextSmart(readTextSmart(filePath));
  const safeId = raw.id || path.basename(filePath, '.json');
  if (Array.isArray(raw)) {
    return normalizeOcsfScan({ id: safeId }, raw);
  }
  if (Array.isArray(raw.entries)) {
    return normalizeOcsfScan({ ...raw, id: safeId }, raw.entries);
  }
  if (raw.findings && raw.summary) {
    raw.frameworkSummary = String(raw.frameworkSummary || 'Rules 365')
      .replace(/monkey\s*365(\s+for\s+entra\s+id)?(\s+v[0-9.]+)?/gi, 'Rules 365')
      .replace(/monkey\s+entra(\s+v[0-9.]+)?/gi, 'Rules 365');
    if (Array.isArray(raw.complianceFrameworks)) {
      raw.complianceFrameworks.forEach((fw) => {
        fw.framework = formatVisualFrameworkName(fw.framework);
      });
    }
    raw.findings.forEach((f) => {
      if (f.eventCode) f.eventCode = String(f.eventCode).replace(/^Monkey365--?/i, 'rules365_');
      if (Array.isArray(f.compliance)) {
        f.compliance.forEach((c) => {
          c.name = formatVisualFrameworkName(c.name);
          if (c.name === 'Rules 365') c.version = '';
        });
      }
    });
    translationManager.attachCachedTranslations(raw.findings);
    return raw;
  }
  return normalizeOcsfScan({ id: safeId }, [raw]);
}

// ---------------------------------------------------------------------------
// Generador de vista previa del comando PowerShell
// ---------------------------------------------------------------------------
function buildPowerShellPreview(cfg) {
  if (cfg.instance === 'FullStack') {
    return [
      `Import-Module "${MONKEY_PSD1}" -Force`,
      '',
      '# Fase 1: Microsoft Entra ID (Rules 365)',
      `Invoke-Monkey365 -IncludeEntraID -RuleSet "...\\monkey_entra_0.1.json" -ExportTo JSON -Threads ${Number(cfg.threads) || 2}`,
      '',
      '# Fase 2: Microsoft 365 + Entra ID (cis_m365_7.0.0.json)',
      `Invoke-Monkey365 -Instance Microsoft365 -IncludeEntraID -RuleSet "...\\cis_m365_7.0.0.json" -ExportTo JSON -Threads ${Number(cfg.threads) || 2}`,
      '',
      '# Fase 3: Microsoft Azure (cis_azure_6.0.json)',
      `Invoke-Monkey365 -Instance Azure ${cfg.allSubscriptions ? '-AllSubscriptions ' : ''}-RuleSet "...\\cis_azure_6.0.json" -ExportTo JSON -Threads ${Number(cfg.threads) || 2}`,
      '',
      '# Compucad Assessment 365 consolida automaticamente los JSON de las 3 fases.'
    ].join('\n');
  }

  const lines = [
    `Import-Module "${MONKEY_PSD1}" -Force`,
    '',
    '$params = @{'
  ];
  if (cfg.instance && cfg.instance !== 'EntraID') lines.push(`    Instance = '${cfg.instance}'`);
  if (cfg.environment) lines.push(`    Environment = '${cfg.environment}'`);
  if (cfg.includeEntraID || cfg.instance === 'EntraID') lines.push('    IncludeEntraID = $true');

  if (cfg.instance !== 'EntraID' && Array.isArray(cfg.collectGroups) && cfg.collectGroups.length > 0) {
    const grp = cfg.collectGroups.map((g) => `'${g}'`).join(', ');
    lines.push(`    Collect = @(${grp})`);
  }
  if (Array.isArray(cfg.includeCollectors) && cfg.includeCollectors.length > 0) {
    const inc = cfg.includeCollectors.map((c) => `'${c}'`).join(', ');
    lines.push(`    IncludeCollector = @(${inc})`);
  }
  if (Array.isArray(cfg.excludeCollectors) && cfg.excludeCollectors.length > 0) {
    const exc = cfg.excludeCollectors.map((c) => `'${c}'`).join(', ');
    lines.push(`    ExcludeCollector = @(${exc})`);
  }
  if (cfg.instance === 'Azure') {
    if (cfg.allSubscriptions) lines.push('    AllSubscriptions = $true');
    else if (cfg.subscriptions) lines.push(`    Subscriptions = '${cfg.subscriptions}'`);
    if (cfg.resourceGroups) lines.push(`    ResourceGroups = @(${cfg.resourceGroups.split(',').map((s) => `'${s.trim()}'`).join(', ')})`);
  }
  if (cfg.tenantId) lines.push(`    TenantId = '${cfg.tenantId}'`);

  if (cfg.authMode === 'devicecode') {
    lines.push('    DeviceCode = $true');
  } else if (cfg.authMode === 'clientsecret') {
    lines.push(`    ClientId = '${cfg.clientId || '<CLIENT_ID>'}'`);
    lines.push(`    ClientSecret = (ConvertTo-SecureString '<SECRET>' -AsPlainText -Force)`);
  } else if (cfg.authMode === 'certificate') {
    lines.push(`    ClientId = '${cfg.clientId || '<CLIENT_ID>'}'`);
    lines.push(`    Certificate = '${cfg.certificatePath || 'C:\\cert.pfx'}'`);
  } else {
    lines.push(`    PromptBehavior = '${cfg.promptBehavior || 'SelectAccount'}'`);
  }

  if (cfg.rulesetPath) lines.push(`    RuleSet = '${cfg.rulesetPath}'`);
  const exports = Array.from(new Set(['JSON', ...(cfg.exportFormats || [])]));
  lines.push(`    ExportTo = @(${exports.map((e) => `'${e}'`).join(', ')})`);
  lines.push(`    Threads = ${Number(cfg.threads) || 2}`);
  lines.push('}');
  lines.push('', 'Invoke-Monkey365 @params');
  return lines.join('\n');
}

// ---------------------------------------------------------------------------
// Ejecutor en segundo plano + Streaming SSE en vivo
// ---------------------------------------------------------------------------
const activeAssessment = {
  running: false,
  startedAt: null,
  process: null,
  logs: [],
  deviceCode: null,
  resultScanId: null,
  error: null
};
const sseClients = new Set();

function broadcastSse(event, payload) {
  const msg = `event: ${event}\ndata: ${JSON.stringify(payload)}\n\n`;
  for (const res of sseClients) {
    try {
      res.write(msg);
    } catch {
      sseClients.delete(res);
    }
  }
}

function appendLog(line) {
  const clean = String(line || '').replace(/\r/g, '').trim();
  if (!clean) return;

  const entry = { ts: new Date().toISOString(), text: clean };
  activeAssessment.logs.push(entry);
  if (activeAssessment.logs.length > 1500) activeAssessment.logs.shift();

  // Detectar codigo Device Login de Microsoft para mostrarlo de forma visual
  const codeMatch = clean.match(/enter the code\s+([A-Z0-9]{7,12})\s+to authenticate/i) ||
    clean.match(/c[oó]digo\s+([A-Z0-9]{7,12})/i);
  if (codeMatch) {
    activeAssessment.deviceCode = {
      code: codeMatch[1],
      url: 'https://microsoft.com/devicelogin',
      message: clean
    };
    broadcastSse('devicecode', activeAssessment.deviceCode);
  }

  broadcastSse('log', entry);
}

// ---------------------------------------------------------------------------
// Generador de Reporte HTML Autonomo (100% interactivo y sin servidor)
// ---------------------------------------------------------------------------
function getEmbeddedLogoDataUri(filename = 'compucad-logo.png') {
  try {
    const logoPath = path.join(PUBLIC_DIR, filename);
    if (fs.existsSync(logoPath)) {
      const b64 = fs.readFileSync(logoPath).toString('base64');
      return `data:image/png;base64,${b64}`;
    }
  } catch {
    // Fallback sin imagen
  }
  return '';
}

function generateStandaloneHtml(reportData) {
  const css = fs.readFileSync(path.join(PUBLIC_DIR, 'styles.css'), 'utf8');
  const diagJs = fs.readFileSync(path.join(PUBLIC_DIR, 'diagnostic-engine.js'), 'utf8');
  const engineJs = fs.readFileSync(path.join(PUBLIC_DIR, 'report-engine.js'), 'utf8');
  const logoDataUri = getEmbeddedLogoDataUri('compucad-logo.png');
  const lightLogoDataUri = getEmbeddedLogoDataUri('compucad-logo-light.png') || logoDataUri;
  const safeJson = JSON.stringify(reportData).replace(/<\/script/gi, '<\\/script');
  const safeTitle = String(reportData.name || 'Compucad Assessment 365')
    .replace(/[<>&"]/g, (ch) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;' }[ch]));

  const logoHtml = logoDataUri
    ? `<img src="${logoDataUri}" alt="Compucad" class="brand-logo" />`
    : `<div class="brand-emblem">365</div>`;
  const faviconHtml = logoDataUri
    ? `<link rel="icon" type="image/png" href="${logoDataUri}" />`
    : '';

  return `<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${safeTitle} — Compucad Assessment 365</title>
  ${faviconHtml}
  <style>${css}</style>
</head>
<body class="standalone-report-body">
  <div class="bg-stage" aria-hidden="true">
    <div class="bg-mesh"></div>
    <div class="bg-vignette"></div>
    <div class="bg-grain"></div>
  </div>

  <div class="app-shell standalone-shell">
    <header class="topbar glass-panel no-print">
      <div class="brand-block">
        ${logoHtml}
        <div>
          <h1 class="brand-title">Compucad Assessment 365</h1>
          <p class="brand-subtitle">${safeTitle}</p>
        </div>
      </div>
      <div class="topbar-actions">
        <button type="button" class="btn btn-primary btn-sm" onclick="var t=document.title;document.title=' ';window.print();setTimeout(function(){document.title=t;},600);">
          Imprimir / Guardar PDF
        </button>
      </div>
    </header>

    <main id="standaloneReportRoot" class="main-stage"></main>
  </div>

  <script id="monkey-standalone-data" type="application/json">${safeJson}</script>
  <script>${diagJs}</script>
  <script>${engineJs}</script>
  <script>
    (function() {
      const raw = document.getElementById('monkey-standalone-data').textContent;
      const report = JSON.parse(raw);
      const root = document.getElementById('standaloneReportRoot');
      window.MonkeyReportEngine.renderReport(root, report, {
        standalone: true,
        compucadLogoLightSrc: ${JSON.stringify(lightLogoDataUri)}
      });

      const origTitle = document.title;
      window.addEventListener('beforeprint', function() { document.title = ' '; });
      window.addEventListener('afterprint', function() { document.title = origTitle; });
    })();
  </script>
</body>
</html>`;
}

function generateStandaloneExecutiveDocHtml(reportData, customDocInnerHtml = '') {
  const css = fs.readFileSync(path.join(PUBLIC_DIR, 'styles.css'), 'utf8');
  const diagJs = fs.readFileSync(path.join(PUBLIC_DIR, 'diagnostic-engine.js'), 'utf8');
  const lightLogoDataUri = getEmbeddedLogoDataUri('compucad-logo-light.png') || getEmbeddedLogoDataUri('compucad-logo.png');
  const safeTitle = String(reportData?.name || 'Informe Diagnóstico Ejecutivo')
    .replace(/[<>&"]/g, (ch) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;' }[ch]));

  const resolvedCustomHtml = customDocInnerHtml
    ? customDocInnerHtml.replace(/src="\/compucad-logo-light\.png"/g, `src="${lightLogoDataUri}"`)
    : '';
  const safeJson = JSON.stringify(reportData || {}).replace(/<\/script/gi, '<\\/script');

  return `<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${safeTitle} — Informe Ejecutivo Compucad</title>
  <style>
    ${css}
    body.exec-standalone-body { background: #e5e7eb; color: #111827; padding: 24px 12px; }
    .exec-standalone-bar { max-width: 880px; margin: 0 auto 16px; display: flex; justify-content: flex-end; gap: 10px; }
    @media print { body.exec-standalone-body { background: #ffffff; padding: 0; } .exec-standalone-bar { display: none !important; } }
  </style>
</head>
<body class="exec-standalone-body printing-exec-doc">
  <div class="exec-standalone-bar no-print">
    <button type="button" class="btn btn-primary btn-sm" style="background:#111827;color:#ffffff;border-color:#111827;" onclick="var t=document.title;document.title=' ';window.print();setTimeout(function(){document.title=t;},600);">
      Imprimir / Guardar como PDF
    </button>
  </div>
  <div id="execStandaloneMount">
    ${resolvedCustomHtml ? `<div class="exec-document-canvas">${resolvedCustomHtml}</div>` : ''}
  </div>
  <script>
    (function() {
      const origTitle = document.title;
      window.addEventListener('beforeprint', function() { document.title = ' '; });
      window.addEventListener('afterprint', function() { document.title = origTitle; });
    })();
  </script>
  ${!resolvedCustomHtml ? `
    <script id="exec-doc-data" type="application/json">${safeJson}</script>
    <script>${diagJs}</script>
    <script>
      (function() {
        const rep = JSON.parse(document.getElementById('exec-doc-data').textContent);
        window.MonkeyDiagnosticEngine.renderExecutiveDocument(
          document.getElementById('execStandaloneMount'),
          rep,
          { standalone: true, standaloneDocOnly: true, compucadLogoLightSrc: ${JSON.stringify(lightLogoDataUri)} }
        );
      })();
    </script>
  ` : ''}
</body>
</html>`;
}

// ---------------------------------------------------------------------------
// Estado SSE y Generador HTML Independiente para Modulo Assessment de IA
// ---------------------------------------------------------------------------
const activeAiAssessment = {
  running: false,
  startedAt: null,
  process: null,
  logs: [],
  deviceCode: null,
  resultAssessmentId: null,
  error: null
};
const aiSseClients = new Set();

function broadcastAiSse(event, payload) {
  const msg = `event: ${event}\ndata: ${JSON.stringify(payload)}\n\n`;
  for (const res of aiSseClients) {
    try {
      res.write(msg);
    } catch {
      aiSseClients.delete(res);
    }
  }
}

function appendAiLog(line) {
  const clean = String(line || '').replace(/\r/g, '').trim();
  if (!clean) return;
  const entry = { ts: new Date().toISOString(), text: clean };
  activeAiAssessment.logs.push(entry);
  if (activeAiAssessment.logs.length > 1000) activeAiAssessment.logs.shift();

  const codeMatch = clean.match(/enter the code\s+([A-Z0-9]{7,12})\s+to authenticate/i) ||
    clean.match(/c[oó]digo\s+([A-Z0-9]{7,12})/i);
  if (codeMatch) {
    activeAiAssessment.deviceCode = {
      code: codeMatch[1],
      url: 'https://microsoft.com/devicelogin',
      message: clean
    };
    broadcastAiSse('devicecode', activeAiAssessment.deviceCode);
  }
  broadcastAiSse('log', entry);
}

function generateStandaloneAiReportHtml(aiData, customDocInnerHtml = '') {
  const css = fs.readFileSync(path.join(PUBLIC_DIR, 'styles.css'), 'utf8');
  const aiReportJs = fs.readFileSync(path.join(PUBLIC_DIR, 'ai-report-engine.js'), 'utf8');
  const lightLogoDataUri = getEmbeddedLogoDataUri('compucad-logo-light.png') || getEmbeddedLogoDataUri('compucad-logo.png');
  const safeTitle = String(aiData?.name || 'Assessment de Seguridad y Gobierno Microsoft 365 Copilot')
    .replace(/[<>&"]/g, (ch) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;' }[ch]));

  let resolvedCustomHtml = customDocInnerHtml
    ? customDocInnerHtml.replace(/src="\/compucad-logo-light\.png"/g, `src="${lightLogoDataUri}"`)
    : '';
  if (resolvedCustomHtml && aiData?.blocks) {
    for (const blk of aiData.blocks) {
      for (const att of blk.attachments || []) {
        if (att.embeddedDataUri) {
          const apiUrl = `/api/ai/assessments/${encodeURIComponent(aiData.id)}/file/${encodeURIComponent(blk.folder)}/${encodeURIComponent(att.fileName)}`;
          resolvedCustomHtml = resolvedCustomHtml.split(`src="${apiUrl}"`).join(`src="${att.embeddedDataUri}"`);
        }
      }
    }
  }
  const safeJson = JSON.stringify(aiData || {}).replace(/<\/script/gi, '<\\/script');

  return `<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${safeTitle}</title>
  <style>
    ${css}
    body.exec-standalone-body { background: #e5e7eb; color: #111827; padding: 24px 12px; }
    .exec-standalone-bar { max-width: 880px; margin: 0 auto 16px; display: flex; justify-content: flex-end; gap: 10px; }
    @media print { body.exec-standalone-body { background: #ffffff; padding: 0; } .exec-standalone-bar { display: none !important; } }
  </style>
</head>
<body class="exec-standalone-body printing-exec-doc">
  <div class="exec-standalone-bar no-print">
    <button type="button" class="btn btn-primary btn-sm" style="background:#111827;color:#ffffff;border-color:#111827;" onclick="var t=document.title;document.title=' ';window.print();setTimeout(function(){document.title=t;},600);">
      Imprimir / Guardar como PDF
    </button>
  </div>
  <div id="aiExecStandaloneMount">
    ${resolvedCustomHtml ? `<div class="exec-document-canvas">${resolvedCustomHtml}</div>` : ''}
  </div>
  <script>
    (function() {
      const origTitle = document.title;
      window.addEventListener('beforeprint', function() { document.title = ' '; });
      window.addEventListener('afterprint', function() { document.title = origTitle; });
    })();
  </script>
  ${!resolvedCustomHtml ? `
    <script id="ai-exec-doc-data" type="application/json">${safeJson}</script>
    <script>${aiReportJs}</script>
    <script>
      (function() {
        const rep = JSON.parse(document.getElementById('ai-exec-doc-data').textContent);
        window.CompucadAiReportEngine.renderAiExecutiveDocument(
          document.getElementById('aiExecStandaloneMount'),
          rep,
          { standalone: true, standaloneDocOnly: true, compucadLogoLightSrc: ${JSON.stringify(lightLogoDataUri)} }
        );
      })();
    </script>
  ` : ''}
</body>
</html>`;
}

// ---------------------------------------------------------------------------
// Servidor HTTP y Rutas REST
// ---------------------------------------------------------------------------
const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.webp': 'image/webp',
  '.gif': 'image/gif',
  '.svg': 'image/svg+xml',
  '.csv': 'text/csv; charset=utf-8',
  '.pdf': 'application/pdf'
};

function sendJson(res, status, data) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' });
  res.end(JSON.stringify(data));
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > 80 * 1024 * 1024) {
        reject(new Error('El archivo excede el limite de 80 MB.'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')));
    req.on('error', reject);
  });
}

const server = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, `http://${req.headers.host || 'localhost'}`);
    const pathname = url.pathname;

    // API: Catalogo de Collectors y Rulesets
    if (req.method === 'GET' && pathname === '/api/catalog') {
      const { catalog } = buildCatalog();
      return sendJson(res, 200, catalog);
    }

    // API: Clientes registrados y verificacion de similitud
    if (req.method === 'GET' && pathname === '/api/clients') {
      return sendJson(res, 200, { clients: clientManager.loadClients() });
    }

    if (req.method === 'POST' && pathname === '/api/clients/check') {
      const body = JSON.parse(await readBody(req));
      return sendJson(res, 200, clientManager.checkClientMatches(body.name || ''));
    }

    if (req.method === 'POST' && pathname === '/api/clients') {
      const body = JSON.parse(await readBody(req));
      const resClient = clientManager.ensureClient(body.name, {
        forceCreate: Boolean(body.forceCreate),
        existingClientId: body.existingClientId || null,
        logoDataUri: body.logoDataUri || null
      });
      if (resClient.needsConfirmation) {
        return sendJson(res, 409, resClient);
      }
      return sendJson(res, 200, resClient);
    }

    if (req.method === 'POST' && pathname === '/api/clients/logo') {
      const body = JSON.parse(await readBody(req));
      const updatedClient = clientManager.setClientLogo({
        clientId: body.clientId || null,
        clientName: body.clientName || '',
        logoDataUri: body.logoDataUri || ''
      });
      if (body.scanId && !DEMO_SCANS[body.scanId]) {
        const fp = findScanFileById(body.scanId);
        if (fp && fs.existsSync(fp)) {
          try {
            const raw = parseJsonTextSmart(readTextSmart(fp));
            if (raw && !Array.isArray(raw)) {
              raw.clientLogo = body.logoDataUri || '';
              if (updatedClient) {
                raw.clientId = updatedClient.id;
                raw.clientName = updatedClient.name;
              }
              fs.writeFileSync(fp, JSON.stringify(raw, null, 2), 'utf8');
            }
          } catch {
            // Ignorar si es formato plano antiguo
          }
        }
      }
      return sendJson(res, 200, { ok: true, client: updatedClient });
    }

    // API: Traduccion bajo demanda EN -> ES con cache persistente
    if (req.method === 'POST' && pathname === '/api/translate') {
      const body = JSON.parse(await readBody(req));
      let findingsToTranslate = Array.isArray(body.findings) ? body.findings : null;
      if (!findingsToTranslate && body.scanId) {
        const rep = loadScanById(body.scanId);
        findingsToTranslate = rep?.findings || [];
      }
      if (!findingsToTranslate || !findingsToTranslate.length) {
        return sendJson(res, 400, { error: 'No hay hallazgos para traducir.' });
      }
      const translations = await translationManager.translateFindingsBatch(findingsToTranslate);
      return sendJson(res, 200, { translations });
    }

    // API: Lista de escaneos y Demos
    if (req.method === 'GET' && pathname === '/api/scans') {
      return sendJson(res, 200, { scans: listSavedScans() });
    }

    // API: Detalle normalizado de un escaneo
    if (req.method === 'GET' && pathname.startsWith('/api/scans/')) {
      const scanId = decodeURIComponent(pathname.slice('/api/scans/'.length));
      const report = loadScanById(scanId);
      if (!report) return sendJson(res, 404, { error: 'Reporte no encontrado.' });
      return sendJson(res, 200, report);
    }

    // API: Importar archivo JSON externo (guardado por cliente y fecha)
    if (req.method === 'POST' && pathname === '/api/scans/import') {
      const body = JSON.parse(await readBody(req));
      if (!body.customName || !String(body.customName).trim()) {
        return sendJson(res, 400, { error: 'El nombre del assessment es obligatorio.' });
      }
      const clientResolution = clientManager.ensureClient(body.clientName, {
        forceCreate: Boolean(body.forceNewClient),
        existingClientId: body.clientId || null,
        logoDataUri: body.clientLogo || null
      });
      if (clientResolution.needsConfirmation) {
        return sendJson(res, 409, {
          needsClientConfirmation: true,
          proposedName: clientResolution.proposedName,
          similarMatches: clientResolution.similarMatches
        });
      }

      const client = clientResolution.client;
      const parsed = typeof body.content === 'string' ? parseJsonTextSmart(body.content) : body.content;
      const entries = Array.isArray(parsed) ? parsed : parsed.entries || [parsed];
      const nowIso = new Date().toISOString();
      const scanTitle = String(body.customName).trim();
      const { id, filePath } = clientManager.buildDatedScanPath(SCANS_DIR, client.name, scanTitle, nowIso);

      const savedWrapper = {
        id,
        name: scanTitle,
        clientId: client.id,
        clientName: client.name,
        createdAt: nowIso,
        entries
      };
      fs.writeFileSync(filePath, JSON.stringify(savedWrapper, null, 2), 'utf8');
      const report = normalizeOcsfScan(savedWrapper, entries);
      return sendJson(res, 200, report);
    }

    // API: Eliminar escaneo guardado
    if (req.method === 'DELETE' && pathname.startsWith('/api/scans/')) {
      const scanId = decodeURIComponent(pathname.slice('/api/scans/'.length));
      if (DEMO_SCANS[scanId]) {
        return sendJson(res, 400, { error: 'Los reportes Demo integrados no se pueden eliminar.' });
      }
      const target = findScanFileById(scanId);
      if (target && fs.existsSync(target)) fs.unlinkSync(target);
      return sendJson(res, 200, { ok: true });
    }

    // API: Vista previa de comando PowerShell
    if (req.method === 'POST' && pathname === '/api/assessment/preview') {
      const cfg = JSON.parse(await readBody(req));
      return sendJson(res, 200, { command: buildPowerShellPreview(cfg) });
    }

    // API: Estado actual y Stream SSE de ejecucion en vivo
    if (req.method === 'GET' && pathname === '/api/assessment/stream') {
      res.writeHead(200, {
        'Content-Type': 'text/event-stream; charset=utf-8',
        'Cache-Control': 'no-cache',
        Connection: 'keep-alive'
      });
      res.write(`event: state\ndata: ${JSON.stringify({
        running: activeAssessment.running,
        startedAt: activeAssessment.startedAt,
        logs: activeAssessment.logs,
        deviceCode: activeAssessment.deviceCode,
        resultScanId: activeAssessment.resultScanId,
        error: activeAssessment.error
      })}\n\n`);
      sseClients.add(res);
      req.on('close', () => sseClients.delete(res));
      return;
    }

    // API: Iniciar Assessment real con PowerShell
    if (req.method === 'POST' && pathname === '/api/assessment/start') {
      if (activeAssessment.running) {
        return sendJson(res, 409, { error: 'Ya hay un assessment en ejecucion.' });
      }
      if (!fs.existsSync(MONKEY_PSD1)) {
        return sendJson(res, 400, { error: `No se encontro monkey365.psd1 en ${MONKEY_PSD1}` });
      }

      const cfg = JSON.parse(await readBody(req));
      if (!cfg.scanTitle || !String(cfg.scanTitle).trim()) {
        return sendJson(res, 400, { error: 'Debes asignar un nombre al assessment antes de iniciar.' });
      }

      const clientResolution = clientManager.ensureClient(cfg.clientName, {
        forceCreate: Boolean(cfg.forceNewClient),
        existingClientId: cfg.clientId || null,
        logoDataUri: cfg.clientLogo || null
      });
      if (clientResolution.needsConfirmation) {
        return sendJson(res, 409, {
          needsClientConfirmation: true,
          proposedName: clientResolution.proposedName,
          similarMatches: clientResolution.similarMatches
        });
      }
      const activeClient = clientResolution.client;
      cfg.clientId = activeClient.id;
      cfg.clientName = activeClient.name;
      cfg.scanTitle = String(cfg.scanTitle).trim();

      const runId = `scan_${Date.now()}`;
      const runOutputDir = path.join(TEMP_DIR, runId);
      const cfgFile = path.join(TEMP_DIR, `${runId}_config.json`);
      fs.mkdirSync(runOutputDir, { recursive: true });
      fs.writeFileSync(cfgFile, JSON.stringify(cfg, null, 2), 'utf8');

      activeAssessment.running = true;
      activeAssessment.startedAt = new Date().toISOString();
      activeAssessment.logs = [];
      activeAssessment.deviceCode = null;
      activeAssessment.resultScanId = null;
      activeAssessment.error = null;

      broadcastSse('started', { startedAt: activeAssessment.startedAt, runId });
      appendLog(`[STUDIO] Preparando entorno de ejecucion (${cfg.instance || 'Cloud'})...`);

      const runnerScript = path.join(STUDIO_ROOT, 'ps-runner.ps1');
      const ps = spawn('powershell.exe', [
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-File', runnerScript,
        '-ConfigJsonPath', cfgFile,
        '-MonkeyModulePath', MONKEY_PSD1,
        '-OutputDir', runOutputDir
      ], { windowsHide: false });

      activeAssessment.process = ps;
      const detectedJsonPaths = [];

      const handleChunk = (chunk) => {
        const text = chunk.toString('utf8');
        for (const line of text.split('\n')) {
          const trimmed = line.trim();
          if (!trimmed) continue;
          if (trimmed.startsWith('[STUDIO_RESULT_JSON]')) {
            const p = trimmed.replace('[STUDIO_RESULT_JSON]', '').trim();
            if (p && !detectedJsonPaths.includes(p)) detectedJsonPaths.push(p);
          }
          appendLog(trimmed);
        }
      };

      ps.stdout.on('data', handleChunk);
      ps.stderr.on('data', handleChunk);

      ps.on('close', (code) => {
        activeAssessment.running = false;
        activeAssessment.process = null;

        if (detectedJsonPaths.length > 0) {
          try {
            const entries = mergeOcsfFiles(detectedJsonPaths);
            const finishedAt = new Date().toISOString();
            const { id: savedId, filePath } = clientManager.buildDatedScanPath(
              SCANS_DIR,
              activeClient.name,
              cfg.scanTitle,
              finishedAt
            );
            const wrapper = {
              id: savedId,
              name: cfg.scanTitle,
              clientId: activeClient.id,
              clientName: activeClient.name,
              createdAt: finishedAt,
              provider: cfg.instance,
              entries
            };
            fs.writeFileSync(filePath, JSON.stringify(wrapper, null, 2), 'utf8');
            activeAssessment.resultScanId = savedId;
            appendLog(`[STUDIO] Reporte guardado para cliente "${activeClient.name}" (${entries.length} registros) en: ${path.relative(STUDIO_ROOT, filePath)}`);
          } catch (err) {
            activeAssessment.error = `Error al indexar el JSON generado: ${err.message}`;
            appendLog(`[ERROR] ${activeAssessment.error}`);
          }
        } else if (code !== 0) {
          activeAssessment.error = `El proceso de PowerShell finalizo con codigo ${code}.`;
        }

        broadcastSse('finished', {
          code,
          resultScanId: activeAssessment.resultScanId,
          error: activeAssessment.error
        });
      });

      return sendJson(res, 200, { ok: true, runId });
    }

    // API: Detener Assessment en curso
    if (req.method === 'POST' && pathname === '/api/assessment/stop') {
      if (activeAssessment.running && activeAssessment.process) {
        activeAssessment.process.kill();
        activeAssessment.running = false;
        activeAssessment.process = null;
        appendLog('[WARN] Ejecucion cancelada manualmente por el usuario.');
        broadcastSse('finished', { code: -1, error: 'Cancelado por el usuario.' });
      }
      return sendJson(res, 200, { ok: true });
    }

    // API: Exportar Informe Ejecutivo multipagina (Portada + Diagnostico)
    if (req.method === 'POST' && pathname === '/api/export-executive-html') {
      const body = JSON.parse(await readBody(req));
      const report = body.report || (body.scanId ? loadScanById(body.scanId) : null);
      if (!report) return sendJson(res, 400, { error: 'No se proporciono un reporte valido.' });

      const html = generateStandaloneExecutiveDocHtml(report, body.customDocHtml || '');
      const slug = slugify(`${report.clientName || ''}-${report.name || 'informe'}`, 'informe-ejecutivo');
      const fileName = `informe-ejecutivo-${slug}-${new Date().toISOString().slice(0, 10)}.html`;
      const savedExportPath = path.join(EXPORTS_DIR, fileName);
      fs.writeFileSync(savedExportPath, html, 'utf8');

      return sendJson(res, 200, { fileName, savedPath: savedExportPath, html });
    }

    // API: Exportar a HTML independiente de 1 clic
    if (req.method === 'POST' && pathname === '/api/export-html') {
      const body = JSON.parse(await readBody(req));
      const report = body.report || (body.scanId ? loadScanById(body.scanId) : null);
      if (!report) return sendJson(res, 400, { error: 'No se proporciono un reporte valido para exportar.' });

      const html = generateStandaloneHtml(report, body.polarity || 'normal');
      const slug = String(report.tenantName || report.id || 'compucad-365')
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '-')
        .replace(/^-|-$/g, '');
      const fileName = `compucad-assessment-365-${slug}-${new Date().toISOString().slice(0, 10)}.html`;
      const savedExportPath = path.join(EXPORTS_DIR, fileName);
      fs.writeFileSync(savedExportPath, html, 'utf8');

      return sendJson(res, 200, { fileName, savedPath: savedExportPath, html });
    }

    // =========================================================================
    // RUTAS DEL MODULO INDEPENDIENTE: ASSESSMENT DE IA (MICROSOFT 365 COPILOT)
    // =========================================================================
    if (req.method === 'GET' && pathname === '/api/ai/meta') {
      return sendJson(res, 200, {
        folders: aiManager.OFFICIAL_FOLDERS,
        references: aiManager.OFFICIAL_REFERENCES,
        statusLabels: aiManager.EVIDENCE_STATUS_LABELS,
        annexBPrompt: aiManager.ANNEX_B_PROMPT_TEMPLATE
      });
    }

    if (req.method === 'GET' && pathname === '/api/ai/stream') {
      res.writeHead(200, {
        'Content-Type': 'text/event-stream; charset=utf-8',
        'Cache-Control': 'no-cache',
        Connection: 'keep-alive'
      });
      res.write(`event: state\ndata: ${JSON.stringify({
        running: activeAiAssessment.running,
        startedAt: activeAiAssessment.startedAt,
        logs: activeAiAssessment.logs,
        deviceCode: activeAiAssessment.deviceCode,
        resultAssessmentId: activeAiAssessment.resultAssessmentId,
        error: activeAiAssessment.error
      })}\n\n`);
      aiSseClients.add(res);
      req.on('close', () => aiSseClients.delete(res));
      return;
    }

    if (req.method === 'GET' && pathname === '/api/ai/assessments') {
      return sendJson(res, 200, { assessments: aiManager.listAssessments() });
    }

    if (req.method === 'POST' && pathname === '/api/ai/assessments/stop') {
      if (activeAiAssessment.running && activeAiAssessment.process) {
        activeAiAssessment.process.kill();
        activeAiAssessment.running = false;
        activeAiAssessment.process = null;
        appendAiLog('[WARN] Recoleccion de Assessment de IA detenida por el usuario.');
        broadcastAiSse('finished', { code: -1, error: 'Detenido manualmente.' });
      }
      return sendJson(res, 200, { ok: true });
    }

    if (req.method === 'POST' && pathname === '/api/ai/assessments/start') {
      if (activeAiAssessment.running) {
        return sendJson(res, 409, { error: 'Ya hay una recoleccion de Assessment de IA en ejecucion.' });
      }
      const cfg = JSON.parse(await readBody(req));
      if (!cfg.name || !String(cfg.name).trim()) {
        return sendJson(res, 400, { error: 'El nombre del assessment de IA es obligatorio.' });
      }

      const clientResolution = clientManager.ensureClient(cfg.clientName, {
        forceCreate: Boolean(cfg.forceNewClient),
        existingClientId: cfg.clientId || null,
        logoDataUri: cfg.clientLogo || null
      });
      if (clientResolution.needsConfirmation) {
        return sendJson(res, 409, {
          needsClientConfirmation: true,
          proposedName: clientResolution.proposedName,
          similarMatches: clientResolution.similarMatches
        });
      }

      const activeClient = clientResolution.client;
      const { data: createdExp, expeditionDir } = aiManager.createExpedition({
        ...cfg,
        name: String(cfg.name).trim(),
        clientId: activeClient.id,
        clientName: activeClient.name,
        clientLogo: cfg.clientLogo || activeClient.logoDataUri || ''
      });

      if (cfg.connectionMode === 'documentary') {
        return sendJson(res, 200, {
          ok: true,
          mode: 'documentary',
          assessmentId: createdExp.id,
          expeditionDir: path.relative(STUDIO_ROOT, expeditionDir),
          assessment: createdExp
        });
      }

      if (!fs.existsSync(MONKEY_PSD1)) {
        return sendJson(res, 400, { error: `No se encontro el motor local en ${MONKEY_PSD1}. Usa el Modo solo documental.` });
      }

      const runId = `airun_${Date.now()}`;
      const runOutputDir = path.join(TEMP_DIR, runId);
      const cfgFile = path.join(TEMP_DIR, `${runId}_config.json`);
      fs.mkdirSync(runOutputDir, { recursive: true });
      fs.writeFileSync(cfgFile, JSON.stringify({
        ...cfg,
        clientId: activeClient.id,
        clientName: activeClient.name
      }, null, 2), 'utf8');

      activeAiAssessment.running = true;
      activeAiAssessment.startedAt = new Date().toISOString();
      activeAiAssessment.logs = [];
      activeAiAssessment.deviceCode = null;
      activeAiAssessment.resultAssessmentId = createdExp.id;
      activeAiAssessment.error = null;

      broadcastAiSse('started', { startedAt: activeAiAssessment.startedAt, assessmentId: createdExp.id });
      appendAiLog(`[AI-STUDIO] Expediente creado con estructura 00_Control..09_Informe en: ${path.relative(STUDIO_ROOT, expeditionDir)}`);

      const aiRunnerScript = path.join(STUDIO_ROOT, 'ps-ai-runner.ps1');
      const ps = spawn('powershell.exe', [
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-File', aiRunnerScript,
        '-ConfigJsonPath', cfgFile,
        '-MonkeyModulePath', MONKEY_PSD1,
        '-OutputDir', runOutputDir
      ], { windowsHide: false });

      activeAiAssessment.process = ps;
      let aiCollectedJsonPath = '';

      const handleAiChunk = (chunk) => {
        const text = chunk.toString('utf8');
        for (const line of text.split('\n')) {
          const trimmed = line.trim();
          if (!trimmed) continue;
          if (trimmed.startsWith('[AI_RESULT_JSON]')) {
            aiCollectedJsonPath = trimmed.replace('[AI_RESULT_JSON]', '').trim();
          }
          appendAiLog(trimmed);
        }
      };

      ps.stdout.on('data', handleAiChunk);
      ps.stderr.on('data', handleAiChunk);

      ps.on('close', (code) => {
        activeAiAssessment.running = false;
        activeAiAssessment.process = null;

        if (aiCollectedJsonPath && fs.existsSync(aiCollectedJsonPath)) {
          try {
            const collectedPayload = parseJsonTextSmart(readTextSmart(aiCollectedJsonPath));
            aiManager.applyCollectedPayload(createdExp.id, collectedPayload);
            appendAiLog('[AI-STUDIO] Evidencias E1..E7 y Bitacora Anexo A sincronizadas en el expediente.');
          } catch (err) {
            activeAiAssessment.error = `Error al procesar datos recolectados: ${err.message}`;
            appendAiLog(`[ERROR] ${activeAiAssessment.error}`);
          }
        } else if (code !== 0) {
          activeAiAssessment.error = `La recoleccion finalizo con codigo ${code}. El expediente permanece disponible en modo documental.`;
        }

        broadcastAiSse('finished', {
          code,
          resultAssessmentId: createdExp.id,
          error: activeAiAssessment.error
        });
      });

      return sendJson(res, 200, {
        ok: true,
        mode: 'readonly_api',
        assessmentId: createdExp.id
      });
    }

    if (pathname.startsWith('/api/ai/assessments/')) {
      const rest = pathname.slice('/api/ai/assessments/'.length);
      const parts = rest.split('/');
      const targetId = decodeURIComponent(parts[0]);
      const subAction = parts[1] || '';

      if (req.method === 'GET' && !subAction) {
        const found = aiManager.loadAssessmentById(targetId, clientManager);
        if (!found) return sendJson(res, 404, { error: 'Expediente de IA no encontrado.' });
        return sendJson(res, 200, found);
      }

      if (req.method === 'PUT' && !subAction) {
        const patch = JSON.parse(await readBody(req));
        if (patch.clientLogo) {
          const current = aiManager.loadAssessmentById(targetId, clientManager);
          if (current && !current.isDemo) {
            clientManager.setClientLogo({
              clientId: current.clientId,
              clientName: current.clientName,
              logoDataUri: patch.clientLogo
            });
          }
        }
        const updated = aiManager.updateAssessment(targetId, patch);
        if (!updated) return sendJson(res, 404, { error: 'Expediente de IA no encontrado.' });
        return sendJson(res, 200, updated);
      }

      if (req.method === 'DELETE' && !subAction) {
        aiManager.deleteAssessment(targetId);
        return sendJson(res, 200, { ok: true });
      }

      if (req.method === 'GET' && subAction === 'file' && parts[2] && parts[3]) {
        const folder = decodeURIComponent(parts[2]);
        const fileName = decodeURIComponent(parts.slice(3).join('/'));
        const fileObj = aiManager.readEvidenceFile(targetId, folder, fileName);
        if (!fileObj) return sendJson(res, 404, { error: 'Archivo de evidencia no encontrado.' });
        res.writeHead(200, {
          'Content-Type': fileObj.mimeType,
          'Content-Length': fileObj.buffer.length,
          'Cache-Control': 'no-cache'
        });
        res.end(fileObj.buffer);
        return;
      }

      if (req.method === 'POST' && subAction === 'evidence-file') {
        const body = JSON.parse(await readBody(req));
        const updated = aiManager.addEvidenceAttachment(targetId, body);
        return sendJson(res, 200, updated);
      }

      if (req.method === 'DELETE' && subAction === 'evidence-file') {
        const body = JSON.parse(await readBody(req));
        const updated = aiManager.removeEvidenceAttachment(targetId, body);
        return sendJson(res, 200, updated);
      }

      if (req.method === 'POST' && subAction === 'export-html') {
        const body = JSON.parse(await readBody(req) || '{}');
        const rawAiData = body.assessment || aiManager.loadAssessmentById(targetId, clientManager);
        if (!rawAiData) return sendJson(res, 404, { error: 'Expediente de IA no encontrado.' });
        const aiData = aiManager.enrichWithEmbeddedImages(targetId, rawAiData);

        const html = generateStandaloneAiReportHtml(aiData, body.customDocHtml || '');
        aiManager.saveFinalReportToExpedition(targetId, html);

        const slug = slugify(`${aiData.clientName || ''}-${aiData.name || 'copilot'}`, 'informe-ia-copilot');
        const fileName = `informe-ia-copilot-${slug}-${new Date().toISOString().slice(0, 10)}.html`;
        const savedExportPath = path.join(EXPORTS_DIR, fileName);
        fs.writeFileSync(savedExportPath, html, 'utf8');
        return sendJson(res, 200, { fileName, savedPath: savedExportPath, html });
      }

      if (req.method === 'GET' && subAction === 'export-zip') {
        const rawAiData = aiManager.loadAssessmentById(targetId, clientManager);
        if (!rawAiData) return sendJson(res, 404, { error: 'Expediente de IA no encontrado.' });
        const aiData = aiManager.enrichWithEmbeddedImages(targetId, rawAiData);

        const html = generateStandaloneAiReportHtml(aiData, '');
        const { buffer, fileName } = aiManager.buildExpeditionZip(targetId, html);
        res.writeHead(200, {
          'Content-Type': 'application/zip',
          'Content-Disposition': `attachment; filename="${fileName}"`,
          'Content-Length': buffer.length
        });
        res.end(buffer);
        return;
      }
    }

    // Archivos estaticos en /public
    let relPath = pathname === '/' ? '/index.html' : pathname;
    const safePath = path.normalize(relPath).replace(/^(\.\.[/\\])+/, '');
    const filePath = path.join(PUBLIC_DIR, safePath);

    if (filePath.startsWith(PUBLIC_DIR) && fs.existsSync(filePath) && fs.statSync(filePath).isFile()) {
      const ext = path.extname(filePath).toLowerCase();
      res.writeHead(200, { 'Content-Type': MIME_TYPES[ext] || 'application/octet-stream' });
      fs.createReadStream(filePath).pipe(res);
      return;
    }

    sendJson(res, 404, { error: 'Ruta no encontrada.' });
  } catch (err) {
    sendJson(res, 500, { error: err.message || 'Error interno del servidor.' });
  }
});

if (require.main === module) {
  server.on('error', (err) => {
    if (err && err.code === 'EADDRINUSE') {
      console.log(`\n=============================================================`);
      console.log(`  Compucad Assessment 365 YA ESTA ACTIVO en:`);
      console.log(`  http://localhost:${PORT}`);
      console.log(`=============================================================\n`);
      process.exit(0);
    }
    throw err;
  });

  server.listen(PORT, '127.0.0.1', () => {
    console.log(`\n=============================================================`);
    console.log(`  Compucad Assessment 365 activo en: http://localhost:${PORT}`);
    console.log(`  Motor conectado en: ${MONKEY_SRC_DIR}`);
    console.log(`=============================================================\n`);
  });
}

module.exports = {
  buildCatalog,
  listSavedScans,
  loadScanById,
  mergeOcsfFiles,
  buildPowerShellPreview,
  generateStandaloneHtml,
  generateStandaloneExecutiveDocHtml,
  generateStandaloneAiReportHtml,
  aiManager
};

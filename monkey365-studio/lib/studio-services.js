const fs = require('fs');
const path = require('path');
const https = require('https');
const crypto = require('crypto');

function ensureDir(dir) {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
}

function slugify(str, fallback = 'item') {
  const clean = String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '');
  return clean || fallback;
}

function normalizeTextKey(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

// Equivalencia fonetica comun en español (ej. Compucad <-> Compucat, s/z/c, b/v)
function phoneticSpanishKey(str) {
  return normalizeTextKey(str)
    .replace(/v/g, 'b')
    .replace(/z/g, 's')
    .replace(/c([ei])/g, 's$1')
    .replace(/[cq]/g, 'k')
    .replace(/d\b/g, 't')
    .replace(/ll/g, 'y')
    .replace(/(.)\1+/g, '$1');
}

function levenshtein(a, b) {
  const m = a.length;
  const n = b.length;
  if (m === 0) return n;
  if (n === 0) return m;
  const dp = Array.from({ length: m + 1 }, () => new Array(n + 1).fill(0));
  for (let i = 0; i <= m; i++) dp[i][0] = i;
  for (let j = 0; j <= n; j++) dp[0][j] = j;

  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(
        dp[i - 1][j] + 1,
        dp[i][j - 1] + 1,
        dp[i - 1][j - 1] + cost
      );
    }
  }
  return dp[m][n];
}

// ---------------------------------------------------------------------------
// Registro de Clientes + Detector de Coincidencias Similares
// ---------------------------------------------------------------------------
function createClientManager(dataDir) {
  ensureDir(dataDir);
  const clientsFile = path.join(dataDir, 'clients.json');

  function loadClients() {
    if (!fs.existsSync(clientsFile)) return [];
    try {
      const data = JSON.parse(fs.readFileSync(clientsFile, 'utf8'));
      return Array.isArray(data) ? data : [];
    } catch {
      return [];
    }
  }

  function saveClients(list) {
    fs.writeFileSync(clientsFile, JSON.stringify(list, null, 2), 'utf8');
  }

  function checkClientMatches(candidateName, existingClients = null) {
    const clients = existingClients || loadClients();
    const normCandidate = normalizeTextKey(candidateName);
    const phonCandidate = phoneticSpanishKey(candidateName);
    if (!normCandidate) return { exactMatch: null, similarMatches: [] };

    let exactMatch = null;
    const similarMatches = [];

    for (const c of clients) {
      const normExisting = normalizeTextKey(c.name);
      const phonExisting = phoneticSpanishKey(c.name);

      if (normExisting === normCandidate) {
        exactMatch = c;
        continue;
      }

      const maxLen = Math.max(normCandidate.length, normExisting.length);
      const dist = levenshtein(normCandidate, normExisting);
      const similarity = maxLen > 0 ? 1 - dist / maxLen : 0;
      const isPhoneticEqual = phonCandidate.length >= 4 && phonCandidate === phonExisting;
      const isContained =
        normCandidate.length >= 4 &&
        normExisting.length >= 4 &&
        (normCandidate.includes(normExisting) || normExisting.includes(normCandidate));

      if (
        isPhoneticEqual ||
        similarity >= 0.72 ||
        (maxLen >= 5 && dist <= 2) ||
        isContained
      ) {
        similarMatches.push({
          client: c,
          distance: dist,
          similarity: Math.round(similarity * 100)
        });
      }
    }

    similarMatches.sort((a, b) => b.similarity - a.similarity || a.distance - b.distance);
    return { exactMatch, similarMatches };
  }

  function ensureClient(name, { forceCreate = false, existingClientId = null, logoDataUri = null } = {}) {
    const clients = loadClients();

    if (existingClientId) {
      const found = clients.find((c) => c.id === existingClientId);
      if (found) {
        if (logoDataUri) {
          found.logoDataUri = logoDataUri;
          saveClients(clients);
        }
        return { client: found, created: false };
      }
    }

    const trimmed = String(name || '').trim();
    if (!trimmed) throw new Error('El nombre del cliente es obligatorio.');

    const { exactMatch, similarMatches } = checkClientMatches(trimmed, clients);
    if (exactMatch) {
      if (logoDataUri) {
        exactMatch.logoDataUri = logoDataUri;
        saveClients(clients);
      }
      return { client: exactMatch, created: false };
    }

    if (!forceCreate && similarMatches.length > 0) {
      return {
        needsConfirmation: true,
        proposedName: trimmed,
        similarMatches: similarMatches.map((m) => ({
          id: m.client.id,
          name: m.client.name,
          similarity: m.similarity
        }))
      };
    }

    let baseSlug = slugify(trimmed, 'cliente');
    let uniqueSlug = baseSlug;
    let counter = 2;
    while (clients.some((c) => c.slug === uniqueSlug)) {
      uniqueSlug = `${baseSlug}-${counter++}`;
    }

    const newClient = {
      id: `cli_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      name: trimmed,
      slug: uniqueSlug,
      logoDataUri: logoDataUri || '',
      createdAt: new Date().toISOString()
    };
    clients.push(newClient);
    clients.sort((a, b) => a.name.localeCompare(b.name, 'es'));
    saveClients(clients);
    return { client: newClient, created: true };
  }

  function setClientLogo({ clientId, clientName, logoDataUri }) {
    const clients = loadClients();
    let target = clientId ? clients.find((c) => c.id === clientId) : null;
    if (!target && clientName) {
      const norm = normalizeTextKey(clientName);
      target = clients.find((c) => normalizeTextKey(c.name) === norm);
    }
    if (target) {
      target.logoDataUri = logoDataUri || '';
      saveClients(clients);
      return target;
    }
    if (clientName) {
      const res = ensureClient(clientName, { forceCreate: true, logoDataUri });
      return res.client;
    }
    return null;
  }

  function getClientLogo(clientId, clientName) {
    const clients = loadClients();
    let target = clientId ? clients.find((c) => c.id === clientId) : null;
    if (!target && clientName) {
      const norm = normalizeTextKey(clientName);
      target = clients.find((c) => normalizeTextKey(c.name) === norm);
    }
    return target?.logoDataUri || '';
  }

  function buildDatedScanPath(scansRootDir, clientName, scanTitle, dateIso) {
    const dt = dateIso ? new Date(dateIso) : new Date();
    const pad = (n) => String(n).padStart(2, '0');
    const stamp = `${dt.getFullYear()}-${pad(dt.getMonth() + 1)}-${pad(dt.getDate())}_${pad(dt.getHours())}-${pad(dt.getMinutes())}-${pad(dt.getSeconds())}`;
    const clientSlug = slugify(clientName, 'general');
    const titleSlug = slugify(scanTitle, 'assessment').slice(0, 48);
    const clientFolder = path.join(scansRootDir, clientSlug);
    ensureDir(clientFolder);

    const id = `${clientSlug}__${stamp}_${titleSlug}`;
    const filePath = path.join(clientFolder, `${stamp}_${titleSlug}.json`);
    return { id, filePath, clientSlug };
  }

  return {
    loadClients,
    checkClientMatches,
    ensureClient,
    setClientLogo,
    getClientLogo,
    buildDatedScanPath
  };
}

// ---------------------------------------------------------------------------
// Motor de Traduccion Opcional EN -> ES con Cache Persistente y Fallback Offline
// ---------------------------------------------------------------------------
const OFFLINE_REPLACEMENTS = [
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
  [/\bare configured\b/gi, 'estén configurados'],
  [/\bis restricted\b/gi, 'esté restringido'],
  [/\bare restricted\b/gi, 'estén restringidos'],
  [/\bis not allowed\b/gi, 'no esté permitido'],
  [/\bdo not allow\b/gi, 'no permitan'],
  [/\bdoes not allow\b/gi, 'no permita'],
  [/\bcannot\b/gi, 'no puedan'],
  [/\bmultifactor authentication\b/gi, 'la autenticación multifactor (MFA)'],
  [/\bmulti-factor authentication\b/gi, 'la autenticación multifactor (MFA)'],
  [/\bGlobal Administrators\b/gi, 'Administradores Globales'],
  [/\bGlobal Administrator\b/gi, 'Administrador Global'],
  [/\bConditional Access policy\b/gi, 'la directiva de Acceso Condicional'],
  [/\bConditional Access policies\b/gi, 'las directivas de Acceso Condicional'],
  [/\bLegacy Authentication\b/gi, 'autenticación heredada (Legacy)'],
  [/\bexternal forwarding\b/gi, 'reenvío externo'],
  [/\bexternal sharing\b/gi, 'uso compartido externo'],
  [/\banonymous users\b/gi, 'usuarios anónimos'],
  [/\banonymous access\b/gi, 'acceso anónimo'],
  [/\bStorage Accounts\b/gi, 'Cuentas de Almacenamiento'],
  [/\bStorage Account\b/gi, 'Cuenta de Almacenamiento'],
  [/\bVirtual Machines\b/gi, 'Máquinas Virtuales'],
  [/\bNetwork Security Groups\b/gi, 'Grupos de Seguridad de Red (NSG)'],
  [/\bSign in to\b/gi, 'Inicie sesión en'],
  [/\bNavigate to\b/gi, 'Navegue a'],
  [/\bBrowse to\b/gi, 'Diríjase a'],
  [/\bSelect\b/gi, 'Seleccione'],
  [/\bClick\b/gi, 'Haga clic en'],
  [/\bSave\b/gi, 'Guardar'],
  [/\busers\b/gi, 'usuarios'],
  [/\bpolicies\b/gi, 'directivas'],
  [/\bpolicy\b/gi, 'directiva'],
  [/\bsettings\b/gi, 'configuraciones']
];

function fallbackTranslateEnToEs(text) {
  if (!text) return '';
  let out = String(text);
  for (const [regex, replacement] of OFFLINE_REPLACEMENTS) {
    out = out.replace(regex, replacement);
  }
  return out;
}

function googleTranslateFree(text) {
  return new Promise((resolve) => {
    const trimmed = String(text || '').trim();
    if (!trimmed) return resolve('');

    const q = encodeURIComponent(trimmed);
    const url = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=en&tl=es&dt=t&q=${q}`;

    const req = https.get(url, { timeout: 4500 }, (res) => {
      if (res.statusCode !== 200) {
        res.resume();
        return resolve(fallbackTranslateEnToEs(trimmed));
      }
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => {
        try {
          const raw = Buffer.concat(chunks).toString('utf8');
          const parsed = JSON.parse(raw);
          if (Array.isArray(parsed) && Array.isArray(parsed[0])) {
            const joined = parsed[0].map((seg) => (Array.isArray(seg) ? seg[0] : '')).join('');
            return resolve(joined || fallbackTranslateEnToEs(trimmed));
          }
          resolve(fallbackTranslateEnToEs(trimmed));
        } catch {
          resolve(fallbackTranslateEnToEs(trimmed));
        }
      });
    });

    req.on('timeout', () => {
      req.destroy();
      resolve(fallbackTranslateEnToEs(trimmed));
    });
    req.on('error', () => {
      resolve(fallbackTranslateEnToEs(trimmed));
    });
  });
}

function createTranslationManager(dataDir) {
  ensureDir(dataDir);
  const cacheFile = path.join(dataDir, 'translations-cache.json');
  let cache = {};
  if (fs.existsSync(cacheFile)) {
    try {
      cache = JSON.parse(fs.readFileSync(cacheFile, 'utf8')) || {};
    } catch {
      cache = {};
    }
  }

  function hashText(text) {
    return crypto.createHash('sha1').update(String(text || '').trim()).digest('hex');
  }

  function getCached(text) {
    const t = String(text || '').trim();
    if (!t) return '';
    return cache[hashText(t)] || null;
  }

  function attachCachedTranslations(findings) {
    for (const f of findings) {
      const tTitle = getCached(f.title);
      const tDesc = getCached(f.description);
      const tRat = getCached(f.rationale);
      const tRem = getCached(f.remediation);
      if (tTitle || tDesc || tRat || tRem) {
        f.es = {
          title: tTitle || fallbackTranslateEnToEs(f.title),
          description: tDesc || fallbackTranslateEnToEs(f.description),
          rationale: tRat ? tRat : f.rationale ? fallbackTranslateEnToEs(f.rationale) : '',
          remediation: tRem || fallbackTranslateEnToEs(f.remediation)
        };
      }
    }
    return findings;
  }

  async function translateTextCached(text) {
    const t = String(text || '').trim();
    if (!t) return '';
    const key = hashText(t);
    if (cache[key]) return cache[key];
    const translated = await googleTranslateFree(t);
    cache[key] = translated;
    return translated;
  }

  async function translateFindingsBatch(findings) {
    const results = {};
    const concurrency = 6;
    let idx = 0;

    async function worker() {
      while (idx < findings.length) {
        const current = findings[idx++];
        const [title, description, rationale, remediation] = await Promise.all([
          translateTextCached(current.title || ''),
          translateTextCached(current.description || ''),
          translateTextCached(current.rationale || ''),
          translateTextCached(current.remediation || '')
        ]);
        results[current.id] = { title, description, rationale, remediation };
      }
    }

    const workers = Array.from({ length: Math.min(concurrency, findings.length) }, () => worker());
    await Promise.all(workers);

    try {
      fs.writeFileSync(cacheFile, JSON.stringify(cache, null, 2), 'utf8');
    } catch {
      // Ignorar errores de escritura en disco
    }
    return results;
  }

  return {
    attachCachedTranslations,
    translateFindingsBatch
  };
}

module.exports = {
  slugify,
  createClientManager,
  createTranslationManager
};

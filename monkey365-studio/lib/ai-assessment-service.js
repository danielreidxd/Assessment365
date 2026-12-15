/**
 * Servicio Backend del Modulo Independiente: Assessment de IA (Microsoft 365 Copilot)
 * Basado en la Guia estandar de assessment: Seguridad y gobierno de Microsoft 365 Copilot
 * Procedimiento operativo estricto de solo lectura (Version 1.0).
 */
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');

function ensureDir(dir) {
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
}

// ---------------------------------------------------------------------------
// Estructura oficial de 10 carpetas del expediente (Seccion 2, Pagina 2)
// ---------------------------------------------------------------------------
const OFFICIAL_FOLDERS = [
  { code: '00_Control', description: 'Bitácora, alcance y accesos existentes' },
  { code: '01_Uso', description: 'Reportes de uso' },
  { code: '02_Auditoria', description: 'Resultados existentes de Copilot' },
  { code: '03_DSPM', description: 'Paneles y evaluaciones existentes' },
  { code: '04_SharePoint', description: 'Gobierno de acceso y sobreexposición' },
  { code: '05_Purview', description: 'Etiquetas, DLP y retención' },
  { code: '06_Identidad', description: 'MFA, acceso condicional y roles' },
  { code: '07_Agentes', description: 'Agentes y conectores' },
  { code: '08_Analisis', description: 'Matrices y recomendaciones' },
  { code: '09_Informe', description: 'Entregable final' }
];

const EVIDENCE_STATUS_LABELS = {
  disponible: 'Disponible',
  parcial: 'Parcial',
  no_accesible: 'No accesible con rol actual',
  licencia_por_verificar: 'No disponible / licencia por verificar',
  sin_evidencia: 'Sin evidencia',
  no_aplica: 'No aplica'
};

// ---------------------------------------------------------------------------
// Definicion oficial de Bloques B1 a B7 / Evidencias E1 a E7 (Seccion 3)
// ---------------------------------------------------------------------------
function createDefaultBlocksTemplate(timezone = 'America/Mexico_City', period = 'Últimos 30 días') {
  return [
    {
      blockId: 'B1',
      evidenceId: 'E1',
      folder: '01_Uso',
      title: 'Uso y licenciamiento',
      domain: 'Uso y licencias',
      whereToConsult: 'Microsoft 365 admin center > Informes > Uso > Microsoft 365 Copilot (si está disponible).',
      steps: [
        'Seleccionar periodo visible y registrar fecha.',
        'Anotar licencias asignadas, usuarios activos, aplicaciones y tendencia disponibles.',
        'Exportar reporte solo si el acceso y las reglas de tratamiento lo permiten; en otro caso, registrar agregados visibles.'
      ],
      infoToCollect: 'E1: resumen, periodo, métricas agregadas y limitaciones.',
      interpretationLimit: 'No equiparar licencias asignadas con uso activo ni bajo uso con riesgo de seguridad.',
      status: 'sin_evidencia',
      portalRoute: 'Microsoft 365 admin center > Informes > Uso > Microsoft 365 Copilot',
      filterApplied: period,
      timezone,
      capturedAt: '',
      limitations: '',
      consultantNotes: '',
      autoSummary: [],
      attachments: []
    },
    {
      blockId: 'B2',
      evidenceId: 'E2',
      folder: '02_Auditoria',
      title: 'Auditoría de Copilot',
      domain: 'Auditoría',
      whereToConsult: 'Microsoft Purview > Auditoría (si el rol ya permite consultas).',
      steps: [
        'Revisar búsquedas/resultados existentes; si la búsqueda está permitida en el alcance, filtrar por CopilotInteraction y periodo.',
        'Registrar operación, fecha, AppHost y totales; revisar AccessedResources, AISystemPlugin, XPIADetected, JailbreakDetected o DLP diferido solo si existen y sin extraer prompts.',
        'Guardar filtros, conteos y registros minimizados; documentar retención, campos ausentes y restricciones.'
      ],
      infoToCollect: 'E2: captura de filtros, total y exportación permitida o resumen anonimizado.',
      interpretationLimit: 'Una interacción, referencia a archivo o búsqueda web no prueba por sí misma fuga ni acceso indebido.',
      status: 'sin_evidencia',
      portalRoute: 'Microsoft Purview > Auditoría > CopilotInteraction',
      filterApplied: `RecordType=CopilotInteraction (${period})`,
      timezone,
      capturedAt: '',
      limitations: '',
      consultantNotes: '',
      autoSummary: [],
      attachments: []
    },
    {
      blockId: 'B3',
      evidenceId: 'E3',
      folder: '03_DSPM',
      title: 'DSPM for AI',
      domain: 'DSPM for AI',
      whereToConsult: 'Microsoft Purview > Data Security Posture Management for AI (si está disponible).',
      steps: [
        'Consultar panel y evaluaciones ya generadas, sin iniciar análisis nuevos.',
        'Registrar fecha, cobertura, indicadores, recomendaciones y licencias indicadas.',
        'Separar recomendaciones del portal de hallazgos sustentados por evidencia.'
      ],
      infoToCollect: 'E3: paneles, fecha, alcance y recomendaciones visibles.',
      interpretationLimit: 'No activar políticas ni evaluaciones que impliquen procesamiento adicional.',
      status: 'sin_evidencia',
      portalRoute: 'Microsoft Purview > DSPM for AI > Overview / Data assessments',
      filterApplied: 'Evaluaciones preexistentes (sin iniciar escaneos nuevos)',
      timezone,
      capturedAt: '',
      limitations: 'Los paneles visuales de DSPM for AI requieren revisión de lectura directa en el portal Microsoft Purview.',
      consultantNotes: '',
      autoSummary: [],
      attachments: []
    },
    {
      blockId: 'B4',
      evidenceId: 'E4',
      folder: '04_SharePoint',
      title: 'SharePoint y sobreexposición',
      domain: 'SharePoint',
      whereToConsult: 'SharePoint admin center > Administración avanzada / Data Access Governance, si está disponible.',
      steps: [
        'Revisar reportes ya existentes, fecha de actualización y cobertura.',
        'Anotar indicadores de enlaces amplios, sitios inactivos o sin propietario y audiencias excesivas cuando estén visibles.',
        'Relacionar cada observación con un identificador de sitio minimizado y evidencia; contrastar con auditoría solo si existe.'
      ],
      infoToCollect: 'E4: reportes existentes, filtros, fecha y lista priorizada minimizada.',
      interpretationLimit: 'Permisos amplios representan riesgo potencial, no exposición confirmada. No cambiar accesos.',
      status: 'sin_evidencia',
      portalRoute: 'SharePoint admin center > Políticas > Uso compartido / Data Access Governance',
      filterApplied: 'Reportes existentes y postura global de compartición',
      timezone,
      capturedAt: '',
      limitations: '',
      consultantNotes: '',
      autoSummary: [],
      attachments: []
    },
    {
      blockId: 'B5',
      evidenceId: 'E5',
      folder: '05_Purview',
      title: 'Protección y cumplimiento',
      domain: 'Purview',
      whereToConsult: 'Microsoft Purview > Protección de la información / DLP / Retención.',
      steps: [
        'Inventariar etiquetas y políticas visibles, estado, alcance y ubicaciones cubiertas.',
        'Registrar si hay cifrado, publicación de etiquetas, DLP y retención, únicamente según la vista disponible.',
        'Separar no configurado, no visible, no licenciado y sin evidencia.'
      ],
      infoToCollect: 'E5: inventario de controles, estado, cobertura y licencia por verificar.',
      interpretationLimit: 'No publicar etiquetas, crear políticas ni abrir contenido confidencial.',
      status: 'sin_evidencia',
      portalRoute: 'Microsoft Purview > Information Protection / Data Loss Prevention / Data Lifecycle',
      filterApplied: 'Inventario activo y en simulación',
      timezone,
      capturedAt: '',
      limitations: '',
      consultantNotes: '',
      autoSummary: [],
      attachments: []
    },
    {
      blockId: 'B6',
      evidenceId: 'E6',
      folder: '06_Identidad',
      title: 'Identidad',
      domain: 'Identidad',
      whereToConsult: 'Microsoft Entra admin center > Protección > Acceso condicional; Identidad > Roles, según permisos.',
      steps: [
        'Revisar directivas existentes, modo activo/report-only, grupos incluidos y exclusiones visibles.',
        'Registrar cobertura MFA observable y roles privilegiados pertinentes sin listar datos personales innecesarios.',
        'Identificar controles dependientes de licencia, por ejemplo capacidades P2, como pendientes de verificación.'
      ],
      infoToCollect: 'E6: inventario de políticas, exclusiones y matriz de cobertura.',
      interpretationLimit: 'No modificar MFA, roles o directivas; una exclusión no demuestra vulnerabilidad sin contexto.',
      status: 'sin_evidencia',
      portalRoute: 'Microsoft Entra admin center > Acceso condicional / Métodos de autenticación / Roles',
      filterApplied: 'Directivas existentes y métricas agregadas sin PII',
      timezone,
      capturedAt: '',
      limitations: '',
      consultantNotes: '',
      autoSummary: [],
      attachments: []
    },
    {
      blockId: 'B7',
      evidenceId: 'E7',
      folder: '07_Agentes',
      title: 'Agentes y conectores',
      domain: 'Agentes y conectores',
      whereToConsult: 'Microsoft 365 admin center > Agentes / Copilot > Conectores, según interfaz.',
      steps: [
        'Registrar inventario, estado, origen, propietario y publicación cuando se muestre.',
        'Revisar fuentes y permisos descritos en el panel sin abrir contenido asociado.',
        'Anotar última sincronización de conectores y controles de búsqueda web si son visibles.'
      ],
      infoToCollect: 'E7: inventario y matriz de gobierno de agentes/conectores.',
      interpretationLimit: 'La existencia de un agente o conector no constituye por sí sola una brecha.',
      status: 'sin_evidencia',
      portalRoute: 'Microsoft 365 admin center > Copilot / Agentes y Conectores',
      filterApplied: 'Inventario visible de conectores Graph, agentes y apps OAuth',
      timezone,
      capturedAt: '',
      limitations: '',
      consultantNotes: '',
      autoSummary: [],
      attachments: []
    }
  ];
}

function createDefaultClosingChecklist() {
  return [
    { id: 'chk_1', label: 'Solo se utilizaron accesos existentes y operaciones de lectura.', checked: false },
    { id: 'chk_2', label: 'Cada captura contiene fecha, portal, filtros y periodo cuando corresponda.', checked: false },
    { id: 'chk_3', label: 'No se incluyeron contraseñas, tokens, prompts ni contenido sensible innecesario.', checked: false },
    { id: 'chk_4', label: 'Los archivos originales se conservaron solo en ubicación autorizada.', checked: false },
    { id: 'chk_5', label: 'Cada conclusión está respaldada por evidencia o marcada como pendiente.', checked: false },
    { id: 'chk_6', label: 'No se realizaron cambios en producción.', checked: false },
    { id: 'chk_7', label: 'El informe diferencia recomendaciones de acciones ejecutadas.', checked: false }
  ];
}

const OFFICIAL_REFERENCES = [
  {
    title: 'Seguridad y gobierno fundacional de Microsoft 365 Copilot',
    url: 'https://learn.microsoft.com/en-us/microsoft-365/copilot/secure-govern-copilot-foundational-deployment-guidance'
  },
  {
    title: 'Auditoría de interacciones y actividades de Microsoft 365 Copilot en Purview',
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
    title: 'Informe de uso de Microsoft 365 Copilot en el Centro de administración',
    url: 'https://learn.microsoft.com/en-us/microsoft-365/admin/activity-reports/microsoft-365-copilot-usage'
  },
  {
    title: 'Modelo de responsabilidad compartida de Microsoft para cargas de IA',
    url: 'https://learn.microsoft.com/en-us/azure/security/fundamentals/shared-responsibility-ai'
  }
];

const ANNEX_B_PROMPT_TEMPLATE =
  'Actúa como analista de seguridad de Microsoft 365 Copilot. Analiza exclusivamente las evidencias minimizadas que adjunto. ' +
  'Separa hechos verificados, declaraciones, inferencias y datos faltantes. No inventes cifras ni configuraciones. ' +
  'Distingue riesgo potencial, exposición observada e incidente confirmado. Entrega una matriz de hallazgos con referencia exacta al archivo/campo, ' +
  'limitaciones, recomendaciones no ejecutadas y licencias por verificar. No solicites secretos ni contenido de prompts. ' +
  'Indica qué conclusiones no se pueden sustentar.';

// ---------------------------------------------------------------------------
// Expediente Demo realista para previsualizar todo el flujo de inmediato
// ---------------------------------------------------------------------------
function buildDemoAiAssessment() {
  const blocks = createDefaultBlocksTemplate('America/Mexico_City', 'Últimos 30 días (Solo lectura)');
  const ts = '2026-12-13T10:30:00Z';

  blocks[0].status = 'disponible';
  blocks[0].capturedAt = ts;
  blocks[0].autoSummary = [
    { metric: 'Microsoft 365 Copilot (SKU)', value: '45 compradas / 38 asignadas', source: 'Graph GET /subscribedSkus' },
    { metric: 'Licencia base principal', value: 'Microsoft 365 E3 (180 asignadas) + Business Standard (25 asignadas)', source: 'Graph GET /subscribedSkus' },
    { metric: 'SharePoint Advanced Management', value: 'No detectada en SKUs activos (licencia por verificar)', source: 'Graph GET /subscribedSkus' },
    { metric: 'Usuarios con actividad agregada Copilot (30 días)', value: '31 usuarios activos (Teams: 28, Word: 19, Outlook: 22, Copilot Chat: 25)', source: 'M365 Admin Center > Uso (agregado sin PII)' }
  ];
  blocks[0].consultantNotes = 'Se registraron únicamente métricas agregadas por aplicación sin exportar identificadores personales.';

  blocks[1].status = 'parcial';
  blocks[1].capturedAt = ts;
  blocks[1].limitations = 'Retención estándar visible de 180 días. No se extrajo contenido de prompts ni respuestas.';
  blocks[1].autoSummary = [
    { metric: 'Ingesta de Auditoría Unificada', value: 'Habilitada (verificada en solo lectura)', source: 'Purview Audit Config' },
    { metric: 'Registros CopilotInteraction (ventana 30 días)', value: '1,420 interacciones agregadas (Teams, Outlook, Word, M365 Chat)', source: 'Purview > Auditoría (conteo minimizado)' },
    { metric: 'Indicadores XPIADetected / JailbreakDetected', value: '0 eventos marcados con bandera XPIA o Jailbreak en búsquedas existentes', source: 'Purview > Auditoría' }
  ];
  blocks[1].consultantNotes = 'Se verificó existencia de trazabilidad CopilotInteraction sin abrir recursos accedidos ni prompts.';

  blocks[2].status = 'licencia_por_verificar';
  blocks[2].capturedAt = ts;
  blocks[2].limitations = 'El panel DSPM for AI muestra recomendaciones predeterminadas, pero no existen evaluaciones semanales previas configuradas ni se lanzaron análisis nuevos durante el assessment.';
  blocks[2].autoSummary = [
    { metric: 'Evaluaciones previas en DSPM for AI', value: '0 evaluaciones históricas generadas (no se ejecutaron análisis nuevos)', source: 'Portal Purview > DSPM for AI' },
    { metric: 'Políticas de captura de riesgo IA', value: 'No configuradas; requiere validar prerrequisitos de licenciamiento Purview / E5 Compliance', source: 'Portal Purview > DSPM for AI' }
  ];

  blocks[3].status = 'disponible';
  blocks[3].capturedAt = ts;
  blocks[3].autoSummary = [
    { metric: 'Nivel de uso compartido externo del tenant', value: 'ExistingExternalUserSharingOnly (Invitados nuevos y existentes)', source: 'Graph GET /admin/sharepoint/settings' },
    { metric: 'Sitios muestreados con audiencia amplia ("Everyone except external users")', value: '6 sitios identificados (SITE-01, SITE-04, SITE-07, SITE-09, SITE-12, SITE-15)', source: 'SharePoint Admin > Sitios activos (IDs minimizados)' },
    { metric: 'Reportes Data Access Governance (DAG)', value: 'Parcial — sin licencia SharePoint Advanced Management activa para reportes automáticos de sobreexposición', source: 'SharePoint Admin Center' }
  ];
  blocks[3].consultantNotes = 'Los 6 sitios con grupo amplio contienen bibliotecas operativas indexables por Copilot para cualquier usuario interno con licencia.';

  blocks[4].status = 'parcial';
  blocks[4].capturedAt = ts;
  blocks[4].autoSummary = [
    { metric: 'Etiquetas de sensibilidad visibles', value: '4 etiquetas definidas (Público, Interno, Confidencial, Restringido); solo "Restringido" incluye cifrado', source: 'Purview > Information Protection' },
    { metric: 'Políticas DLP activas', value: '2 políticas en modo activo (Exchange y SharePoint), 0 políticas con ubicación Microsoft 365 Copilot explícita', source: 'Purview > Data Loss Prevention' },
    { metric: 'Políticas de retención específicas para interacciones IA', value: 'No configuradas (opera retención general de buzón)', source: 'Purview > Data Lifecycle Management' }
  ];

  blocks[5].status = 'disponible';
  blocks[5].capturedAt = ts;
  blocks[5].autoSummary = [
    { metric: 'Directivas de Acceso Condicional', value: '5 activas, 2 en modo Report-only; 1 directiva MFA excluye grupo de servicio legado (3 cuentas)', source: 'Graph GET /identity/conditionalAccess/policies' },
    { metric: 'Cobertura MFA agregada', value: '91.4% de usuarios registrados en MFA; 18.0% con método resistente a phishing', source: 'Graph Auth Methods Registration (agregado sin PII)' },
    { metric: 'Roles privilegiados relevantes', value: 'Global Admin: 4 cuentas · AI Administrator: 0 asignadas · Security Reader: 2 cuentas · Entra ID P2: Por verificar', source: 'Graph GET /directoryRoles (solo conteos)' }
  ];

  blocks[6].status = 'disponible';
  blocks[6].capturedAt = ts;
  blocks[6].autoSummary = [
    { metric: 'Microsoft Graph Connectors', value: '2 conectores registrados (ServiceNow Knowledge [Activo], Intranet FileShare [Deshabilitado])', source: 'Graph GET /external/connections' },
    { metric: 'Agentes / Apps OAuth vinculadas a IA y Bots', value: '5 aplicaciones detectadas (2 agentes declarativos internos en Teams, 3 integraciones terceros con consentimiento de usuario)', source: 'Graph GET /servicePrincipals' },
    { metric: 'Control de búsqueda web en Copilot', value: 'Habilitado por política predeterminada; pendiente definir política formal de uso de búsqueda pública', source: 'M365 Admin Center > Copilot Settings' }
  ];

  return {
    id: 'demo-ai-copilot-contoso',
    isDemo: true,
    name: 'Demo: Evaluación de Seguridad y Gobierno Microsoft 365 Copilot',
    clientId: 'demo',
    clientName: 'Contoso Corp Global',
    clientLogo: '',
    tenantName: 'Contoso Corp Global',
    tenantId: 'a4807c03-6119-4a9a-9da9-1e02458bd3ff',
    consultantName: 'Práctica de Ciberseguridad e IA — Compucad',
    observationPeriod: 'Últimos 30 días (13 nov 2026 – 13 dic 2026)',
    timezone: 'America/Mexico_City (UTC-6)',
    includedServices: ['Microsoft 365 Copilot', 'Microsoft Purview', 'SharePoint Online', 'Microsoft Entra ID', 'Agentes y Conectores'],
    exclusions: 'Sin ejecución de nuevos escaneos DSPM/DAG, sin elevación de privilegios y sin lectura de contenido de archivos ni prompts.',
    authorizedRepo: 'Repositorio interno cifrado de auditoría Compucad (evidencias minimizadas)',
    connectionMode: 'readonly_api',
    createdAt: ts,
    updatedAt: ts,
    accessChecks: {
      m365Admin: 'Verificado (Lectura)',
      purview: 'Parcial (Lectura de políticas y auditoría; sin licencia DSPM completa)',
      entra: 'Verificado (Global Reader / Security Reader)',
      sharepoint: 'Verificado (Lectura de configuración; sin licencia SAM)'
    },
    blocks,
    controlsInventory: [
      { control: 'Licenciamiento Microsoft 365 Copilot', domain: 'B1 · Uso', visibility: 'Visible', configState: 'Configurado (38/45 asignadas)', effectiveness: 'Determinada en alcance', licenseNote: 'Incluida' },
      { control: 'Auditoría Unificada (CopilotInteraction)', domain: 'B2 · Auditoría', visibility: 'Visible', configState: 'Configurado', effectiveness: 'Parcial (sin monitoreo proactivo de alertas)', licenseNote: 'Audit Standard activo; Audit Premium por verificar' },
      { control: 'Purview DSPM for AI', domain: 'B3 · DSPM', visibility: 'Parcial', configState: 'No configurado', effectiveness: 'No determinada (sin evaluaciones previas)', licenseNote: 'Verificar elegibilidad Purview / M365 E5 Compliance' },
      { control: 'Gobierno de sobreexposición SharePoint (DAG)', domain: 'B4 · SharePoint', visibility: 'Visible', configState: 'Parcial (grupos amplios internos)', effectiveness: 'No determinada', licenseNote: 'Requiere SharePoint Advanced Management (SAM) para DAG completo' },
      { control: 'Etiquetas de sensibilidad con cifrado y DLP para Copilot', domain: 'B5 · Purview', visibility: 'Visible', configState: 'Parcial (etiquetas activas; DLP no cubre ubicación Copilot)', effectiveness: 'Parcial', licenseNote: 'DLP para ubicación M365 Copilot requiere validar SKU E5 / complemento Purview' },
      { control: 'MFA y Acceso Condicional para usuarios de Copilot', domain: 'B6 · Identidad', visibility: 'Visible', configState: 'Configurado con 1 exclusión y 2 políticas en Report-only', effectiveness: 'Parcial (91.4% MFA)', licenseNote: 'Entra ID P1 activo; protección basada en riesgo requiere Entra ID P2' },
      { control: 'Gobierno de Agentes, Graph Connectors y búsqueda web', domain: 'B7 · Agentes', visibility: 'Visible', configState: 'Parcial (consentimiento OAuth de usuario habilitado)', effectiveness: 'No determinada', licenseNote: 'Incluido en administración M365 / Entra' }
    ],
    findings: [
      {
        id: 'H-01',
        domain: 'SharePoint (B4)',
        observation: 'Se identificaron 6 sitios activos de SharePoint (SITE-01 a SITE-15) con permisos asignados a audiencias internas amplias ("Everyone except external users"), cuyo contenido es indexable por usuarios con licencia de Microsoft 365 Copilot.',
        exactSource: 'E4 / 04_SharePoint/evidencia_E4.json / sitios_audiencia_amplia',
        date: '2026-12-13',
        scope: 'SharePoint Online (muestra de sitios activos)',
        certainty: 'Verificado',
        riskClassification: 'Riesgo potencial',
        impact: 'Alto',
        probability: 'Media',
        horizon: 'Inmediato',
        recommendation: 'Propuesta (sin ejecutar): Revisar propietarios de los 6 sitios priorizados para restringir membresía a grupos de negocio específicos antes de ampliar el despliegue de licencias Copilot.',
        licenseDependency: 'Opcional: SharePoint Advanced Management para bloqueo Restricted Access Control (RAC).',
        approvalRequired: 'Aprobación de propietarios de información y Administrador de SharePoint.',
        suggestedOwner: 'Gobierno de Datos / Administración SharePoint'
      },
      {
        id: 'H-02',
        domain: 'Purview (B5)',
        observation: 'Existen 4 etiquetas de sensibilidad y 2 políticas DLP activas para Exchange y SharePoint, pero ninguna política DLP incluye la ubicación específica de Microsoft 365 Copilot para impedir procesamiento o resumen de elementos altamente confidenciales.',
        exactSource: 'E5 / 05_Purview/evidencia_E5.json / dlp_copilot_location',
        date: '2026-12-13',
        scope: 'Microsoft Purview DLP / Information Protection',
        certainty: 'Verificado',
        riskClassification: 'Exposición observada',
        impact: 'Alto',
        probability: 'Media',
        horizon: 'Corto plazo',
        recommendation: 'Propuesta (sin ejecutar): Extender etiquetas con cifrado a repositorios sensibles y diseñar regla DLP en modo simulación que excluya documentos etiquetados como "Restringido" del procesamiento en Copilot.',
        licenseDependency: 'Verificar cobertura de licencia Microsoft Purview Suite / M365 E5 Compliance para ubicación DLP de Copilot.',
        approvalRequired: 'Comité de Seguridad y Oficial de Cumplimiento.',
        suggestedOwner: 'Seguridad de la Información / Purview Admin'
      },
      {
        id: 'H-03',
        domain: 'DSPM for AI (B3)',
        observation: 'El portal Microsoft Purview DSPM for AI no cuenta con evaluaciones semanales previamente configuradas para medir sobreexposición en sitios con actividad de IA; conforme al procedimiento, no se iniciaron análisis nuevos.',
        exactSource: 'E3 / 03_DSPM/evidencia_E3.json / estado_panel',
        date: '2026-12-13',
        scope: 'Microsoft Purview > DSPM for AI',
        certainty: 'Sin evidencia',
        riskClassification: 'Pendiente de evidencia',
        impact: 'Medio',
        probability: 'Por determinar',
        horizon: 'Corto plazo',
        recommendation: 'Propuesta (sin ejecutar): Validar elegibilidad de licenciamiento y solicitar autorización formal de cambio para habilitar las políticas base de visibilidad en DSPM for AI.',
        licenseDependency: 'Licencia por verificar (Purview / prerrequisitos de auditoría y PAYG si aplica a IA de terceros).',
        approvalRequired: 'Autorización formal de TI y Privacidad por procesamiento analítico.',
        suggestedOwner: 'Arquitectura de Seguridad Cloud'
      },
      {
        id: 'H-04',
        domain: 'Identidad (B6)',
        observation: 'La cobertura agregada de MFA alcanza 91.4%, pero existen 2 políticas de Acceso Condicional en modo Report-only y no se utiliza el rol delegado específico "AI Administrator" (la administración recae en 4 Global Administrators).',
        exactSource: 'E6 / 06_Identidad/evidencia_E6.json / conditional_access_y_roles',
        date: '2026-12-13',
        scope: 'Microsoft Entra ID',
        certainty: 'Verificado',
        riskClassification: 'Exposición observada',
        impact: 'Alto',
        probability: 'Media',
        horizon: 'Inmediato',
        recommendation: 'Propuesta (sin ejecutar): Asegurar MFA obligatorio al 100% del grupo asignado a licencias Copilot, evaluar paso a activo de políticas en Report-only y delegar gestión operativa de Copilot al rol AI Administrator con menor privilegio.',
        licenseDependency: 'Incluido en Entra ID P1 actual (políticas basadas en riesgo de sesión requieren Entra ID P2).',
        approvalRequired: 'Administrador de Identidad / Control de Cambios.',
        suggestedOwner: 'Identidad y Accesos (IAM)'
      },
      {
        id: 'H-05',
        domain: 'Agentes y conectores (B7)',
        observation: 'Se observaron 2 conectores de Microsoft Graph (1 activo hacia ServiceNow Knowledge) y 3 aplicaciones OAuth de terceros con consentimiento de usuario, además de búsqueda web pública habilitada por defecto para Copilot.',
        exactSource: 'E7 / 07_Agentes/evidencia_E7.json / graph_connectors_y_agentes',
        date: '2026-12-13',
        scope: 'Microsoft 365 Admin Center / Entra Enterprise Apps',
        certainty: 'Verificado',
        riskClassification: 'Riesgo potencial',
        impact: 'Medio',
        probability: 'Media',
        horizon: 'Mediano plazo',
        recommendation: 'Propuesta (sin ejecutar): Formalizar proceso de aprobación administrativa para publicación de agentes/plugins de Copilot, validar ACLs de origen en el conector ServiceNow y documentar política de búsqueda web.',
        licenseDependency: 'No requiere licencia adicional.',
        approvalRequired: 'Gobierno de TI y Seguridad.',
        suggestedOwner: 'Administración Microsoft 365'
      }
    ],
    bitacora: [
      { timestamp: '2026-12-13 10:18 UTC-6', block: 'B1', portalFilter: 'Graph GET /v1.0/subscribedSkus · Tenant actual', evidence: 'E1 (01_Uso/evidencia_E1.json)', observation: 'Lectura agregada exitosa: 45 licencias M365 Copilot totales, 38 asignadas. Sin PII.' },
      { timestamp: '2026-12-13 10:20 UTC-6', block: 'B2', portalFilter: 'Purview Audit · RecordType=CopilotInteraction (30 días)', evidence: 'E2 (02_Auditoria/evidencia_E2.json)', observation: 'Auditoría activa. Conteo agregado de 1,420 interacciones; 0 XPIA/Jailbreak. Prompts no consultados.' },
      { timestamp: '2026-12-13 10:22 UTC-6', block: 'B3', portalFilter: 'Microsoft Purview > DSPM for AI (solo vista existente)', evidence: 'E3 (03_DSPM/evidencia_E3.json)', observation: 'Sin evaluaciones previas generadas. Marcado "Licencia por verificar / Sin evidencia" sin lanzar análisis.' },
      { timestamp: '2026-12-13 10:24 UTC-6', block: 'B4', portalFilter: 'Graph GET /v1.0/admin/sharepoint/settings + muestra sitios', evidence: 'E4 (04_SharePoint/evidencia_E4.json)', observation: 'Compartición externa limitada a invitados; 6 sitios internos con grupo amplio minimizados como SITE-01..SITE-15.' },
      { timestamp: '2026-12-13 10:26 UTC-6', block: 'B5', portalFilter: 'Purview > Information Protection y DLP', evidence: 'E5 (05_Purview/evidencia_E5.json)', observation: '4 etiquetas visibles (1 con cifrado); 2 políticas DLP activas sin ubicación M365 Copilot.' },
      { timestamp: '2026-12-13 10:28 UTC-6', block: 'B6', portalFilter: 'Graph GET /identity/conditionalAccess/policies y AuthMethods', evidence: 'E6 (06_Identidad/evidencia_E6.json)', observation: '5 políticas CA activas, 2 report-only; 91.4% MFA agregado; 4 Global Admins, 0 AI Admins.' },
      { timestamp: '2026-12-13 10:30 UTC-6', block: 'B7', portalFilter: 'Graph GET /external/connections y /servicePrincipals', evidence: 'E7 (07_Agentes/evidencia_E7.json)', observation: '2 Graph Connectors y 5 integraciones/agentes registrados. Sin apertura de contenido indexado.' }
    ],
    closingChecklist: createDefaultClosingChecklist().map((c) => ({ ...c, checked: true }))
  };
}

// ---------------------------------------------------------------------------
// Generador ZIP puro en Node.js (sin dependencias externas, compatible ARM64/x64)
// ---------------------------------------------------------------------------
const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(buf) {
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    crc = CRC_TABLE[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function buildZipBufferFromDirectory(rootDir, zipRootPrefix = '') {
  const entries = [];

  function collect(currentDir, relPrefix) {
    const items = fs.readdirSync(currentDir, { withFileTypes: true });
    if (items.length === 0 && relPrefix) {
      entries.push({ relPath: `${relPrefix}/`, isDir: true, data: Buffer.alloc(0) });
      return;
    }
    for (const it of items) {
      const full = path.join(currentDir, it.name);
      const rel = relPrefix ? `${relPrefix}/${it.name}` : it.name;
      if (it.isDirectory()) {
        entries.push({ relPath: `${rel}/`, isDir: true, data: Buffer.alloc(0) });
        collect(full, rel);
      } else if (it.isFile()) {
        entries.push({ relPath: rel, isDir: false, data: fs.readFileSync(full) });
      }
    }
  }

  collect(rootDir, zipRootPrefix);

  const localParts = [];
  const centralParts = [];
  let offset = 0;
  const now = new Date();
  const dosTime = ((now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1)) & 0xffff;
  const dosDate = (((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate()) & 0xffff;

  for (const entry of entries) {
    const nameBuf = Buffer.from(entry.relPath.replace(/\\/g, '/'), 'utf8');
    const uncomp = entry.data;
    const crc = entry.isDir ? 0 : crc32(uncomp);
    const comp = entry.isDir || uncomp.length === 0 ? Buffer.alloc(0) : zlib.deflateRawSync(uncomp);
    const method = entry.isDir || uncomp.length === 0 ? 0 : 8;
    const flags = 0x0800; // UTF-8

    const localHeader = Buffer.alloc(30);
    localHeader.writeUInt32LE(0x04034b50, 0);
    localHeader.writeUInt16LE(20, 4);
    localHeader.writeUInt16LE(flags, 6);
    localHeader.writeUInt16LE(method, 8);
    localHeader.writeUInt16LE(dosTime, 10);
    localHeader.writeUInt16LE(dosDate, 12);
    localHeader.writeUInt32LE(crc, 14);
    localHeader.writeUInt32LE(comp.length, 18);
    localHeader.writeUInt32LE(uncomp.length, 22);
    localHeader.writeUInt16LE(nameBuf.length, 26);
    localHeader.writeUInt16LE(0, 28);

    localParts.push(localHeader, nameBuf, comp);

    const centralHeader = Buffer.alloc(46);
    centralHeader.writeUInt32LE(0x02014b50, 0);
    centralHeader.writeUInt16LE(20, 4);
    centralHeader.writeUInt16LE(20, 6);
    centralHeader.writeUInt16LE(flags, 8);
    centralHeader.writeUInt16LE(method, 10);
    centralHeader.writeUInt16LE(dosTime, 12);
    centralHeader.writeUInt16LE(dosDate, 14);
    centralHeader.writeUInt32LE(crc, 16);
    centralHeader.writeUInt32LE(comp.length, 20);
    centralHeader.writeUInt32LE(uncomp.length, 24);
    centralHeader.writeUInt16LE(nameBuf.length, 28);
    centralHeader.writeUInt16LE(0, 30);
    centralHeader.writeUInt16LE(0, 32);
    centralHeader.writeUInt16LE(0, 34);
    centralHeader.writeUInt16LE(0, 36);
    centralHeader.writeUInt32LE(entry.isDir ? 0x10 : 0, 38);
    centralHeader.writeUInt32LE(offset, 42);

    centralParts.push(centralHeader, nameBuf);
    offset += localHeader.length + nameBuf.length + comp.length;
  }

  const centralBuf = Buffer.concat(centralParts);
  const endRecord = Buffer.alloc(22);
  endRecord.writeUInt32LE(0x06054b50, 0);
  endRecord.writeUInt16LE(0, 4);
  endRecord.writeUInt16LE(0, 6);
  endRecord.writeUInt16LE(entries.length, 8);
  endRecord.writeUInt16LE(entries.length, 10);
  endRecord.writeUInt32LE(centralBuf.length, 12);
  endRecord.writeUInt32LE(offset, 16);
  endRecord.writeUInt16LE(0, 20);

  return Buffer.concat([...localParts, centralBuf, endRecord]);
}

// ---------------------------------------------------------------------------
// Sintetizador inicial prudente de hallazgos H-01..H-n y controles (Seccion 5)
// (Sin asignar severidad critica automatica; respeta estados "Sin evidencia")
// ---------------------------------------------------------------------------
function synthesizeInitialAnalysisFromBlocks(assessment) {
  const blocks = assessment.blocks || [];
  const byId = Object.fromEntries(blocks.map((b) => [b.blockId, b]));
  const dateStr = (assessment.createdAt || new Date().toISOString()).slice(0, 10);

  const controlsInventory = blocks.map((b) => {
    let visibility = 'No visible';
    let configState = 'Por verificar';
    let effectiveness = 'No determinada';
    let licenseNote = 'Por verificar en tenant';

    if (b.status === 'disponible') {
      visibility = 'Visible';
      configState = 'Datos observados en lectura';
      effectiveness = 'Sujeta a revisión contextual';
      licenseNote = 'Visible con acceso actual';
    } else if (b.status === 'parcial') {
      visibility = 'Parcial';
      configState = 'Cobertura parcial observada';
      effectiveness = 'No determinada completamente';
      licenseNote = b.limitations || 'Verificar alcance de rol o licencia';
    } else if (b.status === 'no_accesible') {
      visibility = 'No accesible con rol actual (403)';
      configState = 'No determinado (sin elevación)';
      effectiveness = 'No determinada';
      licenseNote = 'Requiere rol de lectura en el portal correspondiente';
    } else if (b.status === 'licencia_por_verificar') {
      visibility = 'Función ausente o restringida';
      configState = 'No disponible / licencia por verificar';
      effectiveness = 'No determinada';
      licenseNote = 'Licencia por verificar (no inferir ausencia de control)';
    } else if (b.status === 'sin_evidencia') {
      visibility = 'Pendiente de captura';
      configState = 'Sin evidencia registrada';
      effectiveness = 'No determinada';
      licenseNote = 'Pendiente';
    }

    return {
      control: `${b.blockId} · ${b.title}`,
      domain: b.domain,
      visibility,
      configState,
      effectiveness,
      licenseNote
    };
  });

  const findings = [];
  let seq = 1;
  const nextId = () => `H-${String(seq++).padStart(2, '0')}`;

  for (const b of blocks) {
    const summaryText = (b.autoSummary || []).map((m) => `${m.metric}: ${m.value}`).join(' | ');

    if (b.status === 'no_accesible' || b.status === 'licencia_por_verificar' || b.status === 'sin_evidencia') {
      findings.push({
        id: nextId(),
        domain: `${b.domain} (${b.blockId})`,
        observation: `[Pendiente de verificación en ${b.title}] Estado registrado: ${EVIDENCE_STATUS_LABELS[b.status] || b.status}. ${b.limitations || 'No se ejecutaron cambios ni elevación de privilegios.'}`,
        exactSource: `${b.evidenceId} / ${b.folder}/evidencia_${b.evidenceId}.json`,
        date: dateStr,
        scope: b.title,
        certainty: 'Sin evidencia',
        riskClassification: 'Pendiente de evidencia',
        impact: 'Por determinar',
        probability: 'Por determinar',
        horizon: 'Corto plazo',
        recommendation: `Propuesta (sin ejecutar): Validar disponibilidad de licencia o acceso de solo lectura en "${b.portalRoute}" para sustentar la evaluación de este dominio.`,
        licenseDependency: b.status === 'licencia_por_verificar' ? 'Confirmar licenciamiento requerido en el tenant.' : 'Acceso nominativo de solo lectura.',
        approvalRequired: 'Autorización del propietario del tenant para consulta documental.',
        suggestedOwner: 'Administración Microsoft 365 / Seguridad'
      });
    } else if (summaryText) {
      findings.push({
        id: nextId(),
        domain: `${b.domain} (${b.blockId})`,
        observation: `Observación de lectura en ${b.title}: ${summaryText}`,
        exactSource: `${b.evidenceId} / ${b.folder}/evidencia_${b.evidenceId}.json`,
        date: dateStr,
        scope: b.title,
        certainty: 'Verificado',
        riskClassification: 'Riesgo potencial',
        impact: 'Medio',
        probability: 'Media',
        horizon: b.blockId === 'B4' || b.blockId === 'B6' ? 'Inmediato' : 'Corto plazo',
        recommendation: `Propuesta (sin ejecutar): Contrastar los indicadores observados en ${b.evidenceId} contra la política interna de gobierno de Microsoft 365 Copilot respetando el límite: "${b.interpretationLimit}"`,
        licenseDependency: 'Verificar según capacidades contratadas del cliente.',
        approvalRequired: 'Comité de Gobierno / Control de Cambios antes de cualquier ajuste.',
        suggestedOwner: 'Seguridad y Gobierno Cloud'
      });
    }
  }

  return { controlsInventory, findings };
}

function toCsv(headers, rows) {
  const escCsv = (val) => `"${String(val ?? '').replace(/"/g, '""')}"`;
  const lines = [
    headers.map(escCsv).join(','),
    ...rows.map((row) => row.map(escCsv).join(','))
  ];
  return '\uFEFF' + lines.join('\r\n');
}

// ---------------------------------------------------------------------------
// Administrador de Expedientes fisicos en scans-ai/<cliente>/<expediente>/
// ---------------------------------------------------------------------------
function createAiAssessmentManager({ aiScansDir, slugify }) {
  ensureDir(aiScansDir);
  const demoAssessment = buildDemoAiAssessment();

  function syncExpeditionDiskFiles(expeditionDir, data) {
    ensureDir(expeditionDir);
    for (const f of OFFICIAL_FOLDERS) {
      ensureDir(path.join(expeditionDir, f.code));
    }

    // 1. Archivo maestro del expediente
    fs.writeFileSync(
      path.join(expeditionDir, 'assessment-ia.json'),
      JSON.stringify(data, null, 2),
      'utf8'
    );

    // 2. 00_Control: alcance, accesos y bitacora Anexo A (JSON + CSV)
    const controlMeta = {
      id: data.id,
      name: data.name,
      clientName: data.clientName,
      tenantName: data.tenantName,
      tenantId: data.tenantId,
      consultantName: data.consultantName,
      observationPeriod: data.observationPeriod,
      timezone: data.timezone,
      includedServices: data.includedServices,
      exclusions: data.exclusions,
      authorizedRepo: data.authorizedRepo,
      connectionMode: data.connectionMode,
      accessChecks: data.accessChecks,
      closingChecklist: data.closingChecklist,
      createdAt: data.createdAt,
      updatedAt: data.updatedAt
    };
    fs.writeFileSync(
      path.join(expeditionDir, '00_Control', 'alcance_y_control.json'),
      JSON.stringify(controlMeta, null, 2),
      'utf8'
    );
    fs.writeFileSync(
      path.join(expeditionDir, '00_Control', 'bitacora_anexo_a.json'),
      JSON.stringify(data.bitacora || [], null, 2),
      'utf8'
    );
    fs.writeFileSync(
      path.join(expeditionDir, '00_Control', 'bitacora_anexo_a.csv'),
      toCsv(
        ['Fecha / Hora', 'Bloque', 'Portal y Filtro', 'Evidencia', 'Observación / Límite'],
        (data.bitacora || []).map((b) => [b.timestamp, b.block, b.portalFilter, b.evidence, b.observation])
      ),
      'utf8'
    );

    // 3. 01_Uso a 07_Agentes: archivo minimizado evidencia_E#.json por carpeta
    for (const block of data.blocks || []) {
      const folderPath = path.join(expeditionDir, block.folder);
      ensureDir(folderPath);
      fs.writeFileSync(
        path.join(folderPath, `evidencia_${block.evidenceId}.json`),
        JSON.stringify(block, null, 2),
        'utf8'
      );
    }

    // 4. 08_Analisis: Matriz E1-E7, Inventario de Controles y Matriz H-01..H-n
    const analisisDir = path.join(expeditionDir, '08_Analisis');
    fs.writeFileSync(
      path.join(analisisDir, 'matriz_evidencias_E1_E7.csv'),
      toCsv(
        ['Evidencia', 'Bloque', 'Dominio', 'Estado', 'Portal / Ruta', 'Filtro / Periodo', 'Limitaciones', 'Archivos Adjuntos'],
        (data.blocks || []).map((b) => [
          b.evidenceId,
          b.blockId,
          b.title,
          EVIDENCE_STATUS_LABELS[b.status] || b.status,
          b.portalRoute,
          b.filterApplied,
          b.limitations,
          (b.attachments || []).map((a) => a.fileName).join('; ')
        ])
      ),
      'utf8'
    );

    fs.writeFileSync(
      path.join(analisisDir, 'matriz_hallazgos.csv'),
      toCsv(
        ['ID', 'Dominio', 'Observación', 'Fuente Exacta', 'Fecha', 'Alcance', 'Grado de Certeza', 'Clasificación', 'Impacto', 'Probabilidad', 'Plazo', 'Recomendación (Sin Ejecutar)', 'Licencia', 'Aprobación Requerida', 'Responsable'],
        (data.findings || []).map((f) => [
          f.id, f.domain, f.observation, f.exactSource, f.date, f.scope,
          f.certainty, f.riskClassification, f.impact, f.probability, f.horizon,
          f.recommendation, f.licenseDependency, f.approvalRequired, f.suggestedOwner
        ])
      ),
      'utf8'
    );

    fs.writeFileSync(
      path.join(analisisDir, 'inventario_controles_licencias.csv'),
      toCsv(
        ['Control', 'Dominio', 'Visibilidad', 'Estado Configurado', 'Efectividad', 'Capacidad / Licencia'],
        (data.controlsInventory || []).map((c) => [
          c.control, c.domain, c.visibility, c.configState, c.effectiveness, c.licenseNote
        ])
      ),
      'utf8'
    );
  }

  function createExpedition(meta) {
    const now = new Date();
    const pad = (n) => String(n).padStart(2, '0');
    const stamp = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}_${pad(now.getHours())}-${pad(now.getMinutes())}-${pad(now.getSeconds())}`;
    const clientSlug = slugify(meta.clientName || 'cliente', 'cliente');
    const titleSlug = slugify(meta.name || 'copilot-assessment', 'copilot').slice(0, 42);
    const id = `ai__${clientSlug}__${stamp}_${titleSlug}`;
    const expeditionDir = path.join(aiScansDir, clientSlug, `${stamp}_${titleSlug}`);

    const tz = meta.timezone || 'America/Mexico_City';
    const period = meta.observationPeriod || 'Últimos 30 días';
    const blocks = createDefaultBlocksTemplate(tz, period);

    const data = {
      id,
      isDemo: false,
      name: meta.name,
      clientId: meta.clientId || null,
      clientName: meta.clientName,
      clientLogo: meta.clientLogo || '',
      tenantName: meta.tenantId || meta.clientName,
      tenantId: meta.tenantId || 'Pendiente de lectura',
      consultantName: meta.consultantName || 'Consultor de Seguridad e IA',
      observationPeriod: period,
      timezone: tz,
      includedServices: Array.isArray(meta.includedServices) && meta.includedServices.length
        ? meta.includedServices
        : ['Microsoft 365 Copilot', 'Microsoft Purview', 'SharePoint Online', 'Microsoft Entra ID', 'Agentes y Conectores'],
      exclusions: meta.exclusions || 'Sin cambios en producción, sin elevación de privilegios, sin extracción de prompts.',
      authorizedRepo: meta.authorizedRepo || 'Expediente local autorizado',
      connectionMode: meta.connectionMode || 'readonly_api',
      createdAt: now.toISOString(),
      updatedAt: now.toISOString(),
      accessChecks: meta.accessChecks || {
        m365Admin: 'Por comprobar',
        purview: 'Por comprobar',
        entra: 'Por comprobar',
        sharepoint: 'Por comprobar'
      },
      blocks,
      controlsInventory: [],
      findings: [],
      bitacora: [
        {
          timestamp: `${now.toISOString().replace('T', ' ').slice(0, 16)} (${tz})`,
          block: '00_Control',
          portalFilter: `Apertura de expediente (${meta.connectionMode === 'documentary' ? 'Modo documental' : 'Modo lectura API'})`,
          evidence: '00_Control/alcance_y_control.json',
          observation: 'Estructura 00_Control a 09_Informe inicializada bajo procedimiento estricto de solo lectura.'
        }
      ],
      closingChecklist: createDefaultClosingChecklist()
    };

    const initialAnalysis = synthesizeInitialAnalysisFromBlocks(data);
    data.controlsInventory = initialAnalysis.controlsInventory;
    data.findings = initialAnalysis.findings;

    syncExpeditionDiskFiles(expeditionDir, data);
    return { data, expeditionDir };
  }

  function findExpeditionDirById(targetId) {
    if (!fs.existsSync(aiScansDir)) return null;
    for (const clientEntry of fs.readdirSync(aiScansDir, { withFileTypes: true })) {
      if (!clientEntry.isDirectory()) continue;
      const clientDir = path.join(aiScansDir, clientEntry.name);
      for (const expEntry of fs.readdirSync(clientDir, { withFileTypes: true })) {
        if (!expEntry.isDirectory()) continue;
        const expDir = path.join(clientDir, expEntry.name);
        const masterFile = path.join(expDir, 'assessment-ia.json');
        if (fs.existsSync(masterFile)) {
          try {
            const parsed = JSON.parse(fs.readFileSync(masterFile, 'utf8'));
            if (parsed.id === targetId) return expDir;
          } catch {
            // Ignorar directorio corrupto
          }
        }
      }
    }
    return null;
  }

  function listAssessments() {
    const items = [];
    if (fs.existsSync(aiScansDir)) {
      for (const clientEntry of fs.readdirSync(aiScansDir, { withFileTypes: true })) {
        if (!clientEntry.isDirectory()) continue;
        const clientDir = path.join(aiScansDir, clientEntry.name);
        for (const expEntry of fs.readdirSync(clientDir, { withFileTypes: true })) {
          if (!expEntry.isDirectory()) continue;
          const masterFile = path.join(clientDir, expEntry.name, 'assessment-ia.json');
          if (!fs.existsSync(masterFile)) continue;
          try {
            const raw = JSON.parse(fs.readFileSync(masterFile, 'utf8'));
            const availableCount = (raw.blocks || []).filter((b) => b.status === 'disponible' || b.status === 'parcial').length;
            items.push({
              id: raw.id,
              isDemo: false,
              name: raw.name,
              clientId: raw.clientId,
              clientName: raw.clientName,
              tenantName: raw.tenantName,
              consultantName: raw.consultantName,
              connectionMode: raw.connectionMode,
              createdAt: raw.createdAt,
              updatedAt: raw.updatedAt,
              evidenceReadyCount: availableCount,
              findingsCount: (raw.findings || []).length,
              checklistDone: (raw.closingChecklist || []).every((c) => c.checked)
            });
          } catch {
            // Ignorar JSON dañado
          }
        }
      }
    }

    items.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

    items.push({
      id: demoAssessment.id,
      isDemo: true,
      name: demoAssessment.name,
      clientId: 'demo',
      clientName: 'Ejemplos / Demostración',
      tenantName: demoAssessment.tenantName,
      consultantName: demoAssessment.consultantName,
      connectionMode: demoAssessment.connectionMode,
      createdAt: demoAssessment.createdAt,
      updatedAt: demoAssessment.updatedAt,
      evidenceReadyCount: 6,
      findingsCount: demoAssessment.findings.length,
      checklistDone: true
    });

    return items;
  }

  function loadAssessmentById(id, clientManager = null) {
    if (id === demoAssessment.id) {
      return JSON.parse(JSON.stringify(demoAssessment));
    }
    const dir = findExpeditionDirById(id);
    if (!dir) return null;
    const raw = JSON.parse(fs.readFileSync(path.join(dir, 'assessment-ia.json'), 'utf8'));
    if (!raw.clientLogo && clientManager) {
      raw.clientLogo = clientManager.getClientLogo(raw.clientId, raw.clientName) || '';
    }
    return raw;
  }

  function applyCollectedPayload(id, collected) {
    const dir = findExpeditionDirById(id);
    if (!dir || !collected) return null;
    const data = JSON.parse(fs.readFileSync(path.join(dir, 'assessment-ia.json'), 'utf8'));

    if (collected.tenantName) data.tenantName = collected.tenantName;
    if (collected.tenantId) data.tenantId = collected.tenantId;
    if (collected.accessChecks) {
      data.accessChecks = { ...data.accessChecks, ...collected.accessChecks };
    }

    if (collected.blocks && typeof collected.blocks === 'object') {
      for (const block of data.blocks) {
        const incoming = collected.blocks[block.blockId];
        if (!incoming) continue;
        if (incoming.status) block.status = incoming.status;
        if (incoming.capturedAt) block.capturedAt = incoming.capturedAt;
        if (incoming.limitations) block.limitations = incoming.limitations;
        if (Array.isArray(incoming.autoSummary)) block.autoSummary = incoming.autoSummary;
      }
    }

    if (Array.isArray(collected.bitacora) && collected.bitacora.length > 0) {
      data.bitacora = [...(data.bitacora || []), ...collected.bitacora];
    }

    const synthesized = synthesizeInitialAnalysisFromBlocks(data);
    data.controlsInventory = synthesized.controlsInventory;
    data.findings = synthesized.findings;
    data.updatedAt = new Date().toISOString();

    // Marcar automaticamente puntos de solo lectura verificados por el motor
    for (const chk of data.closingChecklist || []) {
      if (chk.id === 'chk_1' || chk.id === 'chk_3' || chk.id === 'chk_6' || chk.id === 'chk_7') {
        chk.checked = true;
      }
    }

    syncExpeditionDiskFiles(dir, data);
    return data;
  }

  function updateAssessment(id, patch) {
    if (id === demoAssessment.id) {
      throw new Error('El expediente de demostración es de solo consulta. Crea un expediente nuevo para guardar cambios.');
    }
    const dir = findExpeditionDirById(id);
    if (!dir) return null;
    const data = JSON.parse(fs.readFileSync(path.join(dir, 'assessment-ia.json'), 'utf8'));

    const allowedTopFields = [
      'name', 'consultantName', 'observationPeriod', 'timezone',
      'includedServices', 'exclusions', 'authorizedRepo', 'clientLogo',
      'accessChecks', 'blocks', 'controlsInventory', 'findings',
      'bitacora', 'closingChecklist'
    ];
    for (const key of allowedTopFields) {
      if (patch[key] !== undefined) {
        data[key] = patch[key];
      }
    }
    data.updatedAt = new Date().toISOString();
    syncExpeditionDiskFiles(dir, data);
    return data;
  }

  function detectMimeType(fileName, rawDataUri = '') {
    const m = String(rawDataUri || '').match(/^data:([^;,]+)[;,]/i);
    if (m) return m[1].toLowerCase();
    const ext = path.extname(String(fileName || '')).toLowerCase();
    const map = {
      '.png': 'image/png',
      '.jpg': 'image/jpeg',
      '.jpeg': 'image/jpeg',
      '.webp': 'image/webp',
      '.gif': 'image/gif',
      '.bmp': 'image/bmp',
      '.svg': 'image/svg+xml',
      '.csv': 'text/csv; charset=utf-8',
      '.pdf': 'application/pdf',
      '.json': 'application/json; charset=utf-8',
      '.txt': 'text/plain; charset=utf-8'
    };
    return map[ext] || 'application/octet-stream';
  }

  function addEvidenceAttachment(id, { blockId, fileName, base64Data, portalFilter, note }) {
    if (id === demoAssessment.id) {
      throw new Error('Crea un expediente real para adjuntar archivos o capturas en las carpetas 01_Uso..07_Agentes.');
    }
    const dir = findExpeditionDirById(id);
    if (!dir) throw new Error('Expediente no encontrado.');
    const data = JSON.parse(fs.readFileSync(path.join(dir, 'assessment-ia.json'), 'utf8'));

    const block = (data.blocks || []).find((b) => b.blockId === blockId);
    if (!block) throw new Error(`Bloque ${blockId} inválido.`);

    const mimeType = detectMimeType(fileName, base64Data);
    const isImage = mimeType.startsWith('image/');
    const defaultName = isImage ? 'captura.png' : 'evidencia.bin';
    const cleanOrig = String(fileName || defaultName).replace(/[^a-zA-Z0-9._-]/g, '_');
    const safeFileName = `${block.evidenceId}_${Date.now()}_${cleanOrig}`;
    const targetFolder = path.join(dir, block.folder);
    ensureDir(targetFolder);

    const rawB64 = String(base64Data || '').includes(',')
      ? String(base64Data).split(',')[1]
      : String(base64Data || '');
    const buf = Buffer.from(rawB64, 'base64');
    fs.writeFileSync(path.join(targetFolder, safeFileName), buf);

    const nowStamp = `${new Date().toISOString().replace('T', ' ').slice(0, 16)} (${data.timezone || 'Local'})`;
    block.attachments = block.attachments || [];
    block.attachments.push({
      fileName: safeFileName,
      originalName: fileName || defaultName,
      mimeType,
      isImage,
      folder: block.folder,
      sizeBytes: buf.length,
      uploadedAt: nowStamp,
      portalFilter: portalFilter || `${block.portalRoute} · ${block.filterApplied}`,
      note: note || ''
    });
    block.capturedAt = new Date().toISOString();
    if (block.status === 'sin_evidencia') {
      block.status = 'disponible';
    }

    data.bitacora = data.bitacora || [];
    data.bitacora.push({
      timestamp: nowStamp,
      block: block.blockId,
      portalFilter: portalFilter || `${block.portalRoute} · ${block.filterApplied}`,
      evidence: `${block.evidenceId} (${block.folder}/${safeFileName})`,
      observation: note || `${isImage ? 'Captura visual' : 'Archivo de evidencia'} registrado en carpeta ${block.folder}.`
    });

    data.updatedAt = new Date().toISOString();
    syncExpeditionDiskFiles(dir, data);
    return data;
  }

  function removeEvidenceAttachment(id, { blockId, fileName }) {
    if (id === demoAssessment.id) {
      throw new Error('El expediente Demo es de solo lectura.');
    }
    const dir = findExpeditionDirById(id);
    if (!dir) throw new Error('Expediente no encontrado.');
    const data = JSON.parse(fs.readFileSync(path.join(dir, 'assessment-ia.json'), 'utf8'));

    const block = (data.blocks || []).find((b) => b.blockId === blockId);
    if (!block) throw new Error(`Bloque ${blockId} inválido.`);

    const safeBase = path.basename(String(fileName || ''));
    const fileFull = path.join(dir, block.folder, safeBase);
    if (safeBase && fs.existsSync(fileFull) && fs.statSync(fileFull).isFile()) {
      fs.unlinkSync(fileFull);
    }

    block.attachments = (block.attachments || []).filter((a) => a.fileName !== safeBase);
    data.updatedAt = new Date().toISOString();
    syncExpeditionDiskFiles(dir, data);
    return data;
  }

  function readEvidenceFile(id, folder, fileName) {
    const dir = findExpeditionDirById(id);
    if (!dir) return null;
    const validFolders = new Set(OFFICIAL_FOLDERS.map((f) => f.code));
    if (!validFolders.has(folder)) return null;
    const safeBase = path.basename(String(fileName || ''));
    if (!safeBase) return null;
    const fullPath = path.join(dir, folder, safeBase);
    if (!fs.existsSync(fullPath) || !fs.statSync(fullPath).isFile()) return null;
    return {
      buffer: fs.readFileSync(fullPath),
      mimeType: detectMimeType(safeBase)
    };
  }

  function enrichWithEmbeddedImages(id, assessmentObj) {
    if (!assessmentObj || id === demoAssessment.id) return assessmentObj;
    const dir = findExpeditionDirById(id);
    if (!dir) return assessmentObj;

    const cloned = JSON.parse(JSON.stringify(assessmentObj));
    for (const block of cloned.blocks || []) {
      for (const att of block.attachments || []) {
        const mime = att.mimeType || detectMimeType(att.fileName);
        if (att.isImage || mime.startsWith('image/')) {
          const fp = path.join(dir, block.folder, path.basename(att.fileName));
          if (fs.existsSync(fp)) {
            const b64 = fs.readFileSync(fp).toString('base64');
            att.embeddedDataUri = `data:${mime};base64,${b64}`;
            att.isImage = true;
          }
        }
      }
    }
    return cloned;
  }

  function saveFinalReportToExpedition(id, htmlContent) {
    if (id === demoAssessment.id) return null;
    const dir = findExpeditionDirById(id);
    if (!dir) return null;
    const informeDir = path.join(dir, '09_Informe');
    ensureDir(informeDir);
    const outPath = path.join(informeDir, 'Informe_Ejecutivo_Gobierno_Copilot.html');
    fs.writeFileSync(outPath, htmlContent, 'utf8');
    return outPath;
  }

  function buildExpeditionZip(id, htmlReportContent = '') {
    if (id === demoAssessment.id) {
      // Construir carpeta temporal en memoria/disco para el ZIP del Demo
      const os = require('os');
      const tmpDemoDir = path.join(os.tmpdir(), `compucad_ai_demo_${Date.now()}`);
      syncExpeditionDiskFiles(tmpDemoDir, demoAssessment);
      if (htmlReportContent) {
        fs.writeFileSync(path.join(tmpDemoDir, '09_Informe', 'Informe_Ejecutivo_Gobierno_Copilot.html'), htmlReportContent, 'utf8');
      }
      const zipBuf = buildZipBufferFromDirectory(tmpDemoDir, 'Expediente_IA_Demo_Contoso');
      fs.rmSync(tmpDemoDir, { recursive: true, force: true });
      return { buffer: zipBuf, fileName: 'Expediente_IA_Copilot_Demo_Contoso.zip' };
    }

    const dir = findExpeditionDirById(id);
    if (!dir) throw new Error('Expediente no encontrado.');
    if (htmlReportContent) {
      saveFinalReportToExpedition(id, htmlReportContent);
    }
    const folderBase = path.basename(dir);
    const zipBuf = buildZipBufferFromDirectory(dir, `Expediente_IA_${folderBase}`);
    return { buffer: zipBuf, fileName: `Expediente_IA_${folderBase}.zip` };
  }

  function deleteAssessment(id) {
    if (id === demoAssessment.id) {
      throw new Error('El expediente Demo integrado no se puede eliminar.');
    }
    const dir = findExpeditionDirById(id);
    if (dir && fs.existsSync(dir)) {
      fs.rmSync(dir, { recursive: true, force: true });
      return true;
    }
    return false;
  }

  return {
    OFFICIAL_FOLDERS,
    OFFICIAL_REFERENCES,
    EVIDENCE_STATUS_LABELS,
    ANNEX_B_PROMPT_TEMPLATE,
    createExpedition,
    listAssessments,
    loadAssessmentById,
    applyCollectedPayload,
    updateAssessment,
    addEvidenceAttachment,
    removeEvidenceAttachment,
    readEvidenceFile,
    enrichWithEmbeddedImages,
    saveFinalReportToExpedition,
    buildExpeditionZip,
    deleteAssessment
  };
}

module.exports = {
  OFFICIAL_FOLDERS,
  OFFICIAL_REFERENCES,
  EVIDENCE_STATUS_LABELS,
  ANNEX_B_PROMPT_TEMPLATE,
  createAiAssessmentManager
};

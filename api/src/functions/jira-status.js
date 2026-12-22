import { app } from '@azure/functions'

// Azure Function que actúa de intermediario (proxy) entre el navegador y Jira.
// El navegador NO puede llamar a Jira directamente (CORS + el token quedaría
// expuesto). Esta función corre en el servidor, guarda el token en variables de
// entorno y devuelve solo los estados ya limpios.
//
// Variables de entorno necesarias (configurar en Azure, NUNCA en el código):
//   JIRA_BASE_URL  -> https://tuempresa.atlassian.net
//   JIRA_EMAIL     -> tu-correo@empresa.com   (cuenta con permiso de lectura)
//   JIRA_API_TOKEN -> token creado en https://id.atlassian.com/manage-profile/security/api-tokens
//
// Uso desde el frontend:
//   GET /api/jira-status?keys=PROI-392,PROI-424
//   -> { "statuses": { "PROI-392": "En progreso", "PROI-424": "Listo" }, "notFound": [...] }

const MAX_KEYS = 200 // límite de seguridad por petición

// Campo personalizado de Jira con la fecha de PaP declarada en el issue.
const PAP_FIELD = 'customfield_15056'
// Campos de Jira que se traen en la sincronización (nombre interno -> id en Jira).
const FIELD_MAP = {
  refStart: 'customfield_18592', // inicio de refinamiento
  refEnd: 'customfield_18593',   // fin de refinamiento
  devStart: 'customfield_10348', // inicio de desarrollo
  devEnd: 'customfield_10349',   // fin de desarrollo
  certStart: 'customfield_10354', // inicio de certificación
  certEnd: 'customfield_10355',   // fin de certificación
  pap: PAP_FIELD                 // fecha de PaP
}

// Convierte el valor de un campo de Jira a texto simple. Un campo de fecha llega
// como "2026-10-15" (o con hora); si fuera un objeto (select, usuario...) se toma
// su valor visible. Devuelve '' si el campo está vacío.
function fieldToText(value) {
  if (value == null) return ''
  if (typeof value === 'string' || typeof value === 'number') return String(value)
  if (typeof value === 'object') {
    return String(value.value ?? value.name ?? value.displayName ?? '')
  }
  return ''
}

app.http('jira-status', {
  methods: ['GET'],
  authLevel: 'anonymous',
  route: 'jira-status',
  handler: async (request, context) => {
    const baseUrl = process.env.JIRA_BASE_URL
    const email = process.env.JIRA_EMAIL
    const token = process.env.JIRA_API_TOKEN

    if (!baseUrl || !email || !token) {
      context.error('Faltan variables de entorno de Jira (JIRA_BASE_URL/JIRA_EMAIL/JIRA_API_TOKEN).')
      return json(500, {
        error: 'El servidor no está configurado para Jira. Revisa las variables de entorno JIRA_BASE_URL, JIRA_EMAIL y JIRA_API_TOKEN.'
      })
    }

    // Lista de issue keys separada por comas: ?keys=PROI-392,PROI-424
    // Sanitizamos cada key: quitamos espacios internos ("REQI -876" -> "REQI-876")
    // y pasamos a mayúsculas. Descartamos los que no tengan forma LETRAS-NÚMERO,
    // porque un solo key malformado hace que Jira rechace toda la JQL (400).
    const raw = request.query.get('keys') || ''
    const debug = request.query.get('debug') === '1'
    const KEY_RE = /^[A-Z][A-Z0-9]+-\d+$/
    const cleaned = raw
      .split(',')
      .map(k => k.replace(/\s+/g, '').toUpperCase())
      .filter(Boolean)
    const keys = Array.from(new Set(cleaned.filter(k => KEY_RE.test(k))))
    const invalid = Array.from(new Set(cleaned.filter(k => !KEY_RE.test(k))))

    if (keys.length === 0) {
      return json(400, {
        error: 'No hay issue keys válidos en el parámetro ?keys= (formato esperado: PROI-123).',
        invalid
      })
    }
    if (keys.length > MAX_KEYS) {
      return json(400, { error: `Demasiados issue keys (máximo ${MAX_KEYS} por petición).` })
    }

    // Autenticación Basic de Jira Cloud: base64("email:token").
    const auth = Buffer.from(`${email}:${token}`).toString('base64')

    // Consultamos con JQL (key in (...)) y pedimos solo el campo status.
    // Endpoint actual de Jira Cloud: /rest/api/3/search/jql (el antiguo
    // /rest/api/3/search fue retirado y devuelve 410 Gone).
    const jql = `key in (${keys.map(k => `"${k}"`).join(',')})`
    const searchUrl = `${baseUrl.replace(/\/$/, '')}/rest/api/3/search/jql`

    try {
      const statuses = {}
      const details = {}        // key -> { summary, refStart, ..., pap }
      const papDates = {}       // key -> fecha de PaP declarada en Jira (customfield_15056)
      const warnings = []       // warningMessages que devuelva Jira (keys ignorados, etc.)
      let totalIssues = 0       // cuántos issues trajo Jira en total (para debug)
      // El endpoint /search/jql pagina con nextPageToken. Recorremos todas las
      // páginas (para tu volumen basta una, pero así escala sin tocar nada).
      let nextPageToken // undefined en la primera página
      do {
        const body = { jql, fields: ['status', 'summary', ...Object.values(FIELD_MAP)], maxResults: MAX_KEYS }
        if (nextPageToken) body.nextPageToken = nextPageToken

        const res = await fetch(searchUrl, {
          method: 'POST',
          headers: {
            Authorization: `Basic ${auth}`,
            Accept: 'application/json',
            'Content-Type': 'application/json'
          },
          body: JSON.stringify(body)
        })

        if (!res.ok) {
          const detail = await safeText(res)
          context.error(`Jira respondió ${res.status}: ${detail}`)
          return json(502, {
            error: `Jira respondió con error ${res.status}. Revisa las credenciales y la URL base.`,
            // Incluimos el detalle de Jira (sin secretos) para poder diagnosticar.
            jiraStatus: res.status,
            jiraDetail: safeJson(detail)
          })
        }

        const data = await res.json()
        if (Array.isArray(data.warningMessages)) warnings.push(...data.warningMessages)
        for (const issue of data.issues ?? []) {
          totalIssues++
          statuses[issue.key] = issue.fields?.status?.name ?? ''
          papDates[issue.key] = fieldToText(issue.fields?.[PAP_FIELD])
          const d = { summary: fieldToText(issue.fields?.summary) }
          for (const [name, id] of Object.entries(FIELD_MAP)) d[name] = fieldToText(issue.fields?.[id])
          details[issue.key] = d
        }
        nextPageToken = data.nextPageToken
      } while (nextPageToken)

      // Qué keys pedidos no volvieron (no existen o sin permiso de lectura).
      const notFound = keys.filter(k => !(k in statuses))

      const payload = { statuses, papDates, details, notFound }
      if (invalid.length) payload.invalid = invalid
      if (warnings.length) payload.warnings = warnings
      // Modo diagnóstico: info extra para entender por qué no vuelven estados.
      if (debug) {
        payload.debug = {
          jql,
          searchUrl,
          keysEnviados: keys.length,
          issuesDevueltos: totalIssues,
          baseUrlConfigurada: baseUrl,
          emailConfigurado: email // solo el email; el token NUNCA se expone
        }
      }
      return json(200, payload)
    } catch (err) {
      context.error('Error llamando a Jira:', err)
      return json(502, { error: 'No se pudo contactar con Jira. Inténtalo de nuevo más tarde.' })
    }
  }
})

function json(status, body) {
  return {
    status,
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body)
  }
}

async function safeText(res) {
  try {
    return (await res.text()).slice(0, 500)
  } catch {
    return '(sin cuerpo)'
  }
}

// Intenta parsear un texto como JSON (los errores de Jira vienen en JSON con
// errorMessages); si no se puede, devuelve el texto tal cual.
function safeJson(text) {
  try {
    return JSON.parse(text)
  } catch {
    return text
  }
}

import React, { useEffect, useMemo, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import * as XLSX from 'xlsx'
import './styles.css'

type RawRow = Record<string, unknown>

type Status =
  | 'produccion'
  | 'listo-pap'
  | 'certificado'
  | 'piloto'
  | 'testing'
  | 'desarrollo'
  | 'por-aprobar'
  | 'planificado'
  | 'refinamiento'
  | 'listo-refinar'
  | 'ean-listo'
  | 'definicion'
  | 'validacion-estrategia'
  | 'control'
  | 'idea'
  | 'cancelado'
  | 'sin-estado'

type PhaseKey = 'refinamiento' | 'desarrollo' | 'testing' | 'pap' | 'encendido'

type Phase = {
  key: PhaseKey
  label: string
  start: Date
  end: Date
  // true cuando la celda tenía un rango real (inicio distinto de fin)
  isRange: boolean
}

// Datos de Jira de un proyecto (fechas como texto crudo "aaaa-mm-dd").
type JiraDetail = {
  summary: string
  refStart: string; refEnd: string
  devStart: string; devEnd: string
  certStart: string; certEnd: string
  pap: string
}
type Project = {
  key: string
  id: string        // código del proyecto padre (primera línea de la celda Proyecto)
  childId: string   // código del proyecto hijo (segunda línea), vacío si no hay
  name: string
  application: string
  status: Status
  statusLabel: string
  statusJira: string
  papJira: string   // fecha de PaP declarada en Jira (customfield_15056), texto crudo
  jira: JiraDetail | null  // datos extra traídos de Jira (nombre y fechas por fase)
  platform: string  // columna APP del Excel (Dito, Pacifyc, ...), vacío si no hay
  noName: boolean   // true si el Excel no traía nombre para el proyecto
  jiraFill?: 'fechas' | 'nombre' | 'ambos'  // qué datos se completaron desde Jira (solo Roadmap)
  stage: string
  responsible: string
  devTeam: string
  components: string
  direction: string
  comment: string   // texto de la columna COMENTARIO (vacío si no hay)
  start: Date | null
  end: Date | null
  pap: Date | null
  rollbacks: { date: Date; label: string }[]  // PaP previos revertidos (RB)
  phases: Phase[]
}

const PHASE_LABELS: Record<PhaseKey, string> = {
  refinamiento: 'Refinamiento',
  desarrollo: 'Desarrollo',
  testing: 'Testing',
  pap: 'PaP',
  encendido: 'Encendido'
}

// Meses cubiertos por el timeline: Septiembre 2026 .. Abril 2027.
const MONTHS = ['Septiembre', 'Octubre', 'Noviembre', 'Diciembre', 'Enero', 'Febrero', 'Marzo', 'Abril']
// Año de cada mes, para el encabezado (2026 -> 2027).
const MONTH_YEARS = [2026, 2026, 2026, 2026, 2027, 2027, 2027, 2027]
// Primer mes del timeline (índice JS, relativo a CURRENT_YEAR): Septiembre(8)
const FIRST_MONTH = 8
const MONTH_COUNT = MONTHS.length
// Mes al que se desplaza el timeline por defecto al cargar (índice JS): Noviembre.
// Septiembre-Octubre siguen accesibles al scrollear a la izquierda.
const DEFAULT_SCROLL_MONTH = 10

const HEADER_ALIASES: Record<string, string[]> = {
  id: ['proyecto', 'id', 'codigo', 'código', 'project id', 'project'],
  name: ['titulo', 'título', 'nombre', 'project name', 'descripcion', 'descripción'],
  application: ['aplicacion', 'aplicación', 'canal', 'application'],
  status: ['estado', 'status'],
  statusJira: ['estado_jira', 'estado jira', 'estadojira', 'jira'],
  responsible: ['responsable', 'owner', 'líder', 'lider'],
  devTeam: ['resp. nttdata', 'resp nttdata', 'nttdata', 'desarrollador', 'desarrolladores', 'equipo'],
  components: ['componentes impactados', 'componentes', 'components'],
  direction: ['direccion', 'dirección', 'area', 'área'],
  refinement: ['refinamiento', 'refinement'],
  development: ['desarrollo', 'development', 'dev'],
  testing: ['testing', 'certificacion', 'certificación', 'qa'],
  // PaP oficial = PaP3. PaP1/PaP2 son PaP previos revertidos (rollback).
  pap: ['pap3', 'pap 3'],
  pap1: ['pap1', 'pap 1'],
  pap2: ['pap2', 'pap 2'],
  // Encendido: hito puntual posterior al PaP (se muestra como punto verde).
  encendido: ['encendido', 'encendido produccion', 'go live', 'golive'],
  comment: ['comentario', 'comentarios', 'comment', 'observacion', 'observaciones', 'nota', 'notas']
}

const MONTH_NAMES: Record<string, number> = {
  enero: 0, febrero: 1, marzo: 2, abril: 3, mayo: 4, junio: 5,
  julio: 6, agosto: 7, septiembre: 8, setiembre: 8, octubre: 9,
  noviembre: 10, diciembre: 11
}
const CURRENT_YEAR = 2026

function normalize(s: string) {
  return s.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim()
}

// Normaliza un issue key de Jira para comparar/consultar: quita TODOS los
// espacios internos ("REQI -876" -> "REQI-876") y pasa a mayúsculas. Debe
// coincidir con la sanitización que hace el backend (api/jira-status).
function jiraKey(s: string) {
  return s.replace(/\s+/g, '').toUpperCase()
}

function findColumn(headers: string[], aliases: string[]) {
  const normalized = headers.map(normalize)
  const normAliases = aliases.map(normalize)
  // 1) Coincidencia exacta (prioritaria): evita que "estado" capture "estado_jira"
  //    o viceversa cuando ambos existen como columnas.
  for (const alias of normAliases) {
    const i = normalized.findIndex(h => h === alias)
    if (i >= 0) return headers[i]
  }
  // 2) Coincidencia parcial (fallback) para variantes de nombre.
  for (const alias of normAliases) {
    const i = normalized.findIndex(h => h.includes(alias) || alias.includes(h))
    if (i >= 0) return headers[i]
  }
  return undefined
}

// Interpreta un valor de celda como una única fecha. Soporta:
// - Fechas reales de Excel (Date) o números seriales
// - "dd/mm" o "dd/mm/aaaa" (usa año actual si falta)
// - "dd-mm"
// - Nombres de mes ("Julio", "Agosto") -> día 1 de ese mes
// Devuelve null para "TBD", vacío o no reconocible.
// Las fechas sin año (o que Excel completó con 2026) de enero a mayo pertenecen
// al ciclo siguiente: el roadmap arranca en septiembre de CURRENT_YEAR.
function fixYear(d: Date | null): Date | null {
  if (d && d.getFullYear() === CURRENT_YEAR && d.getMonth() <= 4) {
    return new Date(CURRENT_YEAR + 1, d.getMonth(), d.getDate())
  }
  return d
}
function parseSingleDate(value: unknown): Date | null {
  return fixYear(parseSingleDateRaw(value))
}
function parseSingleDateRaw(value: unknown): Date | null {
  if (value instanceof Date && !isNaN(value.getTime())) {
    // Excel con cellDates puede introducir desfase de zona horaria; normalizamos
    // usando componentes UTC para quedarnos con el día calendario correcto.
    return new Date(value.getUTCFullYear(), value.getUTCMonth(), value.getUTCDate())
  }
  if (typeof value === 'number' && isFinite(value)) {
    const d = XLSX.SSF.parse_date_code(value)
    if (d) return new Date(d.y, d.m - 1, d.d)
  }
  if (typeof value !== 'string') return null

  const s = value.trim()
  if (!s || /^(tbd|na|n\/a)$/i.test(s) || s === '-') return null

  // Nombre de mes suelto -> día 1
  const monthOnly = MONTH_NAMES[normalize(s)]
  if (monthOnly !== undefined) return new Date(CURRENT_YEAR, monthOnly, 1)

  // ISO aaaa-mm-dd
  const isoMatch = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/)
  if (isoMatch) {
    return new Date(Number(isoMatch[1]), Number(isoMatch[2]) - 1, Number(isoMatch[3]))
  }

  // dd/mm o dd-mm (con año opcional)
  const dm = s.match(/^(\d{1,2})[-/](\d{1,2})(?:[-/](\d{2,4}))?$/)
  if (dm) {
    const day = Number(dm[1])
    const month = Number(dm[2]) - 1
    const year = dm[3] ? (dm[3].length === 2 ? 2000 + Number(dm[3]) : Number(dm[3])) : CURRENT_YEAR
    const d = new Date(year, month, day)
    if (!isNaN(d.getTime())) return d
  }

  const fallback = new Date(s)
  return isNaN(fallback.getTime()) ? null : fallback
}

// Interpreta una celda que puede ser una fecha única o un rango
// "dd/mm - dd/mm" / "16-10 - 01/11". Devuelve inicio y fin.
function parseDateCell(value: unknown): { start: Date | null; end: Date | null } {
  if (typeof value === 'string') {
    const parts = value.split(/\s*[–-]\s*(?=\d{1,2}[\/-]\d{1,2})/)
    if (parts.length >= 2) {
      const start = parseSingleDate(parts[0])
      const end = parseSingleDate(parts[parts.length - 1])
      if (start || end) return { start: start ?? end, end: end ?? start }
    }
  }
  const single = parseSingleDate(value)
  return { start: single, end: single }
}

// Compatibilidad: fecha única (usada para hitos)
function parseDate(value: unknown): Date | null {
  return parseSingleDate(value)
}

function formatDate(d: Date | null) {
  return d ? d.toLocaleDateString('es-PE', { day: '2-digit', month: '2-digit' }) : ''
}

const STATUS_LABELS: Record<Status, string> = {
  produccion: 'Producción',
  'listo-pap': 'Listo para PaP',
  certificado: 'Certificado',
  piloto: 'Piloto',
  testing: 'Testing',
  desarrollo: 'Desarrollo',
  'por-aprobar': 'Por aprobar',
  planificado: 'Planificado',
  refinamiento: 'Refinamiento',
  'listo-refinar': 'Listo para refinar',
  'ean-listo': 'EAN Listo',
  definicion: 'Definición',
  'validacion-estrategia': 'Validación estrategia',
  control: 'Aprobación control',
  idea: 'Idea',
  cancelado: 'Cancelado',
  'sin-estado': 'Sin estado'
}

function statusFrom(value: unknown): Status {
  const s = normalize(String(value ?? ''))
  if (!s) return 'sin-estado'
  // "Listo para PaP" es previo a producción: debe evaluarse ANTES de la regla de
  // Producción, que captura cualquier texto con "pap".
  if (s.includes('listo') && s.includes('pap')) return 'listo-pap'
  if (s.includes('produccion') || s.includes('entregado') || s.includes('pap')) return 'produccion'
  if (s.includes('piloto') || s.includes('pilot')) return 'piloto'
  // "Certificado" (ya certificado) es un estado propio; "certificación" en curso
  // sigue contando como Testing.
  if (s.includes('certificado')) return 'certificado'
  if (s.includes('testing') || s.includes('certificac') || s.includes('qa')) return 'testing'
  if (s.includes('desarrollo')) return 'desarrollo'
  // "Aprobación control" / "Control" es un estado propio: debe evaluarse ANTES
  // que "por aprobar", porque contiene la palabra "aprobación".
  if (s.includes('control')) return 'control'
  if (s.includes('por aprobar') || s.includes('aprobacion') || s.includes('aprobación')) return 'por-aprobar'
  if (s.includes('validacion') || s.includes('estrategia')) return 'validacion-estrategia'
  if (s.includes('idea')) return 'idea'
  if (s.includes('listo para refinar') || s.includes('listo refinar')) return 'listo-refinar'
  if (s.includes('ean')) return 'ean-listo'
  if (s.includes('planificado') || s.includes('planeado')) return 'planificado'
  if (s.includes('refinamiento')) return 'refinamiento'
  if (s.includes('definicion') || s.includes('definición')) return 'definicion'
  if (s.includes('cancelado') || s.includes('cancel')) return 'cancelado'
  return 'sin-estado'
}

function cell(row: RawRow, col: string | undefined): unknown {
  return col ? row[col] : undefined
}

function text(row: RawRow, col: string | undefined, fallback = ''): string {
  const v = cell(row, col)
  const s = v == null ? '' : String(v).replace(/\r\n|\r|\n/g, ' ').trim()
  return s || fallback
}

// Como text(), pero descarta marcadores de "sin valor" como "NA" o "N/A".
function optionalText(row: RawRow, col: string | undefined): string {
  const s = text(row, col)
  return /^(na|n\/a)$/i.test(s) ? '' : s
}

// Devuelve las líneas no vacías de una celda (preserva los saltos de línea).
// Se usa para la columna Proyecto: padre en la 1ª línea, hijo en la 2ª.
function textLines(row: RawRow, col: string | undefined): string[] {
  const v = cell(row, col)
  if (v == null) return []
  return String(v).split(/\r\n|\r|\n/).map(s => s.trim()).filter(Boolean)
}

function excelToProjects(rows: RawRow[]): Project[] {
  if (!rows.length) return []
  const headers = Object.keys(rows[0])
  const cols = Object.fromEntries(
    Object.entries(HEADER_ALIASES).map(([key, aliases]) => [key, findColumn(headers, aliases)])
  ) as Record<string, string | undefined>

  // Columna APP (Dito, Pacifyc...): solo coincidencia exacta del encabezado.
  const platformCol = headers.find(h => normalize(h) === 'app')
  return rows
    .filter(row => text(row, cols.id) || text(row, cols.name))
    .map((row, index) => {
      const cells: { key: PhaseKey; range: { start: Date | null; end: Date | null } }[] = [
        { key: 'refinamiento', range: parseDateCell(cell(row, cols.refinement)) },
        { key: 'desarrollo', range: parseDateCell(cell(row, cols.development)) },
        { key: 'testing', range: parseDateCell(cell(row, cols.testing)) },
        // PaP oficial = PaP3
        { key: 'pap', range: parseDateCell(cell(row, cols.pap)) },
        // Encendido: hito puntual (punto verde) posterior al PaP.
        { key: 'encendido', range: parseDateCell(cell(row, cols.encendido)) }
      ]

      // Rollback: PaP3 es el PaP oficial. Cada PaP previo con fecha es un rollback:
      //   PaP2 lleno            -> 1 rollback (en PaP2)
      //   PaP1 y PaP2 llenos    -> 2 rollbacks (en PaP1 y PaP2)
      const pap1Date = parseSingleDate(cell(row, cols.pap1))
      const pap2Date = parseSingleDate(cell(row, cols.pap2))
      const rollbacks = [
        pap1Date && { date: pap1Date, label: 'PaP1' },
        pap2Date && { date: pap2Date, label: 'PaP2' }
      ].filter((r): r is { date: Date; label: string } => !!r)

      // Cada etapa con fecha se convierte en una fase con inicio y fin.
      // Si la celda trae un rango real (inicio distinto de fin) se marca isRange.
      const phases: Phase[] = cells
        .filter(c => c.range.start || c.range.end)
        .map(c => {
          const s = c.range.start ?? c.range.end!
          const e = c.range.end ?? c.range.start!
          // PaP y Encendido son siempre fecha única: se muestran como punto, nunca como rango.
          if (c.key === 'pap' || c.key === 'encendido') {
            return { key: c.key, label: PHASE_LABELS[c.key], start: s, end: s, isRange: false }
          }
          const [start, end] = s <= e ? [s, e] : [e, s]
          return { key: c.key, label: PHASE_LABELS[c.key], start, end, isRange: start.getTime() !== end.getTime() }
        })

      const pap = cells[3].range
      const papDate = pap.start ?? pap.end ?? null

      // Rango total del proyecto: primera y última fecha entre fases y rollbacks.
      const allDates = [...phases.flatMap(ph => [ph.start, ph.end]), ...rollbacks.map(r => r.date)].sort((a, b) => a.getTime() - b.getTime())
      const start = allDates[0] ?? null
      const end = allDates[allDates.length - 1] ?? null

      const statusRaw = text(row, cols.status)
      const status = statusFrom(statusRaw)

      // La celda Proyecto puede traer padre e hijo en líneas separadas.
      const idLines = textLines(row, cols.id)
      const parentId = idLines[0] || `PROY-${index + 1}`
      const childId = idLines.slice(1).join(' ')

      return {
        key: `row-${index}-${parentId}-${childId}`,
        id: parentId,
        childId,
        name: text(row, cols.name, `Proyecto ${index + 1}`),
        application: text(row, cols.application, '—'),
        status,
        statusLabel: statusRaw || STATUS_LABELS[status],
        statusJira: optionalText(row, cols.statusJira),
        papJira: '',
        jira: null,
        platform: platformCol ? text(row, platformCol) : '',
        noName: !text(row, cols.name),
        stage: statusRaw || STATUS_LABELS[status],
        responsible: text(row, cols.responsible, '—'),
        devTeam: optionalText(row, cols.devTeam),
        components: text(row, cols.components, '—'),
        direction: text(row, cols.direction, '—'),
        comment: optionalText(row, cols.comment),
        start,
        end,
        pap: papDate,
        rollbacks,
        phases
      }
    })
}

// Parsea un archivo Excel (como ArrayBuffer) y devuelve los proyectos.
// Reutilizado tanto por la carga automática desde el repo como por la carga manual.
function projectsFromBuffer(data: ArrayBuffer): Project[] {
  const workbook = XLSX.read(data, { type: 'array', cellDates: true })
  const sheet = workbook.Sheets[workbook.SheetNames[0]]
  const rows = XLSX.utils.sheet_to_json<RawRow>(sheet, { defval: '' })
  const parsed = excelToProjects(rows)
  if (!parsed.length) throw new Error('No se encontraron filas de datos.')
  return parsed
}

function sampleProjects(): Project[] {
  const d = (s: string) => parseDate(s)!
  // Una etapa puede ser una fecha "2026-07-01" (punto) o un rango "inicio|fin".
  const phase = (key: PhaseKey, spec: string | null): Phase | null => {
    if (!spec) return null
    const [a, b] = spec.split('|')
    // PaP y Encendido son siempre fecha única (punto), aunque se pase un rango.
    const s = d(a), e = (key === 'pap' || key === 'encendido') ? s : (b ? d(b) : s)
    return { key, label: PHASE_LABELS[key], start: s, end: e, isRange: s.getTime() !== e.getTime() }
  }
  const mk = (
    id: string, name: string, application: string, status: Status, responsible: string, devTeam: string, direction: string,
    refine: string | null, dev: string | null, test: string | null, pap: string | null, enc: string | null = null
  ): Project => {
    const phases = [
      phase('refinamiento', refine),
      phase('desarrollo', dev),
      phase('testing', test),
      phase('pap', pap),
      phase('encendido', enc)
    ].filter(Boolean) as Phase[]
    const dates = phases.flatMap(ph => [ph.start, ph.end]).sort((a, b) => a.getTime() - b.getTime())
    return {
      key: id, id, childId: '', name, application, status, statusLabel: STATUS_LABELS[status],
      statusJira: '', papJira: '', jira: null, platform: 'Dito', noName: false, stage: STATUS_LABELS[status], responsible, devTeam, components: '—', direction,
      comment: id === 'PROI-392' ? 'Dependencia con OCP, servicio Document' : '',
      start: dates[0] ?? null, end: dates[dates.length - 1] ?? null,
      pap: pap ? d(pap.split('|')[0]) : null, rollbacks: [], phases
    }
  }
  return [
    mk('PROI-392', 'Subsanación de huelas Fase 3 - Regeneración de contratos', 'Web', 'testing', 'Diego H.', 'Roberto V.', 'Regulatorio', null, '2026-06-02|2026-06-30', '2026-07-03|2026-07-20', '2026-10-15', '2026-10-29'),
    mk('PROI-424', 'Dito - Proceso de subsanación Inconsistencia de Materiales', 'Web', 'testing', 'Diego H.', '', 'Regulatorio', null, '2026-07-06|2026-08-10', '2026-08-21|2026-09-05', '2026-10-15', '2026-10-22'),
    mk('PROI-703', 'Transformación del Modelo de Apellidos del Contacto', 'App', 'desarrollo', 'Juan Pablo', 'Roberto V / Bryan', 'Regulatorio', '2026-06-20|2026-06-30', '2026-07-01|2026-07-14', '2026-07-15|2026-08-05', '2026-10-08'),
    mk('PROI-511', 'Segmentación B2C única para herramientas - Parte2', 'App', 'testing', 'Miguel Pacheco', '', 'Negocio', null, '2026-07-01|2026-08-31', '2026-09-15|2026-09-21', '2026-09-24'),
    mk('PROI-723', 'Venta de eSIM Retail Dito', 'Web', 'testing', 'Joel T.', 'Roberto V.', 'Negocio', null, '2026-07-01|2026-08-31', '2026-09-15|2026-09-21', '2026-09-24'),
    mk('PROI-800', 'Proyecto de definición pendiente', 'Backend', 'definicion', 'Por asignar', '', 'Negocio', null, null, null, '2026-09-24'),
    mk('PROI-801', 'Iniciativa en refinamiento', 'Backend', 'refinamiento', 'Por asignar', '', 'Tecnologia', '2026-10-09|2026-10-16', null, null, null)
  ]
}

// Posición horizontal 0..1 dentro del timeline (Septiembre..Abril) para una fecha.
function timelinePosition(date: Date): number {
  const monthsFromStart = (date.getFullYear() - CURRENT_YEAR) * 12 + (date.getMonth() - FIRST_MONTH)
  const dayFraction = (date.getDate() - 1) / 31
  const pos = (monthsFromStart + dayFraction) / MONTH_COUNT
  return Math.max(0, Math.min(1, pos))
}

type Tab = 'roadmap' | 'comparacion'
type SortMode = 'none' | 'pap-asc' | 'pap-desc'
const ALL_APPS = '__all__'
const ALL_PLATFORMS = '__all_platforms__'
const ALL_RESP = '__all_resp__'
const ALL_DIR = '__all_dir__'

// Orden en que se muestran los chips-filtro de estado (de más avanzado a backlog).
const STATUS_ORDER: Status[] = [
  'produccion', 'listo-pap', 'piloto', 'certificado', 'testing', 'desarrollo', 'control', 'por-aprobar',
  'planificado', 'refinamiento', 'listo-refinar', 'ean-listo',
  'validacion-estrategia', 'definicion', 'idea', 'cancelado', 'sin-estado'
]

// Clase CSS corta por estado (para color del chip, punto y fila).
function statusKey(status: Status): string {
  return status
}

// Clave de dirección normalizada, para asignar color de forma estable aunque el
// texto venga con acentos o mayúsculas distintas.
function directionKey(direction: string): string {
  const d = normalize(direction)
  if (d.includes('regulator')) return 'regulatorio'
  if (d.includes('negocio')) return 'negocio'
  if (d.includes('tecnolog')) return 'tecnologia'
  return d || 'sin'
}


// Excel versionado en el repo (carpeta public/). Para actualizar los datos que
// ve todo el mundo, reemplaza este archivo y vuelve a desplegar.
const DEFAULT_FILE = 'matriz_backlog.xlsx'

function App() {
  const [projects, setProjects] = useState<Project[]>(sampleProjects())
  const [fileName, setFileName] = useState('Ejemplo')
  const [updatedAt, setUpdatedAt] = useState<Date | null>(null) // última actualización del Excel
  const [error, setError] = useState('')
  const [appFilter, setAppFilter] = useState<string>(ALL_APPS)
  const [platformFilter, setPlatformFilter] = useState<string>(ALL_PLATFORMS) // filtro por columna APP
  const [responsibleFilter, setResponsibleFilter] = useState<string>(ALL_RESP)
  const [directionFilter, setDirectionFilter] = useState<string>(ALL_DIR)
  // Filtro de estado multi-selección: conjunto de estados activos (vacío = todos).
  const [statusSel, setStatusSel] = useState<Set<Status>>(new Set())
  const [query, setQuery] = useState('') // búsqueda por código/nombre de proyecto
  const [sortMode, setSortMode] = useState<SortMode>('none')
  // Estado de la sincronización con Jira (vía la Azure Function /api/jira-status).
  const [jiraSyncing, setJiraSyncing] = useState(false)
  const [jiraMsg, setJiraMsg] = useState('') // mensaje de resultado de la última sync
  // Proyecto cuyo comentario se muestra en el modal (null = modal cerrado).
  const [commentOf, setCommentOf] = useState<Project | null>(null)
  // Vista activa: el roadmap (Gantt) o la tabla de comparación Excel vs Jira.
  // Ambas comparten los mismos datos y los mismos botones de Cargar/Sincronizar.
  const [tab, setTab] = useState<Tab>('roadmap')
  const [monthWidth, setMonthWidth] = useState(200) // px por mes (zoom del timeline)
  const inputRef = useRef<HTMLInputElement>(null)
  const scrollRef = useRef<HTMLDivElement>(null)

  const MIN_ZOOM = 120, MAX_ZOOM = 420, ZOOM_STEP = 60
  const zoomIn = () => setMonthWidth(w => Math.min(MAX_ZOOM, w + ZOOM_STEP))
  const zoomOut = () => setMonthWidth(w => Math.max(MIN_ZOOM, w - ZOOM_STEP))

  // Aplicaciones únicas presentes en los datos, para poblar el selector.
  const applications = useMemo(
    () => Array.from(new Set(projects.map(p => p.application).filter(a => a && a !== '—'))).sort(),
    [projects]
  )

  // Responsables únicos presentes en los datos, para poblar el selector.
  const responsibles = useMemo(
    () => Array.from(new Set(projects.map(p => p.responsible).filter(r => r && r !== '—'))).sort(),
    [projects]
  )

  // Direcciones únicas presentes en los datos, para poblar el selector.
  const directions = useMemo(
    () => Array.from(new Set(projects.map(p => p.direction).filter(d => d && d !== '—'))).sort(),
    [projects]
  )

  // Valores únicos de la columna APP (Dito, Pacifyc...) para el selector.
  const platforms = useMemo(
    () => Array.from(new Set(projects.map(p => p.platform).filter(Boolean))).sort(),
    [projects]
  )
  // Proyectos filtrados por APP (se usa en ambas pestañas).
  const platformProjects = useMemo(
    () => platformFilter === ALL_PLATFORMS ? projects : projects.filter(p => p.platform === platformFilter),
    [projects, platformFilter]
  )
  // Para el Roadmap: los proyectos sin fechas (o sin nombre) en el Excel se
  // completan con los datos de Jira y se marcan con jiraFill.
  const roadmapProjects = useMemo(() => platformProjects.map(fillFromJira), [platformProjects])
  // Proyectos filtrados por aplicación, responsable, dirección y búsqueda
  // (código padre/hijo o nombre). NO incluye los filtros de estado ni dirección,
  // porque esos se muestran como botones-tarjeta con conteo y no deben filtrarse
  // a sí mismos.
  const baseList = useMemo(() => {
    const q = normalize(query.trim())
    return roadmapProjects.filter(p => {
      if (appFilter !== ALL_APPS && p.application !== appFilter) return false
      if (responsibleFilter !== ALL_RESP && p.responsible !== responsibleFilter) return false
      if (q && !normalize(`${p.id} ${p.childId} ${p.name}`).includes(q)) return false
      return true
    })
  }, [roadmapProjects, appFilter, responsibleFilter, query])

  // Proyectos visibles: base + filtro de estado + filtro de dirección + orden.
  const visibleProjects = useMemo(() => {
    let list = baseList.filter(p =>
      (statusSel.size === 0 || statusSel.has(p.status)) &&
      (directionFilter === ALL_DIR || p.direction === directionFilter)
    )
    if (sortMode !== 'none') {
      const dir = sortMode === 'pap-asc' ? 1 : -1
      list = [...list].sort((a, b) => {
        // Los proyectos sin fecha de PaP van siempre al final.
        if (!a.pap && !b.pap) return 0
        if (!a.pap) return 1
        if (!b.pap) return -1
        return (a.pap.getTime() - b.pap.getTime()) * dir
      })
    }
    return list
  }, [baseList, statusSel, directionFilter, sortMode])

  const isDirty = appFilter !== ALL_APPS || platformFilter !== ALL_PLATFORMS || responsibleFilter !== ALL_RESP || directionFilter !== ALL_DIR || statusSel.size > 0 || query.trim() !== '' || sortMode !== 'none' || monthWidth !== 200
  function resetView() {
    setAppFilter(ALL_APPS)
    setPlatformFilter(ALL_PLATFORMS)
    setResponsibleFilter(ALL_RESP)
    setDirectionFilter(ALL_DIR)
    setStatusSel(new Set())
    setQuery('')
    setSortMode('none')
    setMonthWidth(200)
  }

  // Alterna un estado en la selección múltiple (chip): lo añade o lo quita.
  function toggleStatus(st: Status) {
    setStatusSel(prev => {
      const next = new Set(prev)
      next.has(st) ? next.delete(st) : next.add(st)
      return next
    })
  }
  // Alterna el filtro de dirección desde su botón-tarjeta.
  function toggleDirection(dir: string) {
    setDirectionFilter(prev => prev === dir ? ALL_DIR : dir)
  }

  // Posición de la fecha de hoy dentro del timeline (0..1). Solo se muestra la
  // línea "hoy" si la fecha actual cae dentro del rango visible (Sep 2026–Abr 2027).
  const today = new Date()
  const todayRaw = (today.getFullYear() - CURRENT_YEAR) * 12 + (today.getMonth() - FIRST_MONTH) + (today.getDate() - 1) / 31
  const todayInRange = todayRaw >= 0 && todayRaw <= MONTH_COUNT
  const todayPct = (todayRaw / MONTH_COUNT) * 100

  // Conteo total sobre la base + filtro de dirección (sin el filtro de estado).
  const totalCount = useMemo(
    () => (directionFilter === ALL_DIR ? baseList : baseList.filter(p => p.direction === directionFilter)).length,
    [baseList, directionFilter]
  )

  // Chips de estado: solo los estados realmente presentes, con su conteo (sobre
  // la base + filtro de dirección, sin el propio filtro de estado).
  const statusChips = useMemo(() => {
    const list = directionFilter === ALL_DIR ? baseList : baseList.filter(p => p.direction === directionFilter)
    return STATUS_ORDER
      .map(st => ({ status: st, label: STATUS_LABELS[st], count: list.filter(p => p.status === st).length }))
      .filter(c => c.count > 0)
  }, [baseList, directionFilter])

  // Lista de estados realmente presentes (en orden), para el botón "Todos".
  const presentStatuses = useMemo(() => statusChips.map(c => c.status), [statusChips])
  // "Todos" está activo cuando están seleccionados todos los estados presentes.
  const allStatusesActive = presentStatuses.length > 0 && presentStatuses.every(st => statusSel.has(st))
  // Marca/desmarca todos los estados presentes de una vez.
  function selectAllStatuses() {
    setStatusSel(allStatusesActive ? new Set() : new Set(presentStatuses))
  }

  // Conteos por dirección: sobre la base + filtro de estado (sin el propio filtro
  // de dirección). Cada entrada alimenta un botón-tarjeta de dirección.
  const dirStats = useMemo(() => {
    const list = statusSel.size === 0 ? baseList : baseList.filter(p => statusSel.has(p.status))
    return directions.map(d => ({ name: d, count: list.filter(p => p.direction === d).length }))
  }, [baseList, statusSel, directions])

  async function handleFile(file: File) {
    setError('')
    try {
      const parsed = projectsFromBuffer(await file.arrayBuffer())
      setProjects(parsed)
      setFileName(file.name)
      // Para carga manual: fecha de última modificación del archivo elegido.
      setUpdatedAt(file.lastModified ? new Date(file.lastModified) : new Date())
      resetView()
    } catch (e) {
      setError(e instanceof Error ? e.message : 'No se pudo procesar el Excel.')
    }
  }

  // Sincroniza la columna "Estado Jira" con los estados reales de Jira.
  // Llama a la Azure Function /api/jira-status (que es la que habla con Jira de
  // forma segura: el token vive en el servidor, nunca en el navegador).
  // Usa el código padre (p.id) como issue key; si existe un código hijo (p.childId)
  // también se consulta, y su estado tiene prioridad para esa fila.
  async function syncWithJira() {
    setJiraMsg('')
    setError('')
    setJiraSyncing(true)
    try {
      // Reúne el issue key relevante por fila: el hijo si existe, si no el padre.
      // Es el mismo criterio con el que luego se rellena la columna Estado Jira,
      // así no consultamos códigos que no vamos a usar.
      // Normalizamos el código (quita espacios internos y pasa a mayúsculas) para
      // que "REQI -876" o "proi-392" del Excel hagan match con lo que devuelve Jira.
      const keys = Array.from(
        new Set(
          projects
            .map(p => jiraKey(p.childId || p.id))
            .filter(Boolean)
        )
      )
      if (keys.length === 0) {
        setJiraMsg('No hay códigos de proyecto para consultar en Jira.')
        return
      }

      const res = await fetch(`/api/jira-status?keys=${encodeURIComponent(keys.join(','))}`)
      const data = await res.json().catch(() => ({}))
      if (!res.ok) {
        throw new Error(data?.error || `El servidor respondió con error ${res.status}.`)
      }

      const statuses: Record<string, string> = data.statuses ?? {}
      const papDates: Record<string, string> = data.papDates ?? {}
      const details: Record<string, JiraDetail> = data.details ?? {}
      // Índices normalizados: clave de Jira normalizada -> estado / fecha de PaP.
      // Así el cruce con los códigos del Excel no falla por espacios o mayúsculas.
      const statusByKey = new Map<string, string>()
      for (const [k, v] of Object.entries(statuses)) statusByKey.set(jiraKey(k), v)
      const papByKey = new Map<string, string>()
      for (const [k, v] of Object.entries(papDates)) papByKey.set(jiraKey(k), v)

      const detailByKey = new Map<string, JiraDetail>()
      for (const [k, v] of Object.entries(details)) detailByKey.set(jiraKey(k), v)
      // Actualiza "Estado Jira" (statusJira) y "PaP Jira" (papJira) de cada proyecto.
      // Regla: si la fila tiene código hijo, se usa SIEMPRE el del hijo (si Jira no
      // lo devuelve, queda vacío; NO se cae al padre). Si no hay hijo, se usa el
      // único código presente (el padre). Vacío si Jira no responde.
      // Se calcula sobre la lista actual (no dentro del updater de React) para que
      // el contador de actualizados sea fiable.
      let updated = 0
      const next = projects.map(p => {
        const key = jiraKey(p.childId || p.id)  // el hijo manda cuando existe
        const statusJira = statusByKey.get(key) ?? ''
        const papJira = papByKey.get(key) ?? ''
        const jira = detailByKey.get(key) ?? null
        if (statusJira !== p.statusJira || papJira !== p.papJira || JSON.stringify(jira) !== JSON.stringify(p.jira)) {
          updated++
          return { ...p, statusJira, papJira, jira }
        }
        return p
      })
      setProjects(next)

      const notFound: string[] = data.notFound ?? []
      const parts = [`Jira sincronizado: ${updated} proyecto(s) actualizado(s).`]
      if (notFound.length) {
        parts.push(`${notFound.length} código(s) no encontrados en Jira: ${notFound.slice(0, 5).join(', ')}${notFound.length > 5 ? '…' : ''}.`)
      }
      setJiraMsg(parts.join(' '))
    } catch (e) {
      setError(e instanceof Error ? e.message : 'No se pudo sincronizar con Jira.')
    } finally {
      setJiraSyncing(false)
    }
  }

  // Al iniciar, carga automáticamente el Excel incluido en el repositorio
  // (public/matriz.xlsx) para que todos vean los mismos datos sin subir nada.
  useEffect(() => {
    let cancelled = false
    async function loadDefault() {
      try {
        const url = `${import.meta.env.BASE_URL}${DEFAULT_FILE}`
        const res = await fetch(url)
        if (!res.ok) throw new Error(`No se pudo leer ${DEFAULT_FILE} (HTTP ${res.status}).`)
        // Fecha de última actualización = Last-Modified del archivo en el servidor.
        const lastMod = res.headers.get('Last-Modified')
        const parsed = projectsFromBuffer(await res.arrayBuffer())
        if (!cancelled) {
          setProjects(parsed)
          setFileName(DEFAULT_FILE)
          setUpdatedAt(lastMod ? new Date(lastMod) : null)
        }
      } catch {
        // Si no existe el archivo del repo, se mantienen los datos de ejemplo.
        if (!cancelled) setFileName('Ejemplo')
      }
    }
    loadDefault()
    return () => { cancelled = true }
  }, [])

  // Desplaza el timeline hasta Septiembre por defecto (sin perder jun-ago, que
  // siguen accesibles al scrollear a la izquierda). Se reajusta con el zoom y
  // cuando cambian los datos cargados.
  useEffect(() => {
    const el = scrollRef.current
    if (!el) return
    // Lleva el inicio de Septiembre justo tras la columna Proyecto (sticky).
    // scrollLeft = ancho(Aplicación) + mesesDesdeInicio * anchoMes
    const styles = getComputedStyle(el.querySelector('.roadmap-inner') as HTMLElement)
    const left2 = parseFloat(styles.getPropertyValue('--left2')) || 0
    const monthOffset = DEFAULT_SCROLL_MONTH - FIRST_MONTH // meses desde el inicio del timeline
    const left = left2 + monthOffset * monthWidth
    el.scrollTo({ left, behavior: 'auto' })
  }, [monthWidth, fileName])

  const statusIcon: Record<Status, string> = {
    produccion: '✓', 'listo-pap': '▶', certificado: '☑', piloto: '✈', testing: '⚑', desarrollo: '▣', 'por-aprobar': '⏸',
    control: '⚙', planificado: '◷', refinamiento: '◔', 'listo-refinar': '◔', 'ean-listo': '◳',
    'validacion-estrategia': '◎', definicion: '○', idea: '💡', cancelado: '×', 'sin-estado': '—'
  }

  return (
    <div className="app">
      <header className="topbar">
        <div>
          <h1>ROADMAP PROYECTOS Y REQUERIMIENTOS</h1>
          <p>Generador automático desde Excel</p>
        </div>
        <div className="header-actions">
          <button className="upload" onClick={() => inputRef.current?.click()}>Cargar Excel</button>
          <button className="sync-jira" onClick={syncWithJira} disabled={jiraSyncing}>
            {jiraSyncing ? 'Sincronizando…' : 'Sincronizar con Jira'}
          </button>
        </div>
        <input ref={inputRef} hidden type="file" accept=".xlsx,.xls,.csv" onChange={e => e.target.files?.[0] && handleFile(e.target.files[0])} />
      </header>

      <nav className="tabs" role="tablist" aria-label="Vistas">
        <button
          type="button"
          role="tab"
          aria-selected={tab === 'roadmap'}
          className={`tab${tab === 'roadmap' ? ' active' : ''}`}
          onClick={() => setTab('roadmap')}
        >
          Roadmap
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={tab === 'comparacion'}
          className={`tab${tab === 'comparacion' ? ' active' : ''}`}
          onClick={() => setTab('comparacion')}
        >
          Seguimiento Jira
        </button>
      </nav>

      {error && <div className="error">{error}</div>}
      {jiraMsg && <div className="jira-msg">{jiraMsg}</div>}

      {tab === 'comparacion' && (
        <ComparisonView
          projects={platformProjects}
          totalCount={projects.length}
          platforms={platforms}
          platformFilter={platformFilter}
          onPlatformChange={setPlatformFilter}
          fileName={fileName}
          updatedAt={updatedAt}
        />
      )}

      {tab === 'roadmap' && (<>
      <section className="toolbar">
        <div className="file-pill">
          Datos: <strong>{fileName}</strong>
          {updatedAt && (
            <span className="updated-at">
              Actualizado al {updatedAt.toLocaleDateString('es-PE', { day: '2-digit', month: '2-digit', year: 'numeric' })}
              {' '}{updatedAt.toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit' })}
            </span>
          )}
        </div>

        <label className="control search">
          <span>Buscar proyecto</span>
          <div className="search-input">
            <input
              type="text"
              value={query}
              onChange={e => setQuery(e.target.value)}
              placeholder="Código o nombre…"
            />
            {query && <button type="button" className="clear" onClick={() => setQuery('')} aria-label="Limpiar búsqueda">×</button>}
          </div>
        </label>

        {platforms.length > 0 && (
          <label className="control">
            <span>APP</span>
            <select value={platformFilter} onChange={e => setPlatformFilter(e.target.value)}>
              <option value={ALL_PLATFORMS}>Todas</option>
              {platforms.map(a => <option key={a} value={a}>{a}</option>)}
            </select>
          </label>
        )}
        <label className="control">
          <span>Aplicación</span>
          <select value={appFilter} onChange={e => setAppFilter(e.target.value)}>
            <option value={ALL_APPS}>Todas</option>
            {applications.map(a => <option key={a} value={a}>{a}</option>)}
          </select>
        </label>

        <label className="control">
          <span>Responsable</span>
          <select value={responsibleFilter} onChange={e => setResponsibleFilter(e.target.value)}>
            <option value={ALL_RESP}>Todos</option>
            {responsibles.map(r => <option key={r} value={r}>{r}</option>)}
          </select>
        </label>



        <label className="control">
          <span>Ordenar por PaP</span>
          <select value={sortMode} onChange={e => setSortMode(e.target.value as SortMode)}>
            <option value="none">Sin ordenar</option>
            <option value="pap-asc">Más próximo primero</option>
            <option value="pap-desc">Más lejano primero</option>
          </select>
        </label>

        <div className="control zoom">
          <span>Zoom del timeline</span>
          <div className="zoom-buttons">
            <button onClick={zoomOut} disabled={monthWidth <= MIN_ZOOM} aria-label="Alejar">−</button>
            <button onClick={zoomIn} disabled={monthWidth >= MAX_ZOOM} aria-label="Acercar">+</button>
          </div>
        </div>

        <button className="reset" onClick={resetView} disabled={!isDirty}>Volver al inicio</button>

        <div className="count">{visibleProjects.length} de {projects.length}</div>
      </section>

      <section className="status-filters">
        <div className="total-chip" title="Total de proyectos">
          <b>{totalCount}</b> Proyectos
        </div>
        <button
          type="button"
          className={`chip chip-all${allStatusesActive ? ' active' : ''}`}
          onClick={selectAllStatuses}
        >
          Todos
        </button>
        {statusChips.map(c => (
          <button
            key={c.status}
            type="button"
            className={`chip chip-${statusKey(c.status)}${statusSel.has(c.status) ? ' active' : ''}`}
            onClick={() => toggleStatus(c.status)}
            aria-pressed={statusSel.has(c.status)}
          >
            <span className="chip-dot" />
            {c.label}
            <span className="chip-count">{c.count}</span>
          </button>
        ))}
      </section>

      {directions.length > 0 && (
        <section className="dir-filters">
          <span className="dir-filters-title">Dirección</span>
          <button
            type="button"
            className={`dir-btn dir-all${directionFilter === ALL_DIR ? ' active' : ''}`}
            onClick={() => setDirectionFilter(ALL_DIR)}
          >
            <b>{baseList.length}</b> Todas
          </button>
          {dirStats.map(d => (
            <button
              key={d.name}
              type="button"
              className={`dir-btn dir-${directionKey(d.name)}${directionFilter === d.name ? ' active' : ''}`}
              onClick={() => toggleDirection(d.name)}
            >
              <b>{d.count}</b> {d.name}
            </button>
          ))}
        </section>
      )}

      <main className="roadmap-card" style={{ '--month-w': `${monthWidth}px`, '--months': MONTH_COUNT } as React.CSSProperties}>
        <div className="roadmap-scroll" ref={scrollRef}>
          <div className="roadmap-inner">
            <div className="grid header-row">
              <div>Proyecto</div><div>Aplicación</div><div className="timeline-head"><div className="year" style={{ gridTemplateColumns: `repeat(${MONTH_COUNT}, 1fr)` }}>{[...new Set(MONTH_YEARS)].map(y => <span key={y} style={{ gridColumn: `span ${MONTH_YEARS.filter(v => v === y).length}` }}>{y}</span>)}</div><div className="months">{MONTHS.map(m => <span key={m}>{m}</span>)}</div></div>
              <div>Estado</div><div>Estado Jira</div><div>Responsable</div><div>Componentes</div>
            </div>

            {todayInRange && visibleProjects.length > 0 && (
              <div
                className="today-line"
                style={{ left: `calc(var(--left1) + var(--left2) + var(--timeline-w) * ${todayPct / 100})` } as React.CSSProperties}
                title={`Hoy: ${formatDate(today)}`}
              >
                <span className="today-label">Hoy</span>
              </div>
            )}

            {visibleProjects.length
              ? visibleProjects.map(p => <RoadmapRow key={p.key} p={p} statusIcon={statusIcon[p.status]} onComment={setCommentOf} />)
              : <div className="empty">No hay proyectos que coincidan con los filtros.</div>}
          </div>
        </div>

        {/* Leyenda fuera del scroll: informativa y fija, no se desplaza. */}
        <div className="legend">
          <strong>ETAPAS</strong>
          <span className="legend-item"><i className="seg phase-refinamiento" /> Refinamiento</span>
          <span className="legend-item"><i className="seg phase-desarrollo" /> Desarrollo</span>
          <span className="legend-item"><i className="seg phase-testing" /> Testing</span>
          <span className="legend-item"><i className="seg phase-pap" /> PaP</span>
          <span className="legend-item"><i className="seg phase-encendido" /> Encendido</span>
          <span className="legend-sep" />
          <span className="legend-item"><i className="rb-dot-legend" /> RB = Rollback (PaP revertido)</span>
          <span className="legend-sep" />
          <strong>DIRECCIÓN</strong>
          <span className="legend-item"><i className="dir-chip dir-regulatorio">Regulatorio</i></span>
          <span className="legend-item"><i className="dir-chip dir-negocio">Negocio</i></span>
          <span className="legend-item"><i className="dir-chip dir-tecnologia">Tecnología</i></span>
        </div>
      </main>
      </>)}

      {commentOf && <CommentModal project={commentOf} onClose={() => setCommentOf(null)} />}
    </div>
  )
}

// Formatea una fecha con año (dd/mm/aaaa) para la tabla de comparación.
function formatDateFull(d: Date | null) {
  return d ? d.toLocaleDateString('es-PE', { day: '2-digit', month: '2-digit', year: 'numeric' }) : ''
}

// Formatea la fecha de PaP que viene de Jira (customfield_15056). Normalmente
// llega como "2026-10-15" (o con hora). Se arma con los componentes del texto,
// sin pasar por zona horaria, para que no se corra un día. Si el valor no tiene
// forma de fecha, se muestra tal cual para no ocultar información.
function formatJiraDate(value: string) {
  if (!value) return ''
  const m = value.match(/^(\d{4})-(\d{2})-(\d{2})/)
  if (!m) return value
  return formatDateFull(new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])))
}

// Estados de Jira que se resaltan con color de alerta.
const ALERT_JIRA_STATUSES = ['evaluacion ti', 'refinamiento']
function isAlertStatus(st: string) {
  return ALERT_JIRA_STATUSES.includes(normalize(st))
}
// Rango de fechas de Jira "dd/mm/aaaa – dd/mm/aaaa" (o solo la que exista).
function formatJiraRange(start?: string, end?: string) {
  const a = formatJiraDate(start ?? '')
  const b = formatJiraDate(end ?? '')
  if (a && b) return `${a} – ${b}`
  return a || b || '—'
}
// Convierte "aaaa-mm-dd" (o con hora) en Date local, sin desfase de zona horaria.
function jiraDateToDate(value?: string): Date | null {
  const m = (value ?? '').match(/^(\d{4})-(\d{2})-(\d{2})/)
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null
}
// Arma un proyecto "de Jira" para el roadmap: nombre y etapas salen de Jira.
function toJiraRoadmapProject(p: Project): Project {
  const j = p.jira
  const range = (key: PhaseKey, a?: string, b?: string): Phase | null => {
    const x = jiraDateToDate(a), y = jiraDateToDate(b)
    if (!x && !y) return null
    const s0 = x ?? y!, e0 = y ?? x!
    const [start, end] = s0 <= e0 ? [s0, e0] : [e0, s0]
    return { key, label: PHASE_LABELS[key], start, end, isRange: start.getTime() !== end.getTime() }
  }
  const papDate = jiraDateToDate(p.papJira)
  const pap: Phase | null = papDate
    ? { key: 'pap', label: PHASE_LABELS.pap, start: papDate, end: papDate, isRange: false }
    : null
  const phases = [
    range('refinamiento', j?.refStart, j?.refEnd),
    range('desarrollo', j?.devStart, j?.devEnd),
    range('testing', j?.certStart, j?.certEnd),
    pap
  ].filter((x): x is Phase => !!x)
  const times = phases.flatMap(ph => [ph.start.getTime(), ph.end.getTime()]).sort((a, b) => a - b)
  return {
    ...p,
    name: j?.summary || p.name,
    comment: '',
    rollbacks: [],
    phases,
    start: times.length ? new Date(times[0]) : null,
    end: times.length ? new Date(times[times.length - 1]) : null,
    pap: papDate
  }
}
// Completa un proyecto del Excel con datos de Jira cuando le faltan: si no tiene
// ninguna fecha usa las de Jira, y si no tiene nombre usa el resumen de Jira.
// Marca jiraFill para mostrar el flag en el Roadmap. Sin datos de Jira (sin
// sincronizar o no encontrado) devuelve el proyecto sin cambios.
function fillFromJira(p: Project): Project {
  if (!p.jira) return p
  const needDates = p.phases.length === 0
  const needName = p.noName && !!p.jira.summary
  if (!needDates && !needName) return p
  const jp = toJiraRoadmapProject(p)
  const useDates = needDates && jp.phases.length > 0
  if (!useDates && !needName) return p
  return {
    ...p,
    name: needName ? p.jira.summary : p.name,
    phases: useDates ? jp.phases : p.phases,
    start: useDates ? jp.start : p.start,
    end: useDates ? jp.end : p.end,
    pap: useDates ? jp.pap : p.pap,
    jiraFill: useDates && needName ? 'ambos' : useDates ? 'fechas' : 'nombre'
  }
}
// Roadmap (Gantt) con las fechas de Jira. Misma estructura que la pestaña Roadmap.
function JiraRoadmap({ projects, monthWidth }: { projects: Project[]; monthWidth: number }) {
  const items = useMemo(() => projects.map(toJiraRoadmapProject), [projects])
  const today = new Date()
  const todayRaw = (today.getFullYear() - CURRENT_YEAR) * 12 + (today.getMonth() - FIRST_MONTH) + (today.getDate() - 1) / 31
  const todayInRange = todayRaw >= 0 && todayRaw <= MONTH_COUNT
  const todayPct = (todayRaw / MONTH_COUNT) * 100
  return (
    <main className="roadmap-card jira-board" style={{ '--month-w': `${monthWidth}px`, '--months': MONTH_COUNT } as React.CSSProperties}>
      <div className="roadmap-scroll">
        <div className="roadmap-inner">
          <div className="grid header-row">
            <div>Proyecto</div><div>Aplicación</div>
            <div className="timeline-head"><div className="year" style={{ gridTemplateColumns: `repeat(${MONTH_COUNT}, 1fr)` }}>{[...new Set(MONTH_YEARS)].map(y => <span key={y} style={{ gridColumn: `span ${MONTH_YEARS.filter(v => v === y).length}` }}>{y}</span>)}</div><div className="months">{MONTHS.map(m => <span key={m}>{m}</span>)}</div></div>
            <div>Estado</div><div>Estado Jira</div><div>Responsable</div><div>Componentes</div>
          </div>
          {todayInRange && items.length > 0 && (
            <div
              className="today-line"
              style={{ left: `calc(var(--left1) + var(--left2) + var(--timeline-w) * ${todayPct / 100})` } as React.CSSProperties}
              title={`Hoy: ${formatDate(today)}`}
            >
              <span className="today-label">Hoy</span>
            </div>
          )}
          {items.length
            ? items.map(p => <RoadmapRow key={p.key} p={p} statusIcon="" onComment={() => {}} />)
            : <div className="empty">No hay proyectos que coincidan con los filtros.</div>}
        </div>
      </div>
      <div className="legend">
        <strong>ETAPAS (JIRA)</strong>
        <span className="legend-item"><i className="seg phase-refinamiento" /> Refinamiento</span>
        <span className="legend-item"><i className="seg phase-desarrollo" /> Desarrollo</span>
        <span className="legend-item"><i className="seg phase-testing" /> Certificación</span>
        <span className="legend-item"><i className="seg phase-pap" /> PaP</span>
      </div>
    </main>
  )
}
// Vista aparte: compara lo que dice el Excel contra lo que declara Jira.
// Usa los mismos proyectos que el roadmap; los datos de Jira se llenan con el
// botón "Sincronizar con Jira" del encabezado.
function ComparisonView({ projects, totalCount, platforms, platformFilter, onPlatformChange, fileName, updatedAt }: {
  projects: Project[]
  totalCount: number
  platforms: string[]
  platformFilter: string
  onPlatformChange: (v: string) => void
  fileName: string
  updatedAt: Date | null
}) {
  const [query, setQuery] = useState('')
  // Estados de Jira seleccionados como filtro (vacío = todos).
  const [selected, setSelected] = useState<string[]>([])
  // Vista dentro de la pestaña: tabla de seguimiento o roadmap (Gantt) con fechas de Jira.
  const [view, setView] = useState<'tabla' | 'roadmap'>('tabla')
  const [monthWidth, setMonthWidth] = useState(200)
  // Estados distintos que trajo Jira, con su cantidad de proyectos.
  const statusOptions = useMemo(() => {
    const counts = new Map<string, number>()
    for (const p of projects) {
      if (p.statusJira) counts.set(p.statusJira, (counts.get(p.statusJira) ?? 0) + 1)
    }
    return Array.from(counts.entries()).sort((a, b) => a[0].localeCompare(b[0], 'es'))
  }, [projects])
  function toggleStatus(st: string) {
    setSelected(cur => cur.includes(st) ? cur.filter(x => x !== st) : [...cur, st])
  }
  const rows = useMemo(() => {
    const q = normalize(query.trim())
    return projects.filter(p =>
      (!q || normalize(`${p.id} ${p.childId} ${p.jira?.summary ?? ''} ${p.name}`).includes(q)) &&
      (selected.length === 0 || selected.includes(p.statusJira))
    )
  }, [projects, query, selected])

  // Si ningún proyecto tiene fecha de PaP de Jira todavía, falta sincronizar.
  const synced = projects.some(p => p.papJira)

  return (
    <section className="cmp">
      <div className="cmp-bar">
        <div className="file-pill">
          Datos: <strong>{fileName}</strong>
          {updatedAt && (
            <span className="updated-at">
              Actualizado al {updatedAt.toLocaleDateString('es-PE', { day: '2-digit', month: '2-digit', year: 'numeric' })}
              {' '}{updatedAt.toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit' })}
            </span>
          )}
        </div>
        <label className="control search">
          <span>Buscar proyecto</span>
          <div className="search-input">
            <input
              type="text"
              value={query}
              onChange={e => setQuery(e.target.value)}
              placeholder="Código o nombre…"
            />
            {query && <button type="button" className="clear" onClick={() => setQuery('')} aria-label="Limpiar búsqueda">×</button>}
          </div>
        </label>
        {platforms.length > 0 && (
          <label className="control">
            <span>APP</span>
            <select value={platformFilter} onChange={e => onPlatformChange(e.target.value)}>
              <option value={ALL_PLATFORMS}>Todas</option>
              {platforms.map(a => <option key={a} value={a}>{a}</option>)}
            </select>
          </label>
        )}
        {view === 'roadmap' && (
          <div className="control zoom">
            <span>Zoom del timeline</span>
            <div className="zoom-buttons">
              <button onClick={() => setMonthWidth(w => Math.max(120, w - 60))} disabled={monthWidth <= 120} aria-label="Alejar">−</button>
              <button onClick={() => setMonthWidth(w => Math.min(420, w + 60))} disabled={monthWidth >= 420} aria-label="Acercar">+</button>
            </div>
          </div>
        )}
        <div className="view-toggle" role="group" aria-label="Vista">
          <button type="button" className={view === 'tabla' ? 'active' : ''} aria-pressed={view === 'tabla'} onClick={() => setView('tabla')}>Tabla</button>
          <button type="button" className={view === 'roadmap' ? 'active' : ''} aria-pressed={view === 'roadmap'} onClick={() => setView('roadmap')}>Roadmap</button>
        </div>
        <div className="count">{rows.length} de {totalCount}</div>
      </div>

      {!synced && (
        <div className="cmp-hint">
          Aún no hay datos de Jira. Presiona <strong>Sincronizar con Jira</strong> para traer nombre, estado y fechas.
        </div>
      )}

      {statusOptions.length > 0 && (
        <div className="cmp-filters" role="group" aria-label="Filtrar por estado de Jira">
          <span className="cmp-filters-label">Estado Jira:</span>
          <button
            type="button"
            className={`cmp-chip${selected.length === 0 ? ' active' : ''}`}
            onClick={() => setSelected([])}
          >
            Todos <em>{projects.length}</em>
          </button>
          {statusOptions.map(([st, n]) => (
            <button
              key={st}
              type="button"
              className={`cmp-chip${selected.includes(st) ? ' active' : ''}${isAlertStatus(st) ? ' alert' : ''}`}
              aria-pressed={selected.includes(st)}
              onClick={() => toggleStatus(st)}
            >
              {st} <em>{n}</em>
            </button>
          ))}
        </div>
      )}
      {view === 'roadmap' ? <JiraRoadmap projects={rows} monthWidth={monthWidth} /> : (
      <div className="cmp-card">
        <table className="cmp-table">
          <thead>
            <tr>
              <th rowSpan={2} className="cmp-proj">Proyecto</th>
              <th colSpan={5} className="cmp-group cmp-group-jira">Jira</th>
              <th rowSpan={2}>Responsable</th>
            </tr>
            <tr>
              <th className="cmp-sub-jira">Estado</th>
              <th className="cmp-sub-jira">Refinamiento</th>
              <th className="cmp-sub-jira">Desarrollo</th>
              <th className="cmp-sub-jira">Certificación</th>
              <th className="cmp-sub-jira">Fecha PaP</th>
            </tr>
          </thead>
          <tbody>
            {rows.length ? rows.map(p => (
              <tr key={p.key}>
                <td className="cmp-proj">
                  <div className="project-ids">
                    <b>{p.id}</b>
                    {p.childId && <b className="child-id">{p.childId}</b>}
                  </div>
                  <span className="cmp-name">{p.jira?.summary || p.name}</span>
                </td>
                <td>
                  {p.statusJira
                    ? <span className={`jira-st${isAlertStatus(p.statusJira) ? ' alert' : ''}`}>{p.statusJira}</span>
                    : '—'}
                </td>
                <td>{formatJiraRange(p.jira?.refStart, p.jira?.refEnd)}</td>
                <td>{formatJiraRange(p.jira?.devStart, p.jira?.devEnd)}</td>
                <td>{formatJiraRange(p.jira?.certStart, p.jira?.certEnd)}</td>
                <td>{formatJiraDate(p.papJira) || '—'}</td>
                <td>{p.responsible}</td>
              </tr>
            )) : (
              <tr><td colSpan={7} className="empty">No hay proyectos que coincidan con la búsqueda.</td></tr>
            )}
          </tbody>
        </table>
      </div>
      )}
    </section>
  )
}

// Modal que muestra el comentario de un proyecto. Se cierra con la X, el botón,
// clic fuera o la tecla Escape.
function CommentModal({ project, onClose }: { project: Project; onClose: () => void }) {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') onClose() }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [onClose])

  return (
    <div className="modal-overlay" onClick={onClose} role="presentation">
      <div
        className="modal"
        onClick={e => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-labelledby="comment-modal-title"
      >
        <header className="modal-head">
          <h2 id="comment-modal-title">
            <span className="modal-warn" aria-hidden="true">!</span>
            Comentario — {project.id}{project.childId ? ` / ${project.childId}` : ''}
          </h2>
          <button className="modal-close" onClick={onClose} aria-label="Cerrar">×</button>
        </header>
        <p className="modal-project-name">{project.name}</p>
        <p className="modal-body">{project.comment}</p>
        <footer className="modal-foot">
          <button className="modal-ok" onClick={onClose}>Entendido</button>
        </footer>
      </div>
    </div>
  )
}

// Abreviatura corta de etapa para la etiqueta del segmento.
const PHASE_SHORT: Record<PhaseKey, string> = {
  refinamiento: 'Refin.', desarrollo: 'Desarrollo', testing: 'Testing', pap: 'PaP', encendido: 'Encendido'
}

function RoadmapRow({ p, statusIcon, onComment }: { p: Project, statusIcon:string, onComment: (p: Project) => void }) {
  const left = p.start ? timelinePosition(p.start) * 100 : 0
  const right = p.end ? timelinePosition(p.end) * 100 : 0
  const width = p.start && p.end ? Math.max(0.6, right - left) : 0

  // Cada fase se ubica en el timeline y se reparte en dos carriles (arriba/abajo)
  // alternando por orden, para que las etiquetas no se amontonen.
  const placed = p.phases
    .map((ph, i) => {
      const x1 = timelinePosition(ph.start) * 100
      const x2 = timelinePosition(ph.end) * 100
      return { ...ph, i, x1, x2, lane: i % 2 }
    })

  // Modificadores visuales de fila: cancelado se atenúa a gris; por aprobar se
  // atenúa parcialmente para señalar que no puede avanzar.
  const rowMod = (p.status === 'cancelado' ? ' row-cancelado'
    : p.status === 'por-aprobar' ? ' row-por-aprobar' : '') + (p.jiraFill ? ' row-jira' : '')

  return <div className={`grid data-row${rowMod}`}>
    <div className="project-cell">
      <div className="project-ids">
        <b>{p.id}</b>
        {p.childId && <b className="child-id">{p.childId}</b>}
        {p.jiraFill && (
          <span
            className="jira-flag"
            title={p.jiraFill === 'fechas' ? 'Las fechas salieron de Jira (el Excel no tiene fechas).'
              : p.jiraFill === 'nombre' ? 'El nombre salió de Jira (el Excel no tiene nombre).'
              : 'El nombre y las fechas salieron de Jira (el Excel no tiene esos datos).'}
          >
            Información de Jira
          </span>
        )}
        {p.comment && (
          <button
            type="button"
            className="comment-flag"
            onClick={() => onComment(p)}
            title="Este proyecto tiene un comentario. Clic para verlo."
            aria-label={`Ver comentario de ${p.id}`}
          >
            !
          </button>
        )}
      </div>
      <span>{p.name}</span>
      <div className="project-meta">
        {p.direction && p.direction !== '—' &&
          <span className={`dir-chip dir-${directionKey(p.direction)}`}>{p.direction}</span>}
        {p.devTeam && <small className="dev-team">Dev: {p.devTeam}</small>}
      </div>
    </div>
    <div className="app-cell">{p.application}</div>
    <div className="timeline">
      {p.start && p.end
        ? <div className="bar-base" style={{left:`${left}%`, width:`${width}%`}} />
        : <div className="dash" />}
      {/* Marcadores de rollback (RB): PaP previos revertidos (PaP1, PaP2), en rojo. */}
      {p.rollbacks.map((rb, i) => {
        const x = timelinePosition(rb.date) * 100
        return (
          <div className="rollback" key={`rb-${i}`} style={{left:`${x}%`}} title={`Rollback (${rb.label}): ${formatDate(rb.date)}`}>
            <em className="rb-date">{formatDate(rb.date)}</em>
            <span className="rb-dot" />
            <small className="rb-flag">RB</small>
          </div>
        )
      })}
      {placed.map(ph => {
        // Rango: segmento con ancho real. Punto (p.ej. PaP): ancho 0 -> un solo círculo.
        const w = ph.isRange ? Math.max(0.6, ph.x2 - ph.x1) : 0
        return (
          <div className={`phase phase-${ph.key} lane-${ph.lane} ${ph.isRange ? 'is-range' : 'is-point'}${(ph.key === 'pap' || ph.key === 'encendido') ? ' date-right' : ''}`} key={ph.i} style={{left:`${ph.x1}%`, width:`${w}%`}}>
            <em className="phase-start">{formatDate(ph.start)}</em>
            <span className="phase-seg" />
            {ph.isRange && <em className="phase-end">{formatDate(ph.end)}</em>}
            <small className="phase-label">{PHASE_SHORT[ph.key]}</small>
          </div>
        )
      })}
    </div>
    <div className={`status ${p.status}`} title={p.statusLabel}><i>{statusIcon}</i><span>{p.statusLabel}</span></div>
    <div className={`status-jira${isAlertStatus(p.statusJira) ? ' alert' : ''}`}>{p.statusJira || '—'}</div>
    <div className="responsible">{p.responsible}</div>
    <div className="components">{p.components}</div>
  </div>
}

createRoot(document.getElementById('root')!).render(<App />)

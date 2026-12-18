import { useCallback, useEffect, useMemo, useState } from 'react'
import { FieldType, type IBaseInfo, type IFieldMeta, type ITableMeta } from '@lark-base-open/js-sdk'
import * as XLSX from 'xlsx'
import {
  PREVIEW_FIELDS,
  PREVIEW_TABLES,
  isConfiguring,
  isPreview,
  listBases,
  listFieldsInBase,
  listTablesInBase,
  loadBoundBitable,
  readColumnDistinctValues,
  readConfig,
  saveConfig,
  type BitableContext,
  type OptionSource,
  type SavedMapping,
} from './appPlugin'
import './App.css'

type ParsedFile = {
  fileName: string
  sheetNames: string[]
  sheetName: string
  rows: unknown[][]
}

type RowResult = {
  index: number
  fields: Record<string, unknown>
  errors: string[]
}

const READ_ONLY_TYPES = new Set<number>([
  FieldType.AutoNumber,
  FieldType.Formula,
  FieldType.Lookup,
  FieldType.CreatedTime,
  FieldType.ModifiedTime,
  FieldType.CreatedUser,
  FieldType.ModifiedUser,
  FieldType.Attachment,
  FieldType.SingleLink,
  FieldType.DuplexLink,
  FieldType.GroupChat,
  FieldType.Location,
  FieldType.Barcode,
  FieldType.Object,
  FieldType.Denied,
  FieldType.NotSupport,
])

const TYPE_LABELS: Record<number, string> = {
  [FieldType.Text]: '文本',
  [FieldType.Number]: '数字',
  [FieldType.SingleSelect]: '单选',
  [FieldType.MultiSelect]: '多选',
  [FieldType.DateTime]: '日期',
  [FieldType.Checkbox]: '复选框',
  [FieldType.Phone]: '电话',
  [FieldType.Url]: '链接',
  [FieldType.Email]: '邮箱',
  [FieldType.Currency]: '货币',
  [FieldType.Progress]: '进度',
  [FieldType.Rating]: '评分',
}

const EMPTY_TEMPLATE: SavedMapping = {
  columns: {},
  fixedMode: {},
  fixedValues: {},
  sampleHeaders: [],
  optionSources: {},
}

function toText(value: unknown): string {
  if (value == null) return ''
  if (value instanceof Date) return value.toISOString().slice(0, 10)
  return String(value).trim()
}

function normalizeHeader(text: string) {
  return text.toLowerCase().replace(/[\s_\-()（）/\\.、，,]/g, '')
}

/** 首次上传文件时按列名自动匹配一次，用户仍可手动调整。 */
function autoMatchMapping(headers: string[], writableFields: IFieldMeta[]) {
  const next: Record<string, number | ''> = {}
  writableFields.forEach((field) => {
    const index = headers.findIndex((header) => normalizeHeader(header) === normalizeHeader(field.name))
    if (index >= 0) next[field.id] = index
  })
  return next
}

/**
 * 按管理员样例表头的列名，把模板的列索引对齐到本次上传文件的实际列顺序。
 * 这样操作同事上传的 Excel 即使列顺序不同，也能套用同一份模板。
 */
function applyTemplateColumns(
  template: SavedMapping,
  currentHeaders: string[],
  writableFields: IFieldMeta[],
) {
  const next: Record<string, number | ''> = {}
  writableFields.forEach((field) => {
    const column = template.columns[field.id]
    if (column === '' || column === undefined) return
    const sampleName = template.sampleHeaders[Number(column)]
    let index = -1
    if (sampleName) {
      index = currentHeaders.findIndex((header) => normalizeHeader(header) === normalizeHeader(sampleName))
    }
    // 找不到同名列时，退回原索引（列顺序完全一致的情况）。
    if (index < 0 && Number(column) < currentHeaders.length) index = Number(column)
    if (index >= 0) next[field.id] = index
  })
  return next
}

function findOption(options: { id: string; name: string }[] | undefined, value: string) {
  if (!options) return undefined
  const target = value.trim().toLowerCase()
  return options.find((option) => option.name.toLowerCase() === target || option.id.toLowerCase() === target)
}

function convertValue(raw: unknown, meta: IFieldMeta): { value?: unknown; error?: string } {
  const text = toText(raw)
  if (text === '') return {}

  switch (meta.type) {
    case FieldType.Text:
    case FieldType.Phone:
    case FieldType.Url:
    case FieldType.Email:
      return { value: text }

    case FieldType.Number:
    case FieldType.Currency:
    case FieldType.Progress:
    case FieldType.Rating: {
      const number = Number(text.replace(/,/g, ''))
      return Number.isFinite(number) ? { value: number } : { error: `“${text}”不是有效数字` }
    }

    case FieldType.DateTime: {
      if (raw instanceof Date && !Number.isNaN(raw.getTime())) return { value: raw.getTime() }
      const numeric = Number(text)
      if (Number.isFinite(numeric) && numeric > 20000 && numeric < 100000) {
        return { value: Math.round((numeric - 25569) * 86400 * 1000) }
      }
      const timestamp = Date.parse(text)
      return Number.isNaN(timestamp) ? { error: `“${text}”不是有效日期` } : { value: timestamp }
    }

    case FieldType.Checkbox: {
      const normalized = text.toLowerCase()
      if (['true', '1', 'yes', 'y', '是', '√'].includes(normalized)) return { value: true }
      if (['false', '0', 'no', 'n', '否'].includes(normalized)) return { value: false }
      return { error: `“${text}”无法识别为复选框值` }
    }

    case FieldType.SingleSelect: {
      const options = (meta.property as { options?: { id: string; name: string }[] } | undefined)?.options
      const option = findOption(options, text)
      return option
        ? { value: { id: option.id, text: option.name } }
        : { error: `选项“${text}”不存在，请先在多维表格中添加该选项` }
    }

    case FieldType.MultiSelect: {
      const options = (meta.property as { options?: { id: string; name: string }[] } | undefined)?.options
      const names = text.split(/[,，;；|]/).map((part) => part.trim()).filter(Boolean)
      const values: { id: string; text: string }[] = []
      for (const name of names) {
        const option = findOption(options, name)
        if (!option) return { error: `选项“${name}”不存在，请先在多维表格中添加该选项` }
        values.push({ id: option.id, text: option.name })
      }
      return { value: values }
    }

    default:
      return {}
  }
}

function displayValue(value: unknown): string {
  if (value == null) return ''
  if (typeof value === 'boolean') return value ? '是' : '否'
  if (Array.isArray(value)) return value.map((item) => displayValue(item)).join('、')
  if (typeof value === 'object') {
    const record = value as Record<string, unknown>
    if ('text' in record) return String(record.text)
    if ('name' in record) return String(record.name)
    return JSON.stringify(value)
  }
  if (typeof value === 'number' && value > 1e12) return new Date(value).toLocaleDateString()
  return String(value)
}

export default function App() {
  const preview = useMemo(() => isPreview(), [])
  // 本地预览可用 ?viewer=1 模拟操作同事只读模式，方便验证；线上完全由飞书状态决定。
  const forceViewer = useMemo(() => preview && typeof window !== 'undefined' && new URLSearchParams(window.location.search).get('viewer') === '1', [preview])
  // 管理员 = 编辑组件的配置态（或本地预览）；操作同事 = 普通打开的运行态。
  const [adminMode, setAdminMode] = useState(preview && !forceViewer)
  const [configuring, setConfiguring] = useState(true) // 首次添加：选 base/table

  const [bases, setBases] = useState<IBaseInfo[]>([])
  const [baseToken, setBaseToken] = useState('')
  const [tables, setTables] = useState<ITableMeta[]>(preview ? PREVIEW_TABLES : [])
  const [tableId, setTableId] = useState(preview ? 'demo' : '')
  const [fields, setFields] = useState<IFieldMeta[]>(preview ? PREVIEW_FIELDS : [])
  const [ctx, setCtx] = useState<BitableContext | null>(null)
  const [loadFailed, setLoadFailed] = useState(false)
  const [bindWarning, setBindWarning] = useState('')

  const [saving, setSaving] = useState(false)
  const [booted, setBooted] = useState(false)

  const [parsed, setParsed] = useState<ParsedFile | null>(null)
  const [headerRow, setHeaderRow] = useState(1)
  const [template, setTemplate] = useState<SavedMapping>(EMPTY_TEMPLATE)
  const [mapping, setMapping] = useState<Record<string, number | ''>>({})
  const [fixedMode, setFixedMode] = useState<Record<string, boolean>>({})
  const [fixedValues, setFixedValues] = useState<Record<string, string>>({})
  const [optionSources, setOptionSources] = useState<Record<string, OptionSource>>({})
  const [templateNotice, setTemplateNotice] = useState('')
  const [skipInvalid, setSkipInvalid] = useState(true)
  const [importing, setImporting] = useState(false)
  const [progress, setProgress] = useState({ done: 0, total: 0 })
  const [result, setResult] = useState('')
  const [error, setError] = useState('')

  // 启动时判断身份：配置态（管理员编辑组件）= 可改模板；运行态（同事打开）= 只读。
  useEffect(() => {
    let alive = true
    async function boot() {
      if (preview) {
        if (alive) {
          setAdminMode(!forceViewer)
          setConfiguring(false)
          setBooted(true)
        }
        return
      }

      let isAdmin = false
      try { isAdmin = isConfiguring() } catch { isAdmin = false }
      if (alive) setAdminMode(isAdmin)

      let saved: Awaited<ReturnType<typeof readConfig>> = null
      try { saved = await readConfig() } catch { saved = null }
      if (!alive) return

      if (saved) {
        setTableId(saved.tableId)
        setConfiguring(false)
        // 云端模板：所有人都读同一份；只有管理员能改。
        const loadedTemplate = saved.template ?? EMPTY_TEMPLATE
        setTemplate(loadedTemplate)
        setFixedMode(loadedTemplate.fixedMode)
        setFixedValues(loadedTemplate.fixedValues)
        setOptionSources(loadedTemplate.optionSources)
        try {
          const loaded = await loadBoundBitable(saved.tableId, saved.tableName)
          if (!alive) return
          setCtx(loaded)
          setTables(loaded.tables)
          setTableId(loaded.tableId)
          setFields(loaded.fields)
          setLoadFailed(false)
          setBindWarning('')
        } catch (caught) {
          if (!alive) return
          const message = caught instanceof Error ? caught.message : String(caught)
          setFields([])
          setLoadFailed(true)
          setError(message)
        }
        // 管理员编辑已保存组件时，也要加载多维表格列表——「从数据表选值」需要它。
        if (isAdmin) {
          try {
            const list = await listBases()
            if (alive) setBases(list)
          } catch {
            // 选项来源不可用时不影响主导入功能
          }
        }
      } else {
        // 首次添加组件：只有管理员能进来，列 base/table。
        setConfiguring(true)
        setAdminMode(true)
        try {
          const list = await listBases()
          if (alive) setBases(list)
        } catch (caught) {
          if (alive) setError(`读取多维表格列表失败：${caught instanceof Error ? caught.message : String(caught)}`)
        }
      }
      if (alive) setBooted(true)
    }
    void boot()
    return () => { alive = false }
  }, [preview, forceViewer])

  // 配置态：选定 base 后，用 config-only 的 workspace API 加载其数据表
  useEffect(() => {
    let alive = true
    async function loadTables() {
      if (preview || !configuring || !baseToken) return
      try {
        const list = await listTablesInBase(baseToken)
        if (!alive) return
        setTables(list)
        const nextId = list.some((t) => t.id === tableId) ? tableId : list[0]?.id ?? ''
        setTableId(nextId)
        if (nextId) {
          const fieldList = await listFieldsInBase(baseToken, nextId)
          if (alive) setFields(fieldList)
        }
      } catch (caught) {
        if (alive) setError(`读取数据表失败：${caught instanceof Error ? caught.message : String(caught)}`)
      }
    }
    void loadTables()
    return () => { alive = false }
  }, [baseToken, configuring, preview])  // tableId 故意不进依赖，避免选中后重复拉取

  // 配置态：切换数据表时更新字段预览
  useEffect(() => {
    let alive = true
    async function loadFields() {
      if (preview || !configuring || !baseToken || !tableId) return
      try {
        const fieldList = await listFieldsInBase(baseToken, tableId)
        if (alive) setFields(fieldList)
      } catch (caught) {
        if (alive) setError(`读取字段失败：${caught instanceof Error ? caught.message : String(caught)}`)
      }
    }
    void loadFields()
    return () => { alive = false }
  }, [tableId, baseToken, configuring, preview])

  const writableFields = useMemo(() => fields.filter((field) => !READ_ONLY_TYPES.has(Number(field.type))), [fields])

  const headers = useMemo(() => {
    if (!parsed) return [] as string[]
    const row = parsed.rows[headerRow - 1] ?? []
    return row.map((cell, index) => toText(cell) || `第 ${index + 1} 列`)
  }, [parsed, headerRow])

  const dataRows = useMemo(() => {
    if (!parsed) return [] as unknown[][]
    return parsed.rows.slice(headerRow).filter((row) => row.some((cell) => toText(cell) !== ''))
  }, [parsed, headerRow])

  // 上传文件后套用模板：管理员用样例文件配置模板，同事用任意文件导入都按列名对齐。
  useEffect(() => {
    if (!parsed || headers.length === 0) return
    const hasTemplate = Object.keys(template.columns).length > 0
      || Object.keys(template.fixedMode).length > 0
    if (hasTemplate) {
      setMapping(applyTemplateColumns(template, headers, writableFields))
      setFixedMode({ ...template.fixedMode })
      setFixedValues({ ...template.fixedValues })
      setOptionSources({ ...template.optionSources })
      setTemplateNotice(adminMode ? '已套用现有团队模板，可修改后重新保存' : '已套用管理员设定的团队模板（不可修改）')
      return
    }
    if (adminMode) {
      const next = autoMatchMapping(headers, writableFields)
      setMapping(next)
      setFixedMode({})
      setFixedValues({})
      setOptionSources({})
      const matched = Object.values(next).filter((value) => value !== '' && value !== undefined).length
      setTemplateNotice(matched > 0 ? `已按列名自动匹配 ${matched} 个字段，配置后可保存为团队模板` : '')
    } else {
      // 操作同事打开但管理员还没配置模板：阻断，避免其自行乱配。
      setMapping({})
      setError('管理员尚未配置导入模板，请联系管理员在编辑插件时设置。')
    }
  }, [headers, writableFields, template, adminMode])

  // 固定值字段预先转换一次：所有行共用同一结果，错误也只报一次。
  const fixedConverted = useMemo<Record<string, { value?: unknown; error?: string }>>(() => {
    const result: Record<string, { value?: unknown; error?: string }> = {}
    writableFields.forEach((field) => {
      if (!fixedMode[field.id]) return
      result[field.id] = convertValue(fixedValues[field.id] ?? '', field)
    })
    return result
  }, [fixedMode, fixedValues, writableFields])

  const rowResults = useMemo<RowResult[]>(() => {
    return dataRows.map((row, index) => {
      const recordFields: Record<string, unknown> = {}
      const errors: string[] = []
      writableFields.forEach((field) => {
        let converted: { value?: unknown; error?: string }
        if (fixedMode[field.id]) {
          converted = fixedConverted[field.id] ?? {}
        } else {
          const column = mapping[field.id]
          if (column === '' || column === undefined) return
          converted = convertValue(row[column], field)
        }
        if (converted.error) errors.push(`第 ${index + 2} 行 · ${field.name}：${converted.error}`)
        if (converted.value !== undefined) recordFields[field.id] = converted.value
      })
      return { index: index + 2, fields: recordFields, errors }
    })
  }, [dataRows, mapping, writableFields, fixedMode, fixedConverted])

  const columnMappedCount = Object.values(mapping).filter((value) => value !== '' && value !== undefined).length
  const fixedMappedCount = writableFields.filter((field) => fixedMode[field.id]).length
  const mappedCount = columnMappedCount + fixedMappedCount
  const isFieldMapped = (field: IFieldMeta) => fixedMode[field.id] || (mapping[field.id] !== '' && mapping[field.id] !== undefined)
  const errorRows = rowResults.filter((row) => row.errors.length > 0)
  const importableRows = skipInvalid
    ? rowResults.filter((row) => row.errors.length === 0 && Object.keys(row.fields).length > 0)
    : rowResults.filter((row) => Object.keys(row.fields).length > 0)

  const handleSaveConfig = useCallback(async () => {
    setError('')
    if (preview) {
      setConfiguring(false)
      return
    }
    if (!baseToken || !tableId) {
      setError('请先选择多维表格和数据表。')
      return
    }
    setSaving(true)
    try {
      const selectedName = tables.find((t) => t.id === tableId)?.name ?? ''
      const ok = await saveConfig({ baseToken, tableId, tableName: selectedName })
      if (!ok) throw new Error('飞书拒绝了配置保存')
      setConfiguring(false)
      const loaded = await loadBoundBitable(tableId, selectedName)
      setCtx(loaded)
      setTables(loaded.tables)
      setTableId(loaded.tableId)
      setFields(loaded.fields)
      setLoadFailed(false)
      setBindWarning('')
      setResult('数据表已固定。接下来在「字段对应关系」里配置模板并保存，同事打开后即可直接导入。')
    } catch (caught) {
      setFields([])
      setLoadFailed(true)
      setError(caught instanceof Error ? caught.message : String(caught))
    } finally {
      setSaving(false)
    }
  }, [baseToken, tableId, tables, preview])

  // 管理员保存团队模板到云端（customConfig），所有打开组件的人共享。
  const saveTeamTemplate = useCallback(async () => {
    setError('')
    if (!adminMode) {
      setError('只有管理员在编辑插件时能保存模板。')
      return
    }
    if (mappedCount === 0) {
      setError('请至少配置一个字段的映射或固定值。')
      return
    }
    const newTemplate: SavedMapping = {
      columns: mapping,
      fixedMode,
      fixedValues,
      optionSources,
      sampleHeaders: headers,
    }
    if (preview) {
      setTemplate(newTemplate)
      setResult('模板已在本地预览保存（本地模式不会写入飞书）。')
      return
    }
    setSaving(true)
    try {
      const ok = await saveConfig({
        baseToken,
        tableId,
        tableName: ctx?.tableName,
        template: newTemplate,
      })
      if (!ok) throw new Error('飞书拒绝了模板保存')
      setTemplate(newTemplate)
      setResult('团队模板已保存。操作同事打开插件后只需上传 Excel 即可导入，映射与固定值不可更改。')
    } catch (caught) {
      setError(`模板保存失败：${caught instanceof Error ? caught.message : String(caught)}`)
    } finally {
      setSaving(false)
    }
  }, [adminMode, mapping, fixedMode, fixedValues, optionSources, headers, mappedCount, preview, baseToken, tableId, ctx?.tableName])

  const retryBound = useCallback(async () => {
    setError('')
    try {
      const loaded = await loadBoundBitable(tableId || undefined, ctx?.tableName)
      setCtx(loaded)
      setTables(loaded.tables)
      setTableId(loaded.tableId)
      setFields(loaded.fields)
      setLoadFailed(false)
      setBindWarning('')
    } catch (caught) {
      const message = caught instanceof Error ? caught.message : String(caught)
      if (fields.length > 0) setBindWarning(`仍然无法连接实时数据表：${message}`)
      else setError(message)
    }
  }, [tableId, ctx?.tableName, fields.length])

  async function handleFile(file: File) {
    setError('')
    setResult('')
    try {
      const buffer = await file.arrayBuffer()
      const workbook = XLSX.read(buffer, { type: 'array', cellDates: true })
      const firstSheet = workbook.SheetNames[0]
      const rows = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[firstSheet], {
        header: 1,
        defval: '',
        blankrows: false,
      })
      setParsed({ fileName: file.name, sheetNames: workbook.SheetNames, sheetName: firstSheet, rows })
      setHeaderRow(1)
    } catch (caught) {
      setError(`文件解析失败：${caught instanceof Error ? caught.message : String(caught)}`)
    }
  }

  async function runImport() {
    setError('')
    setResult('')
    if (importableRows.length === 0) {
      setError('没有可导入的数据行，请检查字段映射或改用“导入全部行”。')
      return
    }
    if (preview) {
      setError('当前是本地预览模式，未连接到多维表格。请把插件添加到飞书应用中。')
      return
    }
    if (!ctx) {
      setError('数据源尚未就绪，请重新配置数据源。')
      return
    }
    setImporting(true)
    setProgress({ done: 0, total: importableRows.length })
    try {
      let imported = 0
      const chunkSize = 200
      for (let start = 0; start < importableRows.length; start += chunkSize) {
        const chunk = importableRows.slice(start, start + chunkSize).map((row) => ({ fields: row.fields }))
        await ctx.addRecords(chunk)
        imported += chunk.length
        setProgress({ done: imported, total: importableRows.length })
      }
      setResult(`导入完成：成功新增 ${imported} 条记录。`)
    } catch (caught) {
      setError(`导入失败：${caught instanceof Error ? caught.message : String(caught)}`)
    } finally {
      setImporting(false)
    }
  }

  if (!booted) {
    return <div className="plugin"><p className="hint">正在读取飞书数据源…</p></div>
  }

  if (loadFailed && !preview) {
    return (
      <div className="plugin">
        <header className="plugin-header">
          <div>
            <h1>Excel / CSV 批量导入</h1>
            <p>数据源未就绪</p>
          </div>
        </header>
        <section className="card">
          <h2>无法读取已绑定数据表的字段</h2>
          <p className="error">{error}</p>
          <button className="btn btn-primary" onClick={() => void retryBound()}>重新读取</button>
          <p className="hint">如果反复失败，请删除该组件后重新添加，并在添加时选择多维表格和数据表。</p>
        </section>
      </div>
    )
  }

  if (configuring) {
    return (
      <div className="plugin">
        <header className="plugin-header">
          <div>
            <h1>Excel / CSV 批量导入</h1>
            <p>第一步：选择要写入的多维表格和数据表，保存后插件会固定到应用页面</p>
          </div>
          {preview && <span className="badge badge-warn">本地预览模式</span>}
        </header>

        <section className="card">
          <div className="card-title"><span className="step">1</span>选择多维表格</div>
          <select value={baseToken} onChange={(event) => setBaseToken(event.target.value)}>
            <option value="">请选择多维表格</option>
            {bases.map((base) => (
              <option key={base.token} value={base.token}>{base.name}</option>
            ))}
          </select>
          <p className="hint">列表来自当前应用有权限访问的多维表格。</p>
        </section>

        <section className="card">
          <div className="card-title"><span className="step">2</span>选择目标数据表</div>
          <select value={tableId} onChange={(event) => setTableId(event.target.value)} disabled={!baseToken && !preview}>
            {preview && <option value="demo">演示数据表（本地预览）</option>}
            {!preview && tables.map((table) => (
              <option key={table.id} value={table.id}>{table.name}</option>
            ))}
          </select>
          <p className="hint">插件会把 Excel 数据写入这张表；自动编号、公式等系统字段会自动跳过。</p>
        </section>

        <section className="card">
          <button className="btn btn-primary" onClick={() => void handleSaveConfig()} disabled={saving || (!baseToken && !preview)}>
            {saving ? '保存中…' : '保存配置并添加到页面'}
          </button>
          <p className="hint">保存后飞书会把插件固定成应用组件，之后每次打开都能直接导入，无需重新添加。</p>
        </section>

        {result && <p className="success">{result}</p>}
        {error && <p className="error">{error}</p>}
      </div>
    )
  }

  return (
    <div className="plugin">
      <header className="plugin-header">
        <div>
          <h1>Excel / CSV 批量导入</h1>
          <p>按表头映射字段，预览确认后批量写入多维表格</p>
        </div>
        <span className={`badge ${adminMode ? '' : 'badge-viewer'}`}>
          {adminMode ? '管理员 · 可配置模板' : '操作模式 · 模板锁定'}
        </span>
      </header>

      {error && <p className="error">{error}</p>}
      {bindWarning && (
        <div className="notice notice-warn">
          <span>{bindWarning}</span>
          <button className="btn btn-ghost" onClick={() => void retryBound()}>重试连接</button>
        </div>
      )}

      <section className="card">
        <div className="card-title"><span className="step">1</span>目标数据表（已绑定）</div>
        <div className="bound-table">
          <strong>{ctx?.tableName || tables.find((table) => table.id === tableId)?.name || '已绑定的数据表'}</strong>
          <span className="badge">固定不可修改</span>
        </div>
        <p className="hint">这张表已在添加插件时选定并固定。如需更换，请删除该组件后重新添加并选择。</p>
      </section>

      <section className="card">
        <div className="card-title"><span className="step">2</span>上传 Excel / CSV</div>
        <label className="dropzone">
          <input type="file" accept=".xlsx,.xls,.csv" onChange={(event) => {
            const file = event.target.files?.[0]
            if (file) void handleFile(file)
          }} />
          <span className="dropzone-icon">↑</span>
          <strong>{parsed ? parsed.fileName : '点击选择文件'}</strong>
          <span>{adminMode ? '管理员请先上传一份样例文件配置模板' : '支持 .xlsx / .xls / .csv，首行为列名'}</span>
        </label>
        {parsed && (
          <div className="inline-fields">
            <label>工作表
              <select value={parsed.sheetName} disabled>
                {parsed.sheetNames.map((name) => <option key={name} value={name}>{name}</option>)}
              </select>
            </label>
            <label>表头行（数据从下一行开始）
              <input type="number" min={1} max={20} value={headerRow} onChange={(event) => setHeaderRow(Math.max(1, Number(event.target.value) || 1))} disabled={!adminMode} />
            </label>
          </div>
        )}
      </section>

      {parsed && (
        <section className="card">
          <div className="card-title">
            <span className="step">3</span>字段对应关系
            {adminMode && (
              <button className="btn btn-ghost" onClick={() => void saveTeamTemplate()} disabled={saving || mappedCount === 0}>
                {saving ? '保存中…' : '保存团队模板'}
              </button>
            )}
          </div>
          {templateNotice && <p className="notice">{templateNotice}</p>}
          {!adminMode && (
            <div className="notice notice-lock">
              以下对应关系由管理员设定，操作同事不可更改。你只需上传文件并导入。
            </div>
          )}
          <p className="hint">
            共识别到 {headers.length} 个 Excel 列、{dataRows.length} 行数据；数据从第 2 行开始读取，空白行自动跳过。
            已映射 {mappedCount} 个字段。
          </p>
          <div className="mapping-list">
            {fields.map((field) => {
              const writable = !READ_ONLY_TYPES.has(Number(field.type))
              const useFixed = writable && Boolean(fixedMode[field.id])
              const source = optionSources[field.id]
              return (
                <MappingRow
                  key={field.id}
                  field={field}
                  writable={writable}
                  editable={adminMode}
                  headers={headers}
                  bases={bases}
                  column={mapping[field.id]}
                  useFixed={useFixed}
                  fixedValue={fixedValues[field.id] ?? ''}
                  optionSource={source}
                  onColumnChange={(value) => setMapping((prev) => ({ ...prev, [field.id]: value }))}
                  onToggleFixed={() => setFixedMode((prev) => ({ ...prev, [field.id]: !useFixed }))}
                  onFixedValueChange={(value) => setFixedValues((prev) => ({ ...prev, [field.id]: value }))}
                  onOptionSourceChange={(next) => setOptionSources((prev) => ({ ...prev, [field.id]: next }))}
                />
              )
            })}
          </div>
          {fields.length > writableFields.length && (
            <p className="hint">{fields.length - writableFields.length} 个系统字段（自动编号/公式等）不可写入，已置灰。</p>
          )}
          {adminMode && writableFields.length > 0 && (
            <p className="hint">每个字段可选「从 Excel 列读取」，或点「固定值」手填一个值、也可设置为从指定数据表某列选择——填一次，导入的所有行这一列都用它（单选/数字/日期会按字段类型转换并校验）。配置完成后点「保存团队模板」。</p>
          )}
        </section>
      )}

      {parsed && mappedCount > 0 && (
        <section className="card">
          <div className="card-title"><span className="step">4</span>预览与校验</div>
          <div className="table-scroll">
            <table>
              <thead>
                <tr>
                  <th>行</th>
                  {writableFields.filter(isFieldMapped).map((field) => (
                    <th key={field.id}>{field.name}{fixedMode[field.id] && <span className="type-tag">固定</span>}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {rowResults.slice(0, 5).map((row) => (
                  <tr key={row.index}>
                    <td>{row.index}</td>
                    {writableFields.filter(isFieldMapped).map((field) => (
                      <td key={field.id}>{displayValue(row.fields[field.id])}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {errorRows.length > 0 && (
            <div className="error-box">
              <strong>发现 {errorRows.length} 行有问题（共 {errorRows.reduce((sum, row) => sum + row.errors.length, 0)} 处）</strong>
              <ul>
                {errorRows.slice(0, 5).flatMap((row) => row.errors.slice(0, 2)).map((message, index) => <li key={index}>{message}</li>)}
              </ul>
            </div>
          )}
        </section>
      )}

      {parsed && (
        <section className="card">
          <div className="card-title"><span className="step">5</span>执行导入</div>
          <label className="checkbox-line">
            <input type="checkbox" checked={skipInvalid} onChange={(event) => setSkipInvalid(event.target.checked)} />
            跳过有问题的行（只导入校验通过的数据）
          </label>
          <p className="hint">本次将导入 {importableRows.length} 行，每批最多 200 行。自动编号字段由系统生成，不会写入。</p>
          <button className="btn btn-primary" onClick={() => void runImport()} disabled={importing || importableRows.length === 0}>
            {importing ? `导入中 ${progress.done}/${progress.total}` : `开始导入 ${importableRows.length} 行`}
          </button>
          {importing && (
            <div className="progress"><div style={{ width: `${progress.total ? (progress.done / progress.total) * 100 : 0}%` }} /></div>
          )}
          {result && <p className="success">{result}</p>}
        </section>
      )}
    </div>
  )
}

/** 单个字段的映射行：管理员可编辑；操作同事只读。固定值可选「手填」或「从数据表某列选择」。 */
function MappingRow(props: {
  field: IFieldMeta
  writable: boolean
  editable: boolean
  headers: string[]
  bases: IBaseInfo[]
  column: number | ''
  useFixed: boolean
  fixedValue: string
  optionSource?: OptionSource
  onColumnChange: (value: number | '') => void
  onToggleFixed: () => void
  onFixedValueChange: (value: string) => void
  onOptionSourceChange: (source: OptionSource) => void
}) {
  const { field, writable, editable, headers, bases, column, useFixed, fixedValue, optionSource } = props
  const [useOptions, setUseOptions] = useState(Boolean(optionSource))
  const [optTables, setOptTables] = useState<ITableMeta[]>([])
  const [optFields, setOptFields] = useState<IFieldMeta[]>([])
  const [optValues, setOptValues] = useState<string[]>([])
  const [optError, setOptError] = useState('')
  const [optLoading, setOptLoading] = useState(false)

  // 管理员加载选项来源的表列表
  useEffect(() => {
    let alive = true
    async function run() {
      if (!editable || !useOptions || !optionSource?.baseToken) return
      setOptLoading(true)
      setOptError('')
      try {
        const list = await listTablesInBase(optionSource.baseToken)
        if (alive) setOptTables(list)
      } catch (caught) {
        if (alive) setOptError(caught instanceof Error ? caught.message : String(caught))
      } finally {
        if (alive) setOptLoading(false)
      }
    }
    void run()
    return () => { alive = false }
  }, [editable, useOptions, optionSource?.baseToken])

  // 选定表后加载字段列表
  useEffect(() => {
    let alive = true
    async function run() {
      if (!editable || !useOptions || !optionSource?.baseToken || !optionSource?.tableId) return
      try {
        const list = await listFieldsInBase(optionSource.baseToken, optionSource.tableId)
        if (alive) setOptFields(list)
      } catch (caught) {
        if (alive) setOptError(caught instanceof Error ? caught.message : String(caught))
      }
    }
    void run()
    return () => { alive = false }
  }, [editable, useOptions, optionSource?.baseToken, optionSource?.tableId])

  // 字段选定后读取该列去重值
  useEffect(() => {
    let alive = true
    async function run() {
      if (!editable || !useOptions || !optionSource?.baseToken || !optionSource?.tableId || !optionSource?.fieldId) return
      setOptLoading(true)
      setOptError('')
      try {
        const values = await readColumnDistinctValues(optionSource.baseToken, optionSource.tableId, optionSource.fieldId)
        if (alive) setOptValues(values)
      } catch (caught) {
        if (alive) setOptError(caught instanceof Error ? caught.message : String(caught))
      } finally {
        if (alive) setOptLoading(false)
      }
    }
    void run()
    return () => { alive = false }
  }, [editable, useOptions, optionSource?.baseToken, optionSource?.tableId, optionSource?.fieldId])

  return (
    <div className={`mapping-row${writable ? '' : ' mapping-row-readonly'}`}>
      <div className="mapping-field">
        <strong>{field.name}</strong>
        <span className="type-tag">{TYPE_LABELS[Number(field.type)] || '字段'}</span>
        {!writable && <span className="badge">系统字段</span>}
        {useFixed && <span className="badge badge-fixed">固定值</span>}
      </div>
      <span className="arrow">←</span>
      <div className="mapping-controls">
        {useFixed ? (
          <div className="fixed-controls">
            {optionSource ? (
              <div className="option-chosen">
                <span className="option-label">选项来源：{optionSource.tableName} · {optionSource.fieldName}</span>
                {editable ? (
                  <select
                    value={fixedValue}
                    onChange={(event) => props.onFixedValueChange(event.target.value)}
                    disabled={optLoading}
                  >
                    <option value="">{optLoading ? '读取选项…' : '请选择固定值'}</option>
                    {optValues.map((value) => <option key={value} value={value}>{value}</option>)}
                    {fixedValue && !optValues.includes(fixedValue) && <option value={fixedValue}>{fixedValue}</option>}
                  </select>
                ) : (
                  <strong className="option-value">{fixedValue || '（未选择）'}</strong>
                )}
              </div>
            ) : (
              editable ? (
                <input
                  type="text"
                  className="fixed-input"
                  placeholder="输入固定值，所有行都填这个"
                  value={fixedValue}
                  onChange={(event) => props.onFixedValueChange(event.target.value)}
                />
              ) : (
                <strong className="option-value">{fixedValue || '（未设置）'}</strong>
              )
            )}
            {editable && (
              <div className="option-config">
                <button
                  type="button"
                  className="btn btn-mini"
                  onClick={() => {
                    if (useOptions) {
                      setUseOptions(false)
                      // 关闭选项模式但不清除来源，避免误删；管理员可再次开启。
                    } else {
                      setUseOptions(true)
                      if (!optionSource && bases.length > 0) {
                        props.onOptionSourceChange({ baseToken: bases[0].token, tableName: '', tableId: '', fieldId: '', fieldName: '' })
                      }
                    }
                  }}
                >
                  {useOptions ? '改回手填' : '从数据表选值'}
                </button>
                {useOptions && (
                  <div className="option-pickers">
                    <select
                      value={optionSource?.baseToken ?? ''}
                      onChange={(event) => props.onOptionSourceChange({
                        baseToken: event.target.value, tableName: '', tableId: '', fieldId: '', fieldName: '',
                      })}
                    >
                      <option value="">选择多维表格</option>
                      {bases.map((base) => <option key={base.token} value={base.token}>{base.name}</option>)}
                    </select>
                    <select
                      value={optionSource?.tableId ?? ''}
                      onChange={(event) => {
                        const t = optTables.find((table) => table.id === event.target.value)
                        props.onOptionSourceChange({
                          baseToken: optionSource?.baseToken ?? '',
                          tableName: t?.name ?? '',
                          tableId: event.target.value,
                          fieldId: '', fieldName: '',
                        })
                      }}
                    >
                      <option value="">选择数据表</option>
                      {optTables.map((table) => <option key={table.id} value={table.id}>{table.name}</option>)}
                    </select>
                    <select
                      value={optionSource?.fieldId ?? ''}
                      onChange={(event) => {
                        const f = optFields.find((fieldMeta) => fieldMeta.id === event.target.value)
                        props.onOptionSourceChange({
                          baseToken: optionSource?.baseToken ?? '',
                          tableName: optionSource?.tableName ?? '',
                          tableId: optionSource?.tableId ?? '',
                          fieldId: event.target.value,
                          fieldName: f?.name ?? '',
                        })
                      }}
                    >
                      <option value="">选择列</option>
                      {optFields.map((fieldMeta) => <option key={fieldMeta.id} value={fieldMeta.id}>{fieldMeta.name}</option>)}
                    </select>
                    {optError && <p className="error">{optError}</p>}
                  </div>
                )}
              </div>
            )}
          </div>
        ) : (
          editable ? (
            <select
              value={column ?? ''}
              onChange={(event) => {
                const value = event.target.value
                props.onColumnChange(value === '' ? '' : Number(value))
              }}
            >
              <option value="">不导入</option>
              {headers.map((header, index) => <option key={`${header}-${index}`} value={index}>{header}</option>)}
            </select>
          ) : (
            <strong className="option-value">
              {column === '' || column === undefined ? '不导入' : headers[column] ?? `第 ${column + 1} 列`}
            </strong>
          )
        )}
        {editable && writable && (
          <button
            type="button"
            className={`btn btn-toggle${useFixed ? ' btn-toggle-active' : ''}`}
            title={useFixed ? '改回从 Excel 列读取' : '改成固定值（所有行相同）'}
            onClick={props.onToggleFixed}
          >
            {useFixed ? '用列' : '固定值'}
          </button>
        )}
      </div>
    </div>
  )
}

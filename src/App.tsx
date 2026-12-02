import { useCallback, useEffect, useMemo, useState } from 'react'
import { FieldType, type IBaseInfo, type IFieldMeta, type ITableMeta } from '@lark-base-open/js-sdk'
import * as XLSX from 'xlsx'
import {
  PREVIEW_FIELDS,
  PREVIEW_TABLES,
  isPreview,
  listBases,
  listFieldsInBase,
  listTablesInBase,
  loadBoundBitable,
  readConfig,
  saveConfig,
  type BitableContext,
  type SavedField,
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

function templateKey(tableId: string, headers: string[]) {
  return `excel-import-plugin:${tableId}:${headers.join('\u001f')}`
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
  const [configuring, setConfiguring] = useState(true)

  const [bases, setBases] = useState<IBaseInfo[]>([])
  const [baseToken, setBaseToken] = useState('')
  const [tables, setTables] = useState<ITableMeta[]>(preview ? PREVIEW_TABLES : [])
  const [tableId, setTableId] = useState(preview ? 'demo' : '')
  // 线上绝不预置演示字段：字段只能来自已绑定的数据表，读取失败时保持为空并明确报错。
  const [fields, setFields] = useState<IFieldMeta[]>(preview ? PREVIEW_FIELDS : [])
  const [ctx, setCtx] = useState<BitableContext | null>(null)
  const [loadFailed, setLoadFailed] = useState(false)
  const [bindWarning, setBindWarning] = useState('')

  const [saving, setSaving] = useState(false)
  const [booted, setBooted] = useState(false)

  const [parsed, setParsed] = useState<ParsedFile | null>(null)
  const [headerRow, setHeaderRow] = useState(1)
  const [mapping, setMapping] = useState<Record<string, number | ''>>({})
  const [templateNotice, setTemplateNotice] = useState('')
  const [skipInvalid, setSkipInvalid] = useState(true)
  const [importing, setImporting] = useState(false)
  const [progress, setProgress] = useState({ done: 0, total: 0 })
  const [result, setResult] = useState('')
  const [error, setError] = useState('')

  // 启动时：本地预览直接进导入页；飞书内先用「是否已有保存配置」判断，避免依赖易失的状态判断。
  useEffect(() => {
    let alive = true
    async function boot() {
      if (preview) {
        if (alive) {
          setConfiguring(false)
          setBooted(true)
        }
        return
      }

      // 先读配置：读得到 = 组件已固定并绑定数据源（运行态）；读不到 = 还没配置（配置态）。
      let saved: Awaited<ReturnType<typeof readConfig>> = null
      try {
        saved = await readConfig()
      } catch {
        saved = null
      }
      if (!alive) return

      if (saved) {
        // 先用配置态保存的真实字段填充界面；这些字段来自用户选择的数据表，绝不会是演示字段。
        if (saved.fields.length > 0) setFields(saved.fields as unknown as IFieldMeta[])
        setTableId(saved.tableId)
        setConfiguring(false)

        // 运行态：全局 bitable 已由飞书绑定到配置时选中的表格，绝不调用 workspace.*。
        try {
          const loaded = await loadBoundBitable(saved.tableId)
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
          if (saved.fields.length > 0) {
            // 字段仍可显示与映射，但写入通道不可用，明确提示。
            setBindWarning(`无法连接实时数据表：${message}。当前显示的是添加时保存的真实字段，修复连接后才能执行导入。`)
            setLoadFailed(false)
          } else {
            setFields([])
            setLoadFailed(true)
            setError(message)
          }
        }
      } else {
        // 配置态：只有这里才能调用 workspace.getBaseList 列出多维表格。
        setConfiguring(true)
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
  }, [preview])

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

  useEffect(() => {
    if (!parsed || headers.length === 0) return
    try {
      const raw = localStorage.getItem(templateKey(tableId, headers))
      if (raw) {
        const saved = JSON.parse(raw) as Record<string, number | ''>
        const next: Record<string, number | ''> = {}
        writableFields.forEach((field) => {
          const column = saved[field.id]
          if (typeof column === 'number' && column < headers.length) next[field.id] = column
        })
        setMapping(next)
        setTemplateNotice('已自动套用这套表头上次保存的映射模板')
        return
      }
    } catch {
      // ignore corrupted local template
    }
    const next = autoMatchMapping(headers, writableFields)
    setMapping(next)
    const matched = Object.values(next).filter((value) => value !== '' && value !== undefined).length
    setTemplateNotice(matched > 0 ? `已按列名自动匹配 ${matched} 个字段，可手动调整后保存为模板` : '')
  }, [headers, tableId, writableFields])

  const rowResults = useMemo<RowResult[]>(() => {
    return dataRows.map((row, index) => {
      const recordFields: Record<string, unknown> = {}
      const errors: string[] = []
      writableFields.forEach((field) => {
        const column = mapping[field.id]
        if (column === '' || column === undefined) return
        const converted = convertValue(row[column], field)
        if (converted.error) errors.push(`第 ${index + 2} 行 · ${field.name}：${converted.error}`)
        if (converted.value !== undefined) recordFields[field.id] = converted.value
      })
      return { index: index + 2, fields: recordFields, errors }
    })
  }, [dataRows, mapping, writableFields])

  const mappedCount = Object.values(mapping).filter((value) => value !== '' && value !== undefined).length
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
      // 配置态有权限读取真实字段；确保把所选数据表的字段一起写进配置长期保存。
      let fieldsToSave = fields
      if (fieldsToSave.length === 0) {
        fieldsToSave = await listFieldsInBase(baseToken, tableId)
        setFields(fieldsToSave)
      }
      const ok = await saveConfig({
        baseToken,
        tableId,
        fields: fieldsToSave.map((field) => ({
          id: field.id,
          name: field.name,
          type: Number(field.type),
          isPrimary: Boolean(field.isPrimary),
          property: field.property,
        })) as SavedField[],
      })
      if (!ok) throw new Error('飞书拒绝了配置保存')
      // 保存后组件固定到页面，飞书已把全局 bitable 绑定到目标表。
      // 这里绝不能再调用 workspace.*（config-only），只用 loadBoundBitable。
      setConfiguring(false)
      try {
        const loaded = await loadBoundBitable(tableId)
        setCtx(loaded)
        setTables(loaded.tables)
        setTableId(loaded.tableId)
        setFields(loaded.fields)
        setLoadFailed(false)
        setBindWarning('')
        setResult('配置已保存，插件已固定到页面并绑定该数据表。以后打开可直接导入。')
      } catch (caught) {
        const message = caught instanceof Error ? caught.message : String(caught)
        setBindWarning(`数据表字段已保存，但实时连接失败：${message}。修复连接后才能执行导入。`)
        setLoadFailed(false)
        setResult('配置已保存，数据表字段已固定。')
      }
    } catch (caught) {
      setError(`保存失败：${caught instanceof Error ? caught.message : String(caught)}`)
    } finally {
      setSaving(false)
    }
  }, [baseToken, tableId, fields, preview])

  const retryBound = useCallback(async () => {
    setError('')
    try {
      const loaded = await loadBoundBitable(tableId || undefined)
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
  }, [tableId, fields.length])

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

  function changeSheet() {
    setError('当前版本默认读取文件的第一个工作表；如需导入其他工作表，请把该工作表另存为独立文件后重新上传。')
  }

  function saveTemplate() {
    if (!parsed || headers.length === 0) return
    localStorage.setItem(templateKey(tableId, headers), JSON.stringify(mapping))
    setTemplateNotice('映射模板已保存在本机浏览器，下次相同表头会自动套用')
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

  // 线上读取真实字段失败时必须阻断导入界面，绝不能展示内置演示字段。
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
        {preview && <span className="badge badge-warn">本地预览模式</span>}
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
          <span>支持 .xlsx / .xls / .csv，首行为列名</span>
        </label>
        {parsed && (
          <div className="inline-fields">
            <label>工作表
              <select value={parsed.sheetName} onChange={changeSheet}>
                {parsed.sheetNames.map((name) => <option key={name} value={name}>{name}</option>)}
              </select>
            </label>
            <label>表头行（数据从下一行开始）
              <input type="number" min={1} max={20} value={headerRow} onChange={(event) => setHeaderRow(Math.max(1, Number(event.target.value) || 1))} />
            </label>
          </div>
        )}
      </section>

      {parsed && (
        <section className="card">
          <div className="card-title">
            <span className="step">3</span>字段对应关系
            <button className="btn btn-ghost" onClick={saveTemplate} disabled={mappedCount === 0}>保存为模板</button>
          </div>
          {templateNotice && <p className="notice">{templateNotice}</p>}
          <p className="hint">
            共识别到 {headers.length} 个 Excel 列、{dataRows.length} 行数据；数据从第 2 行开始读取，空白行自动跳过。
            已显示当前数据表的全部 {fields.length} 个字段，其中 {writableFields.length} 个可写入，已映射 {mappedCount} 个。
          </p>
          <div className="mapping-list">
            {fields.map((field) => {
              const writable = !READ_ONLY_TYPES.has(Number(field.type))
              return (
                <div className={`mapping-row${writable ? '' : ' mapping-row-readonly'}`} key={field.id}>
                  <div className="mapping-field">
                    <strong>{field.name}</strong>
                    <span className="type-tag">{TYPE_LABELS[Number(field.type)] || '字段'}</span>
                    {!writable && <span className="badge">系统字段</span>}
                  </div>
                  <span className="arrow">←</span>
                  <select
                    value={writable ? mapping[field.id] ?? '' : ''}
                    disabled={!writable}
                    onChange={(event) => {
                      const value = event.target.value
                      setMapping((previous) => ({ ...previous, [field.id]: value === '' ? '' : Number(value) }))
                    }}
                  >
                    <option value="">{writable ? '不导入' : '不可写入'}</option>
                    {writable && headers.map((header, index) => <option key={`${header}-${index}`} value={index}>{header}</option>)}
                  </select>
                </div>
              )
            })}
          </div>
          {fields.length > writableFields.length && (
            <p className="hint">{fields.length - writableFields.length} 个系统字段（自动编号/公式等）不可写入，已置灰。</p>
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
                  {writableFields.filter((field) => mapping[field.id] !== '' && mapping[field.id] !== undefined).map((field) => (
                    <th key={field.id}>{field.name}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {rowResults.slice(0, 5).map((row) => (
                  <tr key={row.index}>
                    <td>{row.index}</td>
                    {writableFields.filter((field) => mapping[field.id] !== '' && mapping[field.id] !== undefined).map((field) => (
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

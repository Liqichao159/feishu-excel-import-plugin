import {
  workspace,
  bitable,
  dashboard,
  DashboardState,
  FieldType,
  type IBaseInfo,
  type IFieldMeta,
  type ITableMeta,
} from '@lark-base-open/js-sdk'

/** 选项来源：从某个多维表格的数据表某一列读取去重值，作为管理员下拉可选的值。 */
export type OptionSource = {
  baseToken: string
  tableName: string
  tableId: string
  fieldId: string
  fieldName: string
}

/** 字段映射模板，存进组件 customConfig（云端共享）。保持轻量：字段 id + 列索引/短字符串/来源。 */
export type SavedMapping = {
  columns: Record<string, number | ''>
  fixedMode: Record<string, boolean>
  fixedValues: Record<string, string>
  sampleHeaders: string[]
  optionSources: Record<string, OptionSource>
}

export type SaveConfigOptions = {
  baseToken: string
  tableId: string
  tableName?: string
  template?: SavedMapping | null
}

export type LoadedConfig = SaveConfigOptions & { template: SavedMapping | null }

export type BitableContext = {
  baseToken: string
  tableId: string
  tableName: string
  tables: ITableMeta[]
  fields: IFieldMeta[]
  addRecords: (records: { fields: Record<string, unknown> }[]) => Promise<unknown>
}

const PREVIEW_TABLES: ITableMeta[] = [
  { id: 'demo', name: '演示数据表（本地预览）', isSync: false },
]

export const PREVIEW_FIELDS = [
  { id: 'fld_supplier', name: 'Supplier', type: FieldType.Text, isPrimary: true, property: {} },
  { id: 'fld_desc', name: 'indent content description', type: FieldType.Text, isPrimary: false, property: {} },
  { id: 'fld_schedule', name: 'Schedule', type: FieldType.DateTime, isPrimary: false, property: {} },
  { id: 'fld_amount', name: 'Amount', type: FieldType.Number, isPrimary: false, property: {} },
] as unknown as IFieldMeta[]

/** 只有本机开发服务器才算本地预览；飞书部署域名 ext.baseopendev.com 是线上环境。 */
export function isPreview() {
  if (typeof window === 'undefined') return false
  const host = window.location.hostname.toLowerCase()
  return host === 'localhost' || host === '127.0.0.1' || host === '::1' || host.endsWith('.app.workbuddy.host')
}

/**
 * 配置态 = 带 isCreate / isConfig 参数的 iframe（添加组件、编辑组件时）。
 * 读不到状态时按「运行态」处理：宁可少用 config-only API，也绝不在 View 态调用 workspace.*。
 */
export function isConfiguring(): boolean {
  try {
    const state = dashboard.state
    return state === DashboardState.Create || state === DashboardState.Config
  } catch {
    return false
  }
}

/* -------------------- 仅配置态可调用（workspace.* 是 config-only API） -------------------- */

/** 列出当前应用有权限访问的多维表格 */
export async function listBases(): Promise<IBaseInfo[]> {
  const result = await workspace.getBaseList({})
  return result.base_list
}

/** 列出指定多维表格的数据表 */
export async function listTablesInBase(baseToken: string): Promise<ITableMeta[]> {
  const app = await workspace.getBitable(baseToken)
  if (!app) throw new Error('无法访问该多维表格，请确认已授权给当前应用')
  return (await app.base.getTableMetaList()) as ITableMeta[]
}

/** 列出字段（配置态预览用） */
export async function listFieldsInBase(baseToken: string, tableId: string): Promise<IFieldMeta[]> {
  const app = await workspace.getBitable(baseToken)
  if (!app) throw new Error('无法访问该多维表格，请确认已授权给当前应用')
  const table = await app.base.getTable(tableId)
  return (await table.getFieldMetaList()) as IFieldMeta[]
}

/**
 * 读取指定多维表格 / 数据表 / 列的去重值，供管理员在配置模板时做下拉选择。
 * 用 config-only 的 workspace API，只能在配置态（管理员编辑组件）调用。
 * 以字符串形式分页读取，去重后过滤空值，最多取 5000 个选项。
 */
export async function readColumnDistinctValues(
  baseToken: string,
  tableId: string,
  fieldId: string,
): Promise<string[]> {
  const app = await workspace.getBitable(baseToken)
  if (!app) throw new Error('无法访问该多维表格，请确认已授权给当前应用')
  const table = await app.base.getTable(tableId)
  const field = await table.getField(fieldId)
  const seen = new Set<string>()
  let pageToken: number | undefined
  do {
    const page = await field.getFieldValueListByPage({
      pageSize: 200,
      stringValue: true,
      ...(pageToken !== undefined ? { pageToken } : {}),
    })
    for (const item of page.fieldValues) {
      const raw = item.value
      const text = typeof raw === 'string' ? raw.trim() : ''
      if (text) seen.add(text)
      if (seen.size >= 5000) break
    }
    pageToken = seen.size >= 5000 ? undefined : page.hasMore ? page.pageToken : undefined
  } while (pageToken)
  return [...seen].slice(0, 5000)
}

/* -------------------- 配置读写 -------------------- */

/**
 * 读取已保存的数据源绑定。
 * 注意 SDK 里 IDataCondition.baseToken 是可选字段，运行态可能只回传 tableId。
 */
export async function readConfig(): Promise<LoadedConfig | null> {
  try {
    const config = await dashboard.getConfig()
    const condition = Array.isArray(config.dataConditions) ? config.dataConditions[0] : config.dataConditions
    if (condition?.tableId) {
      const tableName = typeof config.customConfig?.tableName === 'string' ? config.customConfig.tableName : ''
      const savedBaseToken = typeof config.customConfig?.baseToken === 'string' ? config.customConfig.baseToken : ''
      const rawTemplate = config.customConfig?.template as SavedMapping | undefined
      const template = rawTemplate && typeof rawTemplate === 'object' && rawTemplate.columns
        ? {
            columns: rawTemplate.columns ?? {},
            fixedMode: rawTemplate.fixedMode ?? {},
            fixedValues: rawTemplate.fixedValues ?? {},
            sampleHeaders: rawTemplate.sampleHeaders ?? [],
            optionSources: rawTemplate.optionSources ?? {},
          }
        : null
      return { baseToken: condition.baseToken ?? savedBaseToken, tableId: condition.tableId, tableName, template }
    }
  } catch {
    // 未配置或运行环境不支持时返回 null
  }
  return null
}

/**
 * 保存数据源绑定。保存后飞书把组件固定成页面组件，并按 dataConditions
 * 把全局 bitable 绑定到目标多维表格——之后运行态不需要也不能再调用 workspace.*。
 * 同时把配置态读到的真实字段写进 customConfig，运行态即使 bitable 读取异常也能显示正确字段。
 */
export async function saveConfig(options: SaveConfigOptions): Promise<boolean> {
  // 注意：customConfig 只放轻量数据。飞书对 customConfig 有大小限制，
  // 把整表字段（尤其带 property 的单选/多选选项）写进去会导致「添加图表失败」。
  // 这里只写字段 id + 列索引/短字符串 + 样例表头名，不含字段 property，体积很小。
  return dashboard.saveConfig({
    dataConditions: [{ baseToken: options.baseToken, tableId: options.tableId }],
    customConfig: {
      importerVersion: 8,
      tableName: options.tableName ?? '',
      baseToken: options.baseToken ?? '',
      template: options.template ?? null,
    },
  })
}

/* -------------------- 仅运行态可调用（全局 bitable 已绑定目标表格） -------------------- */

/**
 * 运行态专用：全局 bitable 已经是用户配置时选中的多维表格，tableId 也已随配置保存。
 *
 * 关键：绝对不能调用 base.getTableMetaList() —— 这个接口在 View 运行态被宿主禁止，
 * 会抛 "this api is only supported in config mode"。运行态直接用配置里的 tableId
 * 打开表、读字段、写记录即可，这三个接口是插件运行的基础能力，View 态完全可用。
 */
export async function loadBoundBitable(tableId?: string, tableName?: string): Promise<BitableContext> {
  const base = bitable?.base
  if (!base) throw new Error('飞书尚未把数据表绑定到当前组件，请删除组件后重新添加并在添加时选择数据表')
  if (!tableId) throw new Error('未找到已绑定的数据表，请删除组件后重新添加，并在添加时选择数据表')

  let table
  try {
    table = await base.getTable(tableId)
  } catch (caught) {
    throw new Error(`打开数据表失败：${caught instanceof Error ? caught.message : String(caught)}`)
  }

  let fields: IFieldMeta[]
  try {
    fields = (await table.getFieldMetaList()) as IFieldMeta[]
  } catch (caught) {
    throw new Error(`读取数据表字段失败：${caught instanceof Error ? caught.message : String(caught)}`)
  }
  if (fields.length === 0) throw new Error('所选数据表没有字段，请先在多维表格中创建字段')

  // 运行态不需要列全表；只构造当前绑定表这一项，供界面只读展示。
  const name = tableName || '已绑定的数据表'
  const tables: ITableMeta[] = [{ id: tableId, name, isSync: false }]

  return {
    baseToken: '',
    tableId,
    tableName: name,
    tables,
    fields,
    addRecords: (records) => table.addRecords(records as never),
  }
}

export { PREVIEW_TABLES }

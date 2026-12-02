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

/** 精简字段信息：配置态读到后写进 customConfig，运行态无需再调用 config-only API 也能显示真实字段。 */
export type SavedField = {
  id: string
  name: string
  type: number
  isPrimary?: boolean
  property?: unknown
}

export type SaveConfigOptions = {
  baseToken: string
  tableId: string
  fields?: SavedField[]
}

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

/* -------------------- 配置读写 -------------------- */

/**
 * 读取已保存的数据源绑定。
 * 注意 SDK 里 IDataCondition.baseToken 是可选字段，运行态可能只回传 tableId。
 */
export async function readConfig(): Promise<SaveConfigOptions | null> {
  try {
    const config = await dashboard.getConfig()
    const condition = Array.isArray(config.dataConditions) ? config.dataConditions[0] : config.dataConditions
    if (condition?.tableId) {
      const rawFields = config.customConfig?.fields
      const fields = Array.isArray(rawFields)
        ? (rawFields as SavedField[]).filter((field) => field && typeof field.id === 'string' && typeof field.name === 'string')
        : []
      return { baseToken: condition.baseToken ?? '', tableId: condition.tableId, fields }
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
  // 注意：customConfig 只放极轻量数据。飞书对 customConfig 有大小限制，
  // 把整表字段（尤其带 property 的单选/多选选项）写进去会导致「添加图表失败」。
  return dashboard.saveConfig({
    dataConditions: [{ baseToken: options.baseToken, tableId: options.tableId }],
    customConfig: { importerVersion: 5 },
  })
}

/* -------------------- 仅运行态可调用（全局 bitable 已绑定目标表格） -------------------- */

/**
 * 运行态专用：全局 bitable 已经是用户配置时选中的多维表格。
 * 这里绝不调用 workspace.getBaseList / workspace.getBitable —— 它们在 View 态会被宿主拒绝，
 * 抛 "this api is only supported in config mode"。
 */
export async function loadBoundBitable(tableId?: string): Promise<BitableContext> {
  const base = bitable?.base
  if (!base) throw new Error('飞书尚未把数据表绑定到当前组件，请删除组件后重新添加并在添加时选择数据表')

  let tables: ITableMeta[] = []
  try {
    tables = (await base.getTableMetaList()) as ITableMeta[]
  } catch (caught) {
    throw new Error(`读取绑定数据表列表失败：${caught instanceof Error ? caught.message : String(caught)}`)
  }

  // 优先使用配置时保存的 tableId；列表为空时也尝试直接用它取表，避免因列表接口受限而失败。
  const targetId = tableId && tables.some((t) => t.id === tableId) ? tableId : tables[0]?.id ?? tableId
  if (!targetId) throw new Error('当前绑定的多维表格里没有可写的数据表')

  let table
  try {
    table = await base.getTable(targetId)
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

  return {
    baseToken: '',
    tableId: targetId,
    tableName: tables.find((t) => t.id === targetId)?.name ?? '已绑定的数据表',
    tables,
    fields,
    addRecords: (records) => table.addRecords(records as never),
  }
}

export { PREVIEW_TABLES }

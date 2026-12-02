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

export type SaveConfigOptions = {
  baseToken: string
  tableId: string
}

/**
 * 应用插件数据源：所有 JSSDK 实例必须从 workspace.getBitable() 获取。
 * 边栏插件直接用的全局 bitable 在应用模式下只绑定默认 base，无法切换数据源。
 */
export type BitableContext = {
  baseToken: string
  tableId: string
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

/**
 * 只有本机开发服务器才算本地预览。
 * 飞书会把插件代码部署到 ext.baseopendev.com，这不是本地预览；
 * 之前的“非飞书域名即预览”判断会把线上插件误判为本地模式，导致
 * 数据表列表只有演示数据、也没有飞书原生的确认/保存按钮。
 */
export function isPreview() {
  if (typeof window === 'undefined') return false
  const host = window.location.hostname.toLowerCase()
  return host === 'localhost' || host === '127.0.0.1' || host === '::1' || host.endsWith('.app.workbuddy.host')
}

export function currentState(): DashboardState {
  return dashboard.state
}

export function isConfiguring(): boolean {
  try {
    const state = dashboard.state
    return state === DashboardState.Create || state === DashboardState.Config
  } catch {
    return true
  }
}

/**
 * 只有在配置态（Create/Config）才能列出所有可访问的多维表格。
 * 组件固定到应用页面后是 View 态，飞书会拒绝这个 API 并抛
 * "this api is only supported in config mode"，所以调用方必须在配置态才调用。
 */
export async function listBases(): Promise<IBaseInfo[]> {
  const result = await workspace.getBaseList({})
  return result.base_list
}

/**
 * 读取已保存的配置。创建状态（未落库）下 getConfig 会抛错，调用方需捕获。
 */
export async function readConfig(): Promise<SaveConfigOptions | null> {
  try {
    const config = await dashboard.getConfig()
    const condition = Array.isArray(config.dataConditions) ? config.dataConditions[0] : config.dataConditions
    if (condition?.baseToken && condition?.tableId) {
      return { baseToken: condition.baseToken, tableId: condition.tableId }
    }
    return null
  } catch {
    return null
  }
}

/**
 * 关键一步：保存数据源配置。调用后飞书会关闭配置弹窗并落库，
 * 插件才真正作为组件固定在应用画布上。
 */
export async function saveConfig(options: SaveConfigOptions): Promise<boolean> {
  return dashboard.saveConfig({
    dataConditions: [{ baseToken: options.baseToken, tableId: options.tableId }],
    customConfig: { importerVersion: 2 },
  })
}

/**
 * 拿到可写记录的数据表上下文。
 *
 * 关键：飞书应用插件在「配置态」(Create/Config) 可以用 workspace.getBitable(token)
 * 任意切换数据源；但组件固定到页面后进入「View 态」，这个 API 会被拒绝并抛
 * "this api is only supported in config mode"。View 态必须用全局 bitable.base——
 * 它已经由飞书根据保存的 dataConditions 自动绑定到目标多维表格。
 */
export async function loadBitable(options: SaveConfigOptions): Promise<BitableContext> {
  const configuring = isConfiguring()
  const app = configuring ? await workspace.getBitable(options.baseToken) : bitable
  if (!app) throw new Error('无法访问该多维表格，请确认已授权给当前应用')
  const tableList = await app.base.getTableMetaList()
  const tables = tableList as ITableMeta[]
  const tableId = tables.some((t) => t.id === options.tableId) ? options.tableId : tables[0]?.id
  if (!tableId) throw new Error('该多维表格里没有可写的数据表')

  const table = await app.base.getTable(tableId)
  const fields = (await table.getFieldMetaList()) as IFieldMeta[]
  return {
    baseToken: options.baseToken,
    tableId,
    tables,
    fields,
    addRecords: (records) => table.addRecords(records as never),
  }
}

export { PREVIEW_TABLES }

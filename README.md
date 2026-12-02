# 飞书多维表格 Excel 批量导入插件（应用模式）

一个用于飞书多维表格「应用模式」的插件：在应用页面中选择目标多维表格与数据表，上传 Excel / CSV 文件，完成字段映射后批量写入数据。

## 功能

- 支持 `.xlsx` / `.xls` / `.csv` 文件，可指定工作表与表头行
- Excel 列与多维表格字段的可视化映射，支持复用已保存的映射模板
- 写入前预览前 5 行，自动跳过系统字段与受保护字段
- 每批 200 行写入，显示进度与失败行

## 本地开发

```bash
npm install
npm run dev
```

构建：

```bash
npm run build
```

构建产物位于 `dist/`。`package.json` 中的 `"output": "dist"` 指定飞书开发者中心直接部署的目录；提交代码前请先执行 `npm run build`，确保 `dist/` 与源码同步。

## 飞书应用插件接入

本插件使用 `@lark-base-open/js-sdk`：

- `workspace.getActiveDashboard()` 获取当前应用上下文
- `dashboard.getSelectedTable()` / `getVisibleFields()` 读取目标数据表与字段
- `bitable.createRecordsAsync()` 批量写入记录
- `saveConfig()` 保存每个应用页面的独立配置

代码包结构遵循飞书应用模式插件规范，`vite.config.ts` 中设置 `base: './'`，确保部署后资源使用相对路径加载。

## 目录说明

- `src/App.tsx` — 插件主界面
- `src/appPlugin.ts` — 飞书 SDK 交互封装
- `src/main.tsx` — 应用入口（SDK 初始化）
- `dist/` — 构建产物（飞书部署目录）

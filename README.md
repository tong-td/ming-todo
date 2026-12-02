# MING·待办（local.minitodo）

Excel 风格的待办表：**分类 / 待办事项 / 完成情况** 三列，按需求仿照 Excel 工作表观感——黄色表头、合并的分类单元格、细网格、行号。

## 功能

- **三列布局**：分类（相同分类自动合并单元格）、待办事项、完成情况
 * **完成情况下拉**：像 Excel 数据验证那样，点单元格右侧箭头弹出 `完成 / 待定 / 清除`，当前值右侧打勾
- **单元格直接编辑**：单击进入编辑，`Enter` 保存、`Esc` 取消
- **筛选**：全部 / 未完成 / 已完成
- **新增行**：选中某个分类后点「＋ 新增行」→ 插到该分类末尾并沿用分类；选中某行 → 插到该行后面；都没选 → 追加到末尾并聚焦分类格
- **拖拽排序**：拖行号格里的小 ⠿ 移动单行；拖分类格里的小 ⠿ 移动整个分类（同组一起移动），松手即保存
- **选中与改名**：单击分类格 = 选中整组（左侧绿条 + 行底色），双击分类格 = 改名（影响该组所有行）
- **列宽**：拖动表头列边框即可改宽度，双击边框恢复自动；宽度随数据持久化
 - **删除行**：鼠标悬停行尾出现 `×`
- **自动同步**：AI 通过工具改完，面板 1.5 秒内自动刷新（编辑中不打断）
- **深浅色跟随**：跟随宿主 `appearance:changed`
 - **表头配色**：工具栏「表头色」可选预设色或自定义，文字自动反差
 - **创建/完成时间**：自动写入年月日，也可手动编辑（支持 2026/1/5 等写法）

## 数据

- 权威源：插件数据目录 `settings.json` 的 `sheet` 键
- 结构：`{ version, updatedAt, rows: [{ id, module, text, status }] }`
- `status`：`done` 完成 / `pending` 待定 / `""` 未标记

## AI 工具 `minitodo_manage`

| action | 说明 |
|---|---|
| `list` | 查询，`filter`: all / open / done / pending |
| `add` | 新增一条，参数 `module`、`text`、`status` |
| `addMany` | 批量新增，参数 `rows: [{module,text,status}]` |
| `update` | 改内容，`match` 模糊匹配或 `id`，可改 `module`/`text`/`status` |
| `setStatus` | 只改状态 |
| `delete` | 按 `match`/`id` 删除 |
| `clearDone` | 清除所有已完成 |
| `reset` | 清空全部 |

示例：把一张 Excel 表整批导入，用 `addMany` 一次调用即可。

## 打开方式

命令面板搜索「MING·待办」，或在插件启动器里选它。默认快捷键 `Mod+Shift+T`（可在插件设置里改）。

## 开发

```powershell
# 校验
#   PluginCheck -> minitodo
# 打包
#   PluginPack  -> minitodo   # 产出 dist/local.minitodo-<version>.piplug
```

源码位置：`C:\Users\tongt\pi-plugins\minitodo`

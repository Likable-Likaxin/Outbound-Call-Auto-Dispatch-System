# 项目架构 · 实时单共享表格 · 分表助手

> 一个部署在内网 Windows 主机（84，`192.168.110.84`）上的轻量 Web 服务：通过网页完成 Excel 上传筛选、订单去重、按金额分配编号、增量分表、员工平均分配、标签同步、日期标准化、钉钉群通知，并支持切换多个在线 WPS 表格。

---

## 1. 总体架构

```mermaid
flowchart LR
    U[浏览器<br/>单页网页 index.html] -->|HTTP / JSON / multipart| S[Python 服务<br/>server.py :8083]
    S -->|WebOffice / KDocs API<br/>wps_sid Cookie| K[金山文档 / WPS 在线表格]
    S -->|Webhook + 加签| D[钉钉群机器人]
    S -->|读写本地| C[config.json<br/>文档列表/比例/员工/规则]
    S -->|读写本地| F[uploads/ 临时文件<br/>logs/ 运行日志]
    S -->|Excel 解析| X[openpyxl]

    K --> M[总表]
    K --> HF[子表 HF 合肥]
    K --> FY[子表 FY 阜阳]
    K --> SH[子表 SH 上海]
```

### 技术栈

| 层 | 选型 | 说明 |
|---|---|---|
| 前端 | 原生 HTML + CSS + JavaScript | 单文件 `index.html`，无构建步骤、无外部 CDN |
| 后端 | Python 3.12 标准库 `http.server.ThreadingHTTPServer` | 单进程、多线程；无 Flask/FastAPI 依赖 |
| HTTP 客户端 | `urllib.request` + 手动 Cookie | 直连金山文档内部 WebOffice API |
| Excel 解析 | `openpyxl`（read_only 流式读取） | 仅用于上传的 `.xlsx / .xlsm` |
| 钉钉通知 | Webhook + HMAC-SHA256 加签 | Markdown 消息，附 WPS 链接 |
| 部署 | 84 电脑计划任务 `kdocs-fenban` | 开机自启，SYSTEM 运行，端口 `8083` |
| 版本管理 | Git + GitHub | 仓库不含 `config.json` 等敏感/运行时文件 |

---

## 2. 目录结构

```text
kdocs-fenban/
├─ server.py               # 后端全部逻辑（HTTP 服务 + WPS 客户端 + 业务操作）
├─ index.html              # 单页前端（页面样式、交互、API 调用）
├─ README.md               # 使用与部署说明
├─ ARCHITECTURE.md         # 本文档：项目架构说明
├─ config.example.json     # 脱敏配置示例
├─ .gitignore              # 忽略 config.json / logs / uploads / __pycache__
│
├─ （运行时生成，不纳入 Git）
├─ config.json             # 真实配置：wps_sid、钉钉密钥、当前文档、比例、员工、规则
├─ uploads/                # 上传 Excel 的预览临时文件（1 小时后自动清理）
└─ logs/                   # service.log 操作日志
```

84 线上部署目录：`C:\kdocs-fenban\`，由 `C:\kdocs-fenban\start.bat` 启动，计划任务 `kdocs-fenban` 开机执行。

---

## 3. 数据模型与表结构

在线文档（默认：《实时单共享表格.xlsx》，`file_id = clrDaYZDI8ck`）包含四个核心工作表：

| 工作表 | 用途 |
|---|---|
| `总表` | 全量订单池（历史上传追加，只增不覆盖） |
| `HF` | 合肥名单（按规则从总表增量追加） |
| `FY` | 阜阳名单 |
| `SH` | 上海名单 |

### 关键列（按表头名称动态定位，不写死列号）

| 列名 | 说明 |
|---|---|
| `地址` | 默认 A 列；缺失时自动在首列新增。新订单为空，分表时回填城市名（合肥/阜阳/上海） |
| `姓名` | 默认 B 列；分表时写入分配到的员工姓名 |
| `订单编号` | 去重主键（上传、分表都按它匹配） |
| `下单时间` | 原始订单时间（日期格式标准化模块处理） |
| `单价` / `商品售价（单价）` / `金额` | 分配排序依据：金额高→HF，其次→FY，最低→SH |
| `订单状态` / `售后标识` | 上传筛选字段：仅保留 `待使用` 且售后标识不含「退款」 |
| `编号` | 按比例生成的编号：`HF0001`、`FY0001`、`SH0001`（自动续号，已有不动） |
| 标签字段 | `一呼、一呼外呼状态、备注(第1个)、二呼、二呼外呼状态、备注(第2个)、是否坐席预约、是否加微、加微是否通过、手机号码` |

> 所有字段定位都通过表头文字匹配（`norm_text` 归一化），所以 FY 子表列偏移、列名别名都不影响运行。

---

## 4. 后端模块（`server.py`）

`server.py` 是单文件分层结构（按职责从上到下组织）：

### 4.1 配置层

| 函数 | 职责 |
|---|---|
| `load_config()` / `save_config()` | 读取/原子保存 `config.json`；兼容旧配置，自动维护 `documents` 文档列表与 `active_file_id` |
| 配置字段 | `wps_sid`、`file_id`、`active_file_id`、`default_file_id`、`documents[]`、`main_sheet`、`sub_sheets`、`ratio{FY,HF,SH}`、`rules{FY,HF,SH}`、`staff{FY,HF,SH}`、`allocation_mode`、`unaddressed_mode`、`number_pad`、`dingtalk_webhook`、`dingtalk_secret`、`notify_text`、`port` |
| 保护规则 | 默认文档 `clrDaYZDI8ck` 不可删除；当前激活文档可删除但会自动切回默认文档 |

### 4.2 金山文档客户端层

| 组件 | 说明 |
|---|---|
| `KdocsClient` | Cookie `wps_sid` + `weboffice_branch`，`Origin: https://www.kdocs.cn` |
| `core(command, param)` | POST `/api/v3/office/file/{id}/core/execute`，调用 WebOffice 内部命令（`http.et.getSheetsInfo / getRangeData / updateRangeData / addSheet / setSheetName` 等） |
| `script(js)` | POST `/api/v3/office/file/{id}/script?runtime_version=2.0`，轮询 `/api/v3/script/task` 执行 JS（清空区域、插列等） |
| `file_info()` | GET `/api/v3/office/file/{id}` 获取文档名等元数据 |
| `RateLimiter` | 全局限流约 7 请求/秒，避免触发风控 |

### 4.3 表格读取/写入基础设施（性能关键）

| 函数 | 作用 |
|---|---|
| `read_range_cells()` | 读取指定区域，返回 `{(行,列): 文本}` |
| `read_header()` | 读取表头行（row 0） |
| `read_col_map_until_empty()` | **按 5000 行分块读取单列，遇到空块立即停止**，避免被子表被格式化撑大的 `rowTo=1048575` 拖慢 |
| `read_block_until_empty()` | 按 2000 行分块读取连续若干列，读到空块停止 |
| `read_rows_full()` | 只读取指定行（按连续区间分段）的全部列，用于新增行写入子表 |
| `write_ops()` | 分块（15000 个单元格/批）调用 `http.et.updateRangeData` 批量写入 |
| `cell_formula()` | 写入文本前缀 `'`，防止长订单号精度丢失、日期自动改写、公式注入 |
| `norm_order_no()` | 订单编号归一化（全角转半角、去空格、去 `'`、`123.0→123`）用于跨表去重 |
| `ensure_columns()` | 保证总表存在 `地址`（A 列优先）、`编号`、`姓名` 列，缺失自动创建/插入 |

### 4.4 业务操作模块

| 操作 | 核心函数 | 规则摘要 |
|---|---|---|
| 上传预览 | `op_preview_upload` + `parse_upload_file` + `filter_upload_rows` | 解析 Excel（对错误 `dimension` 调用 `reset_dimensions()` 修复）；统计筛选后保留行数；返回表头与 token |
| 上传追加 | `op_append_upload` | ①筛选（订单状态=待使用 且 售后标识不含退款）→ ②按单价/金额从高到低排序 → ③按订单编号去重（与总表+文件内部）→ ④按表头映射写入总表末尾（未知列自动新增） |
| 按比例填编号 | `op_fill_numbers` + `assign_groups_by_price` + `sort_rows_by_unit_price` | 只给编号为空的新行续号；按分配模式（`order` 按序号 / `time` 按下单时间最近→最远 / `price` 按金额高→低）排序后分成三段：**HF→FY→SH**；已有编号不动；编号续接各组最大值 |
| 执行分表 | `op_split` + `read_sub_sheet_state` | 按地址匹配优先，其次编号前缀，再退回比例；**只追加新名单，已有名单不覆盖**；全局去重；回填城市地址；员工轮流平均分配；姓名写入总表 B 列并随行写入子表 |
| 同步标签 | `op_sync_tags` | 从 FY/HF/SH 按订单编号匹配总表，同步 9 个标签字段 + 手机号码；两个「备注」按出现顺序对应；`是否坐席预约` ↔ 总表 `是否人工预约` 别名兼容；手机号码直接覆盖总表 |
| 日期格式标准化 | `op_normalize_dates` + `normalize_datetime_text` | 将 总表+HF+FY+SH 的 下单时间/一呼/二呼 转为**真正日期时间值**（WPS 日期类型），显示格式 `yyyy/mm/dd hh:mm:ss`（如 `2026/12/19 15:25:14`）；先设格式再写值；兼容文本旧格式；非日期内容不动 |
| 钉钉通知 | `send_dingtalk_notify` | Webhook 加签，发送 WPS 链接 + `【名单已经分配完成】` |
| 文档管理 | `add_or_switch_document` / `create_blank_document` / `parse_doc_file_id` | 添加/切换/新建/删除在线表格，自动初始化 `总表/FY/HF/SH` 工作表和基础列 |
| 状态聚合 | `op_status` | 返回选中文档名、链接、文档列表、各表行数、地址/编号/姓名列信息、配置比例/规则/员工；统计同样使用分块读取 |

### 4.5 分配规则速查

```text
金额排序：降序（空值/非数字排最后）     → 分段：HF（高）→ FY（中）→ SH（低）
数量计算：最大余数法，按 ratio{FY,HF,SH} 保证总数不丢行
地址优先：地址列有值 → 按地址关键词匹配（取更长关键词）
无地址行：按编号前缀 HF*→HF / FY*→FY / SH*→SH；无编号才按比例
员工分配：每批新名单在本组员工内从第 1 人开始轮流平均分配
去重规则：订单编号（归一化后）全局去重；无订单编号按整行内容
增量原则：所有写操作只追加新行/只写空白格，不覆盖已有名单与编号
```

---

## 5. HTTP API 一览

所有 JSON API 返回 `{"ok": true/false, ...}`；错误返回含 `error` 字段。

| 方法 | 路径 | 用途 |
|---|---|---|
| GET | `/` | 单页网页 |
| GET | `/api/health` | 健康检查 |
| GET | `/api/status` | 当前文档状态、统计、配置、文档列表 |
| POST | `/api/preview_upload` | multipart 上传 Excel 预览（返回 token、表头、筛选统计） |
| POST | `/api/append` | `{token, addr_src_idx, dedupe}` 追加到总表 |
| POST | `/api/number` | 仅按比例填编号（兼容保留；页面主流程已合并进 `/api/split`） |
| POST | `/api/split` | `{rules, ratio, staff, dry_run, unaddressed_mode, allocation_mode}` 自动编号 + 分表 + 分员工（预演不写表） |
| POST | `/api/config` | 保存比例、分配方式、规则、员工名单（**无需上传或执行分表**） |
| POST | `/api/sync_tags` | 同步标签到总表 |
| POST | `/api/normalize_dates` | 日期格式标准化 |
| POST | `/api/notify` | 发送钉钉群通知 |
| POST | `/api/docs/add` | 添加已有在线表格并切换 |
| POST | `/api/docs/select` | 切换当前在线表格 |
| POST | `/api/docs/create` | 新建空白在线表格并切换（保留接口） |
| POST | `/api/docs/delete` | 从列表删除表格（默认文档不可删） |

---

## 6. 前端页面结构（`index.html`）

单页卡片式界面：

```text
顶部 Hero（标题 + 在线状态 + 打开在线表格）
统计卡片（总表行数 / 地址列 / 编号列 / HF / FY / SH 行数）
0. 在线 WPS 表格选择（切换 / 添加已有 / 删除所选）
1. 上传 Excel 到「总表」（筛选规则提示 + 拖拽区 + 预览 + 地址来源列选择 + 追加）
2. 按比例填写编号（HF/FY/SH 比例 + 分员工 + 执行分表 / 预演 / 保存比例与员工配置）
同步标签
日期格式标准化
发送钉钉群通知
操作日志
```

前端关键约定：

- 所有请求用原生 `fetch`，`Cache-Control: no-store`
- 按钮加载态统一 `.btn.loading .spinner`
- 配置回填带 `dataset.touched` 保护，避免刷新覆盖用户正在编辑的值
- 员工姓名每组至少 1 人，支持 `+ 增加员工` / `×` 删除

---

## 7. 关键流程

### 7.1 一次“上传 → 分表”的完整链路

```mermaid
sequenceDiagram
    participant U as 浏览器
    participant S as server.py
    participant K as WPS 在线表格
    participant T as 钉钉群

    U->>S: POST /api/preview_upload (Excel)
    S->>S: openpyxl 解析 + reset_dimensions 修复
    S->>S: filter_upload_rows（待使用、非退款）
    S-->>U: token / 表头 / 筛选统计
    U->>S: POST /api/append（或直接点执行分表自动上传）
    S->>K: 读总表表头/订单编号列
    S->>S: 按单价从高到低排序 + 订单编号去重
    S->>K: updateRangeData 追加新行（文本前缀 '）
    S->>K: getSheetsInfo/读编号列 → 续写编号（按金额分段 HF→FY→SH）
    S->>K: 读 FY/HF/SH 已有订单编号（分块读）
    S->>S: 过滤已存在订单，只保留新增行
    S->>K: 写回地址（空白补写）+ 姓名（B列）+ 子表追加新行
    U->>S: POST /api/notify
    S->>T: Webhook 发送链接 + 【名单已经分配完成】
```

### 7.2 增量不覆盖保证

1. 上传：仅按 `cursor = 总表最后一行 + 1` 追加，不触碰旧行
2. 填编号：只扫描编号为空的行，已有编号保持不变，序号续接各组最大值
3. 分表：先读 FY/HF/SH 已有订单编号集合；已在子表中的订单直接跳过；只把新行**追加**到子表末尾；已有行仅补写空白地址单元格
4. 同步标签：按订单编号定位总表行，只写子表非空字段；手机号码直接覆盖
5. 日期标准化：只处理日期可解析的单元格，非日期文字保持原样

---

## 8. 并发、缓存与性能设计

- **并发模型**：`ThreadingHTTPServer` 多线程；所有写操作通过 `_op_lock` 串行化，配置保存用 `_cfg_lock`，上传临时缓存用 `_uploads_lock`
- **上传 token 缓存**：预览后文件保存在 `uploads/{token}.xlsx`，元数据存内存 `_uploads`，超过 1 小时自动清理
- **WPS API 限流**：`RateLimiter(7)`，每秒最多约 7 个请求
- **大表优化**（解决多轮后越来越慢）：
  - 不再按 WPS 元数据 `rowTo`（可能被格式化撑到 1,048,575）整段读取
  - 所有读取采用分块 `read_col_map_until_empty` / `read_block_until_empty`，遇空块即停
  - 编号/分表只读关键列（订单编号、地址、编号、单价），仅对新增行读取整行全部列
  - 状态统计同样使用分块列读取
- **写入批处理**：`write_ops` 每批 15000 个单元格 op

---

## 9. 安全与配置

- **敏感信息**：`config.json` 保存 `wps_sid`、钉钉 webhook/secret，已加入 `.gitignore`，不提交 GitHub
- **示例配置**：见 `config.example.json`（凭据为空）
- **文本写入保护**：所有值通过 `cell_formula` 加 `'` 前缀，避免公式注入与长数字精度丢失
- **上传文件限制**：仅 `.xlsx/.xlsm`，上限 50MB；单次请求 60MB 上限
- **访问范围**：内网 84 主机 `0.0.0.0:8083`，无公网暴露；如需更严可加防火墙/IP 白名单

---

## 10. 运行与维护

```powershell
# 本机部署到 84（示例）
scp server.py index.html kb-84:C:/kdocs-fenban/
# 重启服务（84 上以管理员执行，或远程调用）
ssh kb-84 "schtasks /Run /TN kdocs-fenban"
# 查看日志
ssh kb-84 "powershell -NoProfile -Command \"Get-Content C:\kdocs-fenban\logs\service.log -Tail 30 -Encoding UTF8\""
```

配置项说明（`config.json`）：

| 字段 | 说明 |
|---|---|
| `wps_sid` | 金山文档登录 Cookie（保密） |
| `file_id` / `active_file_id` | 当前激活在线表格 ID |
| `default_file_id` | 默认表格 ID（`clrDaYZDI8ck`，不可删除） |
| `documents` | 在线表格列表 `[{file_id,name,url}]` |
| `main_sheet` / `sub_sheets` | 主表名 `总表`；子表 `['FY','HF','SH']` |
| `ratio` | 分配比例 `{FY,HF,SH}` |
| `staff` | 各组员工姓名列表 |
| `rules` | 地址关键词 `{FY:[],HF:[],SH:[]}` |
| `allocation_mode` | 分配模式：`order` 按序号 / `time` 按下单时间最近→最远 / `price` 按金额高→低（默认 `price`） |
| `unaddressed_mode` | 无地址行处理：`number`/`ratio`/`skip` |
| `number_pad` | 编号最小位数（默认 4） |
| `dingtalk_webhook` / `dingtalk_secret` / `notify_text` | 钉钉机器人配置 |
| `port` | 服务端口（默认 8083） |

---

## 11. 已知边界与后续可扩展

- WPS 在线单表理论上限 1,048,576 行 × 16,384 列，但 100+ 列宽表建议控制在 2～3 万行以内；已支持多文档切换/新建归档表
- 上传筛选字段名固定为 `订单状态`、`售后标识`、`订单编号`，如导出模板改列名需同步调整 `filter_upload_rows`
- 地址关键词存储在 `config.json`，页面默认使用既有配置；如需页面上编辑可扩展 `/api/config`
- 可扩展方向：归档清理、操作审计、按日期范围筛选导出、多用户权限

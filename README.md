# SensorsEventSearch — 神策埋点事件查询工具集

从神策 API 拉取事件元数据，结合埋点文档和指标知识库，生成可离线使用的 HTML 查询页面，支持事件/属性搜索和指标配置查询。

## 目录结构

```
├── fetch/                  # 元数据拉取
│   ├── fetch.py            # 从神策 API 拉取事件元数据，输出 Excel
│   ├── config.example.json # 配置文件示例（需复制为 config.json 并填入实际值）
│   └── requirements.txt
│
├── search/                 # HTML 查询页面生成（按版本演进）
│   ├── v1.0/               # 基础版：事件&属性搜索 + 指标参考
│   ├── v1.1/               # + 场景推荐标签 + 属性匹配度排序
│   ├── v1.2/               # + 整合指标查询助手（推荐使用）
│   └── metric_advisor/     # 独立指标查询助手（已整合进 v1.2）
│
└── api_docs/               # 神策官方 API Swagger 文档
```

> **推荐使用 `search/v1.2/build_search1.2.py`**，它是功能最完整的版本。

## 快速开始

### 1. 安装依赖

```bash
pip install -r fetch/requirements.txt
```

### 2. 配置

```bash
cp fetch/config.example.json fetch/config.json
```

修改 `fetch/config.json`，填入实际的神策环境信息：

```json
{
    "host": "http://your-sensors-host:port",
    "api_key": "your-api-key",
    "project_name": "your-project-name",
    "project_id": 1,
    "physical_schema_name": "events"
}
```

### 3. 拉取元数据

```bash
cd fetch
python fetch.py
```

输出事件元数据 Excel，包含事件列表和属性明细。

### 4. 生成查询页面

```bash
cd search/v1.2
python build_search1.2.py
```

生成的 HTML 为纯静态文件，双击即可在浏览器中打开，无需部署。

## 版本演进

| 版本 | 脚本 | 变更 |
|------|------|------|
| v1.0 | `search/v1.0/build_search.py` | 基础事件&属性搜索 + 指标参考，两个 Tab |
| v1.1 | `search/v1.1/build_search1.1.py` | 新增场景推荐标签（按业务分类浏览）；搜索时属性按匹配度排序，未匹配属性折叠 |
| v1.2 | `search/v1.2/build_search1.2.py` | 整合指标查询助手：指标 Tab 支持场景/模型筛选、分析思路折叠展示、配置项高亮 |
| — | `search/metric_advisor/build_metric_advisor.py` | 独立指标查询助手页面，后整合进 v1.2 |

## 页面功能说明

### 📋 事件 & 属性 Tab

- 关键词搜索事件名、属性名、显示名，多词空格分隔 OR 匹配
- 按业务场景标签浏览推荐事件（v1.1+）
- 搜索时匹配到的属性优先展示，未匹配的折叠在"其他属性"中（v1.1+）
- 事件卡片展开可查看全部属性明细（含埋点文档补充说明）

### 📊 指标参考 Tab

- 按业务场景筛选（v1.2）
- 按分析模型筛选：事件分析、漏斗分析、留存分析、分布分析等（v1.2）
- 场景 + 模型 + 关键词三者可叠加过滤（v1.2）
- 每条指标可展开"分析思路与配置步骤"，关键配置项高亮（v1.2）
- 点击顶部场景标签时，指标筛选自动联动（v1.2）

## 数据依赖

```
埋点整合文档.xlsx                ← 手动维护
  ├── 事件表                    → search HTML（事件 Tab）
  └── 指标配置知识库             → search HTML（指标 Tab）

事件元数据.xlsx                  ← fetch.py 自动生成
  ├── 事件列表                  → search HTML
  └── 属性明细                  → search HTML
```

## 注意

- `fetch/config.json` 包含 API Key，已在 `.gitignore` 中忽略，请勿提交
- 生成的 HTML 和 Excel 文件也已忽略，需本地运行生成
- 指标知识库的质量直接决定指标推荐效果，建议持续补充常见业务问题

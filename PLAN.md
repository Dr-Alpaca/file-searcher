# 医院 Excel 检索与报告生成系统 — 实施计划

---

## ⚠️ 开发规则（用户定，长期有效，每次开发前重读）

1. **没有我的指令，你不许停**：任务做完后不能停，可以——①继续联网学习并整理笔记（以后用得上）；②开发软件的多个智能版本/新框架原型（允许增删框架、软件变大）。
2. **流程**：修改 → 测试 → 多调用 CDP 等工具验证，一个功能一个功能来，不要一次性改大量功能。
3. **代码注释**：尽量多写中文注释，方便定位和查找；文档要更新，**着重记录错误经历和修改过程**。
4. **提交规则**：每次提交 commit 到本地；默认**不打 tag、不 push**，除非用户明确要求。
5. **语言**：全程中文（含注释、文档、代码里的说明文字）。
6. **安全**：默认 full access 跑命令，但避免执行会大规模破坏电脑的指令。
7. **当前改造目标（用户原话摘要）**：
   - 保留模板模式原界面（尤其后台运行），点击不同功能卡片 → 进入详细引导界面；其他模式 UI 去掉（除结果中心）——即"智慧入口"。
   - 联网学习医院财务痛点 + 神经网络/GitHub 成熟项目，引入智能能力（"财务分析大师"角色）。
   - 大胆探索 AI 方案，可开发多个版本/新框架。

---

## 📋 当前执行计划：本地知识库 + 神经网络（阶段2，2026-08-06 起）

> 目标：软件用神经网络学习本地 Excel，形成可检索、可推理的本地知识库。
> 详细设计见 DOCS.md 附录C。总体分层：V1 结构画像（零依赖）→ V2 fastembed-rs 中文 embedding 语义检索 → V2.1 BGE 交叉编码器重排 → V2.3 BGE-M3 稀疏召回实验 → V3 本地小模型解读。

1. ✅ V1 知识库 Rust 模块：扫描目录学习 文件→表→列 结构画像（列名/样例/数值统计/时间推断），SQLite 存 AppData，增量跳过未变化文件（已提交 631afaa）
2. ✅ 前端：侧边栏新增「知识库」入口（与智慧入口/结果中心平行），学习+查询页面（已提交 631afaa）
3. ✅ V2：集成 fastembed-rs（bge-small-zh / bge-large-zh），列名+样例向量化，语义检索 top_k + RRF 融合（已提交 599820f）
4. ✅ V2.1：BGE-reranker-base 交叉编码器精排（RRF 粗排 top-30 → 精排 top-k；前端加载/勾选/状态卡；修了一个致命死锁，见 DOCS.md 附录C 踩坑 1）
5. ✅ V2.2：扩展重排模型（base-int8 279MB / base-fp16 531MB / v2m3-int8 570MB，走 fastembed 自带模型 try_new_from_user_defined 加载；FP16 实测与 FP32 逐项一致、INT8 top-1 正确难负例略降；修复 hf_hub 无读超时导致的下载无限挂起 + 模型切换无效两个 bug）——本阶段提交
6. ✅ V2.3：BGE-M3 稀疏召回实验（dense + sparse + 关键字三路 RRF；kb_column_vectors 新增 sparse 列并支持老库迁移；前端模型下拉新增 BGE-M3 选项；实测：带精排三组查询与 bge-small-zh 结果完全一致，稀疏通道对「医保报销/患者联系电话」等词项精确命中查询加分明显，但纯语义问题「病人有哪些类别」无精排时反而不如 bge-small-zh——结论：作为实验选项保留，默认仍 bge-small-zh）——本阶段提交
7. ✅ 已完成 7.1 / 待做 7.2~7.3：V3 本地小模型解读（方案定稿见 DOCS.md 附录C 5.5，分三步落地）：
   - ✅ 7.1 检索结果本地解读（V3 最小可行版，2026-08-06 完成）：**llamafile**（40MB，官方 llama-server 构建在本机全崩后改选）子进程 + OpenAI 兼容 HTTP；Qwen2.5-1.5B-Instruct Q4_K_M（1.04GiB）；命令 llm_status / llm_download / llm_interpret；知识库面板"④ 本地智能解读"区；退出时回收子进程
   - ✅ 7.2 建议模式结果解读（2026-08-07 完成）：建议模式新增「🤖 AI 解读」区——把 analyze_recommendations 的精确结果 JSON 交给本地 LLM（llm_recommendations + knowledge::interpret_recommendations），生成"下一步怎么办"大白话建议；CDP 实测：红会金额 88025.68/白内障占86% 等真实数字被正确引用并给出聚焦建议
   - ✅ 7.3 用户反馈语料（2026-08-07 完成）：两个 AI 解读区（知识库④/建议模式）解读成功后显示「👍 有用 / 👎 没用」，点击把 问题+答案+rating 追加进 AppData/knowledge/feedback/feedback.jsonl（JSONL、UTF-8、含 source 与 ISO8601 时间戳），供 V4 微调（👍=正样本、👎=负样本）；命令 feedback_log / feedback_stats；Rust 单测 43 通过 + CDP 端到端落盘验证
   - ✅ 7.4 语料反哺（2026-08-07 完成）：知识库④区新增「语料反哺」区——反馈统计（总条数/👍/👎/来源分布）+「💾 导出微调语料（alpaca）」+「🧬 导出 DPO 偏好对」两个按钮；alpaca=rating1 的满意反馈转 LLaMA-Factory 单轮格式、DPO=同一问题同时有赞踩才组 chosen/rejected 偏好对；命令 feedback_export_alpaca / feedback_export_dpo（spawn_blocking）；版本 2.14.2；Rust 单测 45（44 通过+1 忽略）+ 前端 37/73/78 全绿 + CDP 端到端（写3条→导出 alpaca 2 条/DPO 1 对→磁盘校验→清理）
   - ✅ 7.5 训练管线脚手架（2026-08-07 完成）：training/ 目录新增 V4 微调脚手架——README 三步流程（软件导出语料→LLaMA-Factory 微调→GGUF 导回）、dataset_info.json（登记 feedback_alpaca/feedback_dpo）、sft_lora_qwen25_15b.yaml + dpo_lora_qwen25_15b.yaml（Qwen2.5-1.5B LoRA/QLoRA 开箱配置）、export_gguf.ps1（合并→GGUF→复制进 %LOCALAPPDATA%\com.filesearcher.app\knowledge\llm\）；DOCS.md 5.6 补实操核验（Datawhale base-llm 第12章 webui/train/Stage选DPO/dpo_zh_demo + 官方 pref_beta 0.1/pref_loss sigmoid）
   - ✅ 7.6 软件内导入微调模型（2026-08-07 完成，版本 2.14.3）：V4 闭环入口——④区新增「📥 导入微调模型」（选 GGUF→复制进 llm 目录→切换激活模型→重启服务）与「↩ 恢复默认模型」；active_model.json 持久化激活模型、坏配置自动回退默认；llm_status/ensure_server 跟随激活模型（自定义模型按 GGUF 魔数判有效）；命令 llm_import_model / llm_reset_model；Rust 单测 47 + 前端 198 全绿 + CDP 端到端（导入真实模型→UI 显示微调标记→解读用新模型启动→恢复默认→清理）
   - ✅ 7.7 知识库多轮追问（2026-08-07 完成，版本 2.14.4）：④区改对话式问答——每标签页独立历史（WeakMap）、解读成功才入史、🔄 新对话按钮；后端 chat_completion_messages 多轮消息 + build_interpret_messages（system+最近3轮+当前带字段）+ parse_history_pairs 还原；反馈语料升级 conversation 字段 + feedback_export_sharegpt 多轮导出（语料反哺区💬按钮，dataset_info 登记 feedback_sharegpt）；Rust 单测 51 + 前端 210 全绿 + CDP 端到端（两轮追问上下文连贯→带历史反馈落盘→sharegpt 导出 4 轮内容正确→清理）
8. 🔄 完成后不停：继续联网学习（embedding/微调/表格智能新论文与项目）并整理笔记；开发智能版本；V4 剩余环节=在有 GPU 的机器上用 training/ 脚手架跑真实微调（软件侧导出→训练→软件内导入 的闭环已全部打通，见 7.5/7.6）

---

## ✅ 已完成：智慧入口改造（阶段1，已提交）

1. ✅ 写入医院财务知识库 + AI 路线调研文档并提交（DOCS.md 附录A/B，已提交 6553a00）
2. ✅ 侧边栏精简：只剩「智慧入口(模板模式)+结果中心」；+新建菜单/启动默认标签/拖空兜底标签改模板
3. ✅ 模板功能卡片 → 逐步引导界面（保留下方「直接编辑模板文字」与后台执行）
4. ✅ 前端测试全绿（multi-tab 73 / template 78 / assistant-intents 37）+ cargo test 22
5. ✅ CDP 端到端验证：进智慧入口→点卡片→填引导→后台生成标签执行→提交
6. ✅ 引入智能能力（财务分析大师：口语提问→自动映射模板功能并预填字段，已提交 c6e582e）
7. ✅ 智慧入口功能回归修复（2026-08-07，v2.3 重合检查）：presence/count/aggregate/search 恢复「从 Excel 区域读取关键字」（源文件/表/范围 + batch_search_excel），并补回 v2.3 的「指定列/指定表」（scope 步骤）、「关联校验」（link 步骤）、聚合「去重/合计」字段（aggInput 步骤）；CDP 端到端验证 11 万行大名单（指定列 D + 关联校验：戴光定=是/陈银=否 正确过滤）；前端测试 226 全绿

---

## 原始计划（早期开发遗留，保留存档）

# 医院 Excel 检索与报告生成系统 — 实施计划

## 目标
将现有的"文件关键字检索工具"升级为支持医院 Excel 文件的智能检索系统：
1. 搜索 Excel 文件，支持精确匹配和关联匹配
2. 从多个 Excel 中提取相关数据，合并成新 Excel，生成 Word 报告
3. 关联匹配：搜索"张三"时，通过住院号等关联字段，跨 Excel 找到所有相关就诊信息

---

## 阶段 1：添加 Excel 读写依赖
**内容：** 在 Cargo.toml 中添加：
- `calamine` — 读取 .xlsx/.xls 文件
- `rust_xlsxwriter` — 写入 .xlsx 文件
- `docx-rs` 或 `docx` — 生成 Word 报告

✅ 已完成

---

## 阶段 2：创建 Excel 搜索数据结构
**内容：** 新建 `src-tauri/src/excel_search.rs`，定义：
- `ExcelSearchResult` — 单条 Excel 搜索结果（含文件名、工作表名、行号、所有列数据）
- `ExcelSearchConfig` — 搜索配置（关键字、目录、搜索哪些列、关联匹配开关）
- `AssociativeMatch` — 关联匹配结果（主记录 + 关联记录列表）

✅ 已完成

---

## 阶段 3：实现 Excel 文件读取与解析
**内容：** 在 `excel_search.rs` 中：
- 识别 Excel 文件（`.xlsx`, `.xls`, `.xlsm`, `.csv`）
- 使用 calamine 读取所有工作表的所有行
- 将每行数据转成 `HashMap<String, String>`（列名 → 值）

**测试：** 用测试 Excel 文件验证能正确读取内容

---

## 阶段4：实现精确匹配搜索
**内容：**
- 搜索指定列（或全部列）中包含关键字的行
- 支持模糊匹配（包含）和精确匹配（完全相等）
- 返回匹配行及所在文件、工作表、行号

**测试：** 搜索一个已知关键字，验证结果正确

---

## 阶段 5：实现关联匹配
**内容：**
- 第一轮：精确匹配找到主记录（如搜索"张三"找到所有包含"张三"的行）
- 第二轮：从主记录中提取关联字段（如住院号、身份证号等）
- 第三轮：用关联字段在其他 Excel 中搜索，找到所有关联记录
- 去重合并

**测试：** 搜索"张三"，验证能通过住院号找到其他文件中的关联记录

---

## 阶段 6：实现 Excel 导出
**内容：**
- 将搜索结果（主记录 + 关联记录）合并写入新 Excel
- 分工作表：主记录一个 sheet，每个关联来源一个 sheet
- 保留原始格式（列名对齐）

**测试：** 导出后打开 Excel 验证内容正确

---

## 阶段 7：实现 Word 报告生成
**内容：**
- 生成结构化 Word 报告
- 包含：搜索摘要、主记录表格、关联记录表格、文件来源列表

**测试：** 打开生成的 Word 文档验证

---

## 阶段 8：更新前端界面
**内容：**
- 添加搜索模式选择（精确/关联）
- 添加 Excel 导出按钮
- 添加 Word 报告生成按钮
- 显示关联匹配结果

**测试：** 完整流程端到端测试

---

## 阶段 9：集成测试与优化
**内容：**
- 用真实医院 Excel 数据测试
- 性能优化
- 错误处理完善

**测试：** 全功能测试

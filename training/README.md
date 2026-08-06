# V4 训练管线（语料 → 微调 → GGUF 导回软件）

> 目标：把软件里沉淀的本地反馈语料（7.3 收集 + 7.4 导出）真正微调进 Qwen2.5-1.5B，
> 让模型越来越懂"这家医院的财务口径"。全程离线、可复现。
> 前置知识见 DOCS.md 附录C 5.6（LLaMA-Factory / Unsloth / QLoRA / DPO）。

## 整体流程（3 步）

1. **导出语料**（在软件里完成）：
   - 知识库面板 → ④ 本地智能解读 → 「语料反哺」区
   - 「💾 导出微调语料（alpaca）」→ 得到 `feedback_alpaca_<时间戳>.json`（SFT 正样本）
   - 「🧬 导出 DPO 偏好对」→ 得到 `feedback_dpo_<时间戳>.json`（偏好对齐）
   - 把两个文件拷到本目录 `data/`，并改名为 `feedback_alpaca.json` / `feedback_dpo.json`（见 data/README.md）。
2. **微调**（有 GPU 的电脑，或云 GPU；纯 CPU 建议用 Unsloth 4bit 或先只做推理）：
   - 安装 LLaMA-Factory：`git clone https://github.com/hiyouga/LLaMA-Factory && cd LLaMA-Factory && pip install -e .[metrics]`
   - 把 `data/` 里的语料复制进 LLaMA-Factory 的 `data/`，并把本目录的 `dataset_info.json` 合并到它的 `data/dataset_info.json`
   - 先 SFT：`llamafactory-cli train sft_lora_qwen25_15b.yaml`
   - 语料够多（同题有赞有踩）再 DPO：`llamafactory-cli train dpo_lora_qwen25_15b.yaml`
3. **导回软件**：
   - 运行 `powershell -File export_gguf.ps1`：合并 LoRA → 转 GGUF → 复制到 `%LOCALAPPDATA%\com.filesearcher.app\knowledge\llm\`
   - 重启软件，④ 区「检测状态」会看到模型文件已更新；直接对话验证效果，不满意就换回旧 GGUF（改名备份）。

## 数据格式（LLaMA-Factory）

- alpaca（SFT）：每条约 `{"instruction": 问题, "input": "", "output": 满意答案}`
- dpo（偏好对齐）：每条约 `{"instruction": 问题, "input": "", "chosen": 👍答案, "rejected": 👎答案}`
- 在 `dataset_info.json` 里登记 key 后，yaml 里 `dataset: <key>` 即可引用（columns 映射 prompt/query/response/(chosen/rejected)）

## 参数说明（默认值来自官方 DPO 文档与社区实践）

| 参数 | SFT | DPO | 说明 |
| --- | --- | --- | --- |
| lora_rank / lora_alpha | 8 / 16 | 8 / 16 | LoRA 秩（语料少用 8，语料多可升 16/32） |
| learning_rate | 1e-4 | 1e-4 | DPO 一般 ≤ SFT |
| num_train_epochs | 3 | 3 | 语料少就 1~3，看 loss 收敛 |
| per_device_train_batch_size | 1 | 1 | 显存小就 1 + 加大梯度累积 |
| gradient_accumulation_steps | 16 | 16 | 等效 batch = 1×16 |
| cutoff_len | 2048 | 2048 | 财务问答通常 < 500 token，2048 够用 |
| pref_beta | - | 0.1 | DPO KL 惩罚强度（官方参考值） |
| quantization_bit | 4（QLoRA） | 4（QLoRA） | 4G 显存跑 Qwen2.5-1.5B 的关键 |

## 常见坑（经验记录）

- **LLaMA-Factory 版本变动**：`examples/` 里的 yaml 文件名会随版本改（如 qwen2_5_lora_dpo.yaml → qwen3_lora_dpo.yaml），
  跑之前先 `llamafactory-cli version` 并对照官方 examples 目录。
- **DPO 必须成对**：同一问题没有同时出现过👍和👎时，导出的 dpo 文件会是空的，LLaMA-Factory 会报数据错误——
  先检查 `feedback_dpo_*.json` 条数再开训。
- **GGUF 转换需要 llama.cpp**：LLaMA-Factory 的 `llamafactory-cli export --export_size 4` 直接产出 Q4_0 GGUF；
  想要 Q4_K_M 可再用 llama.cpp 的 `llama-quantize.exe` 转一次（见 export_gguf.ps1 注释）。
- **替换模型前先停软件**：`knowledge\llm\` 下的 GGUF 被运行时占用，替换前先关掉 file-searcher 进程；旧文件改名备份以便回滚。
- **训练数据隐私**：语料只含问题与答案文本（无文件路径/患者名），训练/导出均在本地或自选云环境进行。
- **50 条只能验证链路，不能验证效果**：小样本 × 3 epoch 只能证明「训练→保存→加载→推理」链路通了；真实效果要 5k~50k 条高质量语料 × 1~2 epoch，并加 val_size 做 eval + early stopping。
- **Python 3.13+ 踩坑**：datasets 4.x 与新版 pickle 签名不兼容会报 `Pickler._batch_setitems() takes 2 positional arguments but 3 were given`，建议直接用 Python 3.11/3.12 装 LLaMA-Factory，省去 monkey patch。
- **版本检查太严**：装完跑 train 报依赖 version mismatch，先设 `$env:DISABLE_VERSION_CHECK="1"`。
- **LoRA 推理慢 5 倍是正常的**：adapter 未合并时每层多两次低秩 matmul；`llamafactory-cli export` 合并回 base 后速度恢复，export_gguf.ps1 第一步就是合并。
- **显存 OOM**：batch 降到 2/1 + `gradient_checkpointing: true` + `paged_optimizers: paged_adamw_8bit`。

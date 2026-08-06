# 训练语料目录

把软件「语料反哺」导出的两个文件放到这里并改成固定文件名：

- `feedback_alpaca.json` ← 从「💾 导出微调语料（alpaca）」得到（SFT 正样本）
- `feedback_dpo.json` ← 从「🧬 导出 DPO 偏好对」得到（偏好对齐）

然后：
1. 把这两个文件复制进 LLaMA-Factory 的 `data/` 目录；
2. 把上级目录的 `dataset_info.json` 内容合并进 LLaMA-Factory 的 `data/dataset_info.json`
   （注意不要覆盖它自带的条目，只追加 feedback_alpaca / feedback_dpo 两个 key）；
3. 按 training/README.md 运行训练。

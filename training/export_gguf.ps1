# 把微调好的 LoRA 合并并导出 GGUF，复制到软件模型目录
# 用法：powershell -File export_gguf.ps1 -AdapterDir "saves/qwen25-15b-fs-sft"
# 前置：LLaMA-Factory 已安装（llamafactory-cli export 需要 llama.cpp 的 convert_hf_to_gguf）
param(
    [string]$AdapterDir = "saves/qwen25-15b-fs-sft",
    [string]$BaseModel = "Qwen/Qwen2.5-1.5B-Instruct",
    [string]$OutDir = "gguf_out",
    [string]$Quant = "Q4_K_M"
)

Write-Host "1/3 合并 LoRA 并导出 GGUF（LLaMA-Factory export，Q4_0）..."
# export_size 4 = Q4_0；想要 Q4_K_M 需再走 llama-quantize（见下方可选步骤）
llamafactory-cli export `
    --model_name_or_path $BaseModel `
    --adapter_name_or_path $AdapterDir `
    --template qwen `
    --finetuning_type lora `
    --export_dir $OutDir `
    --export_size 4 `
    --export_legacy_format false
if ($LASTEXITCODE -ne 0) { Write-Host "❌ 合并导出失败，请检查参数与 llama.cpp 环境"; exit 1 }

# 可选：Q4_K_M 重量化（如果 llama-quantize.exe 在 PATH 里）
$gguf = Get-ChildItem $OutDir -Recurse -Filter "*.gguf" | Where-Object { $_.Name -notmatch "q4_k_m" } | Select-Object -First 1
if ($Quant -ne "Q4_0" -and (Get-Command llama-quantize -ErrorAction SilentlyContinue)) {
    Write-Host "2/3 用 llama-quantize 转成 $Quant ..."
    llama-quantize $gguf.FullName (Join-Path $gguf.DirectoryName "qwen25-fs-$Quant.gguf") $Quant
    if ($LASTEXITCODE -eq 0) { $gguf = Get-ChildItem $gguf.DirectoryName -Filter "*$Quant.gguf" | Select-Object -First 1 }
}

# 复制到软件模型目录（替换前请先关闭 file-searcher，避免文件占用）
Write-Host "3/3 复制到软件模型目录 ..."
$targetDir = Join-Path $env:LOCALAPPDATA "com.filesearcher.app\knowledge\llm"
New-Item -ItemType Directory -Force -Path $targetDir | Out-Null
$dest = Join-Path $targetDir "qwen2.5-1.5b-instruct-finetuned-$Quant.gguf"
Copy-Item $gguf.FullName $dest -Force
Write-Host "✅ 完成：$dest"
Write-Host "重启软件后，知识库④区「检测状态」即可看到新模型；想回滚就删除该文件并恢复旧 GGUF 文件名。"

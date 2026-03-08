# LM Studio Benchmark

使用 `uv` 在隔离环境里连接本地 LM Studio API，选择模型、批量翻译数据集、记录耗时，并导出 Excel。

请求发给模型时只包含两部分：

- 系统提示词
- 当前分段真正需要翻译的文本内容

像 `segment_id`、`category`、Excel 用的统计字段都只保留在本地结果里，不会传给模型。

## Quick Start

```bash
uv sync
uv run lmstudio-benchmark models
uv run lmstudio-benchmark run --target-language English
uv run lmstudio-benchmark report --target-language English
```

默认连接地址是 `http://127.0.0.1:1234`，默认数据集是 `datasets/linux_do_rules_v2601141640.json`。

运行结果会输出到 `runs/<timestamp>_<model>_<dataset>/`，其中包括：

- `benchmark.xlsx`
- `results.jsonl`
- `summary.json`
- `translations.json`

`benchmark.xlsx` 现在包含：

- `review` 工作表：原文、参考译文、模型输出、人工评分、人工备注
- `summary` 工作表：整次跑分汇总
- `results` 工作表：详细耗时、token、吞吐量指标

如果你想把更强模型的译文一起放进同一个 Excel，当作参考译文：

```bash
uv run lmstudio-benchmark run \
  --model liquid/lfm2.5-1.2b \
  --reference-model mistralai/ministral-3-3b \
  --target-language English
```

如果数据集某个分段本身已经带了 `reference_translation` 字段，脚本会优先把它写进 Excel。

## Recommended Workflow

推荐流程是一次只跑一个模型，等你觉得模型都选完了，再统一汇总。

1. 跑第一个模型：

```bash
uv run lmstudio-benchmark run \
  --model liquid/lfm2.5-1.2b \
  --target-language English
```

2. 跑第二个模型：

```bash
uv run lmstudio-benchmark run \
  --model mistralai/ministral-3-3b \
  --target-language English
```

3. 跑完以后，自动把每个模型“最新一次运行”汇总成一张横向对比 Excel：

```bash
uv run lmstudio-benchmark report --target-language English
```

`report` 会从 `runs/` 目录读取历史结果，并输出一个新的比较文件到 `reports/` 目录。

汇总 Excel 包含：

- `comparison`：给人看的横向对比总表
- `long_results`：给评分模型读取的长表输入
- `judge_results`：在线评分模型只需要填写这个表里的评分列
- `judge_summary`：按模型自动汇总评分结果
- `model_summary`：每个模型的原始速度和运行指标
- `report_meta`：评分规则、填写约束、工作簿说明

如果你只想汇总部分模型：

```bash
uv run lmstudio-benchmark report \
  --target-language English \
  --model liquid/lfm2.5-1.2b \
  --model mistralai/ministral-3-3b
```

## Sanitize Existing Results

如果 reasoning 模型在译文里输出了 `<think>...</think>`，可以直接清理已有结果并回写：

```bash
uv run lmstudio-benchmark sanitize
```

只清理某一个已有 run：

```bash
uv run lmstudio-benchmark sanitize \
  --run-dir runs/20260308_010832_deepseek-deepseek-r1-0528-qwen3-8b_linux_do_rules_v2601141640
```

先看哪些 run 会被修改：

```bash
uv run lmstudio-benchmark sanitize --dry-run
```

这个命令会更新每个 run 下的：

- `results.jsonl`
- `translations.json`
- `summary.json`
- `benchmark.xlsx`

清理完后，再跑一次：

```bash
uv run lmstudio-benchmark report --target-language English
```

这样汇总 Excel 也会变成干净版本。

# MATLAB 数据导入与预处理

## 第一个工具：`nevPreprocessExcel`

文件：`matlab/data_import/nevPreprocessExcel.m`

虽然函数名沿用最初的 Excel 命名，当前版本已支持 Excel 工作簿和 CSV 文件。Excel 按 Sheet 逐个处理；CSV 作为一张数据表处理。所有结果统一输出到新的 `.xlsx` 工作簿。

**兼容性：MATLAB R2020b 或更新版本。**

### 快速使用

Excel：

```matlab
addpath(genpath(fullfile(pwd, 'matlab')));

result = nevPreprocessExcel('D:\TestData\CDCS_Test.xlsx');
```

CSV：

```matlab
result = nevPreprocessExcel('D:\TestData\CDCS_Test.csv');
```

默认读取 Excel 全部 Sheet，或读取整个 CSV 文件；采样间隔为 0.05 s。数值信号采用线性插值，非数值信号采用前值保持。重复时间戳默认按数值列均值合并。输出为原文件名加 `_Output.xlsx`；若文件已存在，自动使用序号后缀，不覆盖已有结果。输出工作簿包含处理结果、`QualityReport` 和 `SignalQuality`。

### 常用参数

```matlab
result = nevPreprocessExcel('CDCS_Test.csv', ...
    'SampleTime_s', 0.05, ...
    'TimeColumn', 'TestTime', ...
    'DuplicateTimePolicy', 'mean', ...
    'MaxInterpolationGap_s', 0.5);
```

| 参数 | 默认值 | 说明 |
|---|---:|---|
| `SampleTime_s` | 0.05 | 输出采样间隔，单位 s |
| `SheetNames` | `"all"` | Excel 为全部 Sheet 或指定 Sheet；CSV 仅有逻辑 Sheet `CSV_Data` |
| `TimeColumn` | 自动识别 | 手动指定时间列 |
| `SignalMap` | 空 struct | 例如 `struct('time_s','TestTime','soc_pct','BMS_SOC')` |
| `DuplicateTimePolicy` | `mean` | `mean`、`first` 或 `error` |
| `MaxInterpolationGap_s` | `Inf` | 超过该间隔不跨间隙插值 |
| `OutputFile` | 自动生成 | 指定输出 xlsx 完整路径 |
| `Overwrite` | `false` | 是否覆盖同名输出文件 |
| `MaxOutputRows` | 2,000,000 | 输出行数保护上限 |

### 信号映射与质量检查

可通过 `TimeColumn` 或 `SignalMap.time_s` 指定时间列。自动越界检查仅对单位明确的车速（km/h）和 SOC（%）提供 0–300 km/h、0–100% 的通用质量提示；不代表法规限值，也不会自动删除越界数据。

```matlab
signalMap = struct( ...
    'time_s', 'TestTime', ...
    'vehicle_speed_kph', 'VehSpd', ...
    'soc_pct', 'BMS_SOC');

result = nevPreprocessExcel('CDCS_Test.csv', 'SignalMap', signalMap);
```

使用标准字段名映射时，应确保源列实际单位符合字段约定。

### 支持的输入格式

- Excel：`.xlsx`、`.xls`、`.xlsm`、`.xlsb`、`.xltx`、`.xltm`、`.ods`。
- CSV：`.csv`，整个文件作为一张数据表处理，逻辑 Sheet 名称为 `CSV_Data`。自动识别 UTF-8/GBK 常见编码及逗号、分号、Tab 分隔符；支持首行信号名、第二行中文变量说明的双层表头。
- 其他格式（如 `.txt`、`.dat`）目前不直接支持，需要先转换为 Excel 或 CSV。

### 处理规则

1. 原始文件不会被修改。
2. 无效时间行剔除并记录；时间乱序时先排序并记录。
3. 重复时间戳按配置合并，非数值列保留第一条。
4. 数值信号只在相邻样本均有效时进行线性插值。
5. 设置有限的 `MaxInterpolationGap_s` 可避免跨越长时间采样中断插值。
6. 原始采样点若恰好落在输出网格上，即使相邻间隔过大也会保留。
7. 数值时间按秒处理；datetime/duration 和可识别格式的文本时间转换为首个有效样本起算的相对秒数。支持例如 `[2026-12-14 11:02:59]` 的方括号时间戳。

### 运行测试

在仓库根目录执行：

```matlab
run_matlab_tests
```

当前测试覆盖：固定步长插值、CSV 输入、GBK 双层表头及文本时间戳、重复时间戳、输出文件防覆盖、多 Sheet、长间隔保护和自定义信号映射。

## 后续迭代

- 增加采集信号别名库和信号映射配置文件。
- 增加异常值规则、数据可视化和批处理入口。
- 增加不同试验方案专用的数据质量规则。

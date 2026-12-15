# MATLAB 数据导入与预处理

## 第一个工具：`nevPreprocessExcel`

文件：`matlab/data_import/nevPreprocessExcel.m`

用于读取新能源汽车 CD/CS 试验 Excel 数据，检查时间序列和数值信号，并将数据重采样到固定时间间隔。

**兼容性：MATLAB R2020b 或更新版本。** 本工具使用 `readtable(...,'VariableNamingRule','preserve')` 保留 Excel 原始列名。

### 快速使用

在 MATLAB 当前工作目录切换到仓库根目录，运行：

```matlab
addpath(genpath('matlab'));

result = nevPreprocessExcel('D:\TestData\CDCS_Test.xlsx');
```

默认参数：

- 读取工作簿内全部 Sheet。
- 自动识别 `Time`、`Time_s`、`Time (s)`、`TimeSec`、`TestTime`、`RelativeTime`、`时间`、`运行时间` 等时间列名称。
- 默认重采样间隔为 0.05 s。
- 数值信号采用线性插值；非数值列采用前值保持。
- 重复时间戳默认按数值列均值合并。
- 默认输出为原文件名加 `_Output.xlsx`；若文件已存在，自动使用 `_2`、`_3` 等后缀，不覆盖原结果。
- 输出工作簿包含各 Sheet 的重采样结果、`QualityReport` 和 `SignalQuality`。

### 常用参数

```matlab
result = nevPreprocessExcel('CDCS_Test.xlsx', ...
    'SampleTime_s', 0.05, ...
    'TimeColumn', 'TestTime', ...
    'DuplicateTimePolicy', 'mean', ...
    'MaxInterpolationGap_s', 0.5);
```

| 参数 | 默认值 | 说明 |
|---|---:|---|
| `SampleTime_s` | 0.05 | 输出采样间隔，单位 s |
| `SheetNames` | `"all"` | 全部 Sheet 或指定 Sheet 名称 |
| `TimeColumn` | 自动识别 | 手动指定时间列时优先使用 |
| `SignalMap` | 空 struct | 例如 `struct('time_s','TestTime','soc_pct','BMS_SOC')` |
| `DuplicateTimePolicy` | `mean` | `mean`、`first` 或 `error` |
| `MaxInterpolationGap_s` | `Inf` | 大于该时间间隔时不跨间隙插值；默认无限制 |
| `OutputFile` | 自动生成 | 指定输出 xlsx 完整路径 |
| `Overwrite` | `false` | 是否覆盖同名输出文件 |
| `MaxOutputRows` | 2,000,000 | 防止采样间隔过小导致输出过大 |

### 信号识别与质量检查

时间列支持自动识别；也可以通过 `TimeColumn` 或 `SignalMap.time_s` 指定。自动越界检查仅对单位明确的车速（km/h）和 SOC（%）信号提供 0–300 km/h、0–100% 的通用提示。单位不明确的列不会自动套用范围；这些范围仅用于数据质量提示，不是法规限值，也不会自动删除越界数据。

`SignalMap` 示例：

```matlab
signalMap = struct( ...
    'time_s', 'TestTime', ...
    'vehicle_speed_kph', 'VehSpd', ...
    'soc_pct', 'BMS_SOC');

result = nevPreprocessExcel('CDCS_Test.xlsx', ...
    'SignalMap', signalMap);
```

使用 `vehicle_speed_kph`、`soc_pct` 等标准字段名映射时，应确保对应源列的实际单位分别为 km/h 和 %。

### 重要处理规则

1. 原始文件不会被修改。
2. 无效时间行会被剔除，并记录在 `QualityReport`。
3. 数据按时间升序排列；非单调时间步会记录在报告中。
4. 重复时间戳按配置合并；数值列可取均值，非数值列保留第一条。
5. 数值信号只在相邻两个原始样本均有效时插值，因此不会跨越 NaN 样本自动补值。
6. 设置有限的 `MaxInterpolationGap_s` 可避免跨越较长采样中断进行插值；若不设置，默认允许所有相邻有效时间点之间插值。
7. 原始采样点若恰好落在输出时间网格上，即使相邻间隙过大，也会保留该原始点。
8. 数值型时间按秒处理；datetime/duration 时间会转换为从首个有效样本开始的相对秒数。文本型时间列需要先转换为数值、datetime 或 duration。

### 返回值

`result` 结构体包含：

- `InputFile`：输入文件路径。
- `OutputFile`：输出文件路径。
- `ProcessedSheets`：成功处理的输出 Sheet 名称。
- `QualityReport`：按 Sheet 汇总的数据质量结果。
- `SignalQuality`：各数值信号的缺失、非有限值、最大/最小值和越界数量。
- `SampleTime_s`：实际使用的输出采样间隔。

### 运行测试

在仓库根目录运行：

```matlab
addpath(genpath('matlab'));
results = runtests('matlab/tests');
table(results)
```

## 后续迭代

- 增加更全面的采集信号别名库和信号映射配置文件。
- 增加异常值规则、数据可视化和批处理入口。
- 增加针对不同试验方案的专用数据质量规则。

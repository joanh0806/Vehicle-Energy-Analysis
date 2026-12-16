# 用户指南

## 第一个工具：试验数据读取与预处理（MATLAB）

**兼容性：MATLAB R2020b 或更新版本。**

支持 Excel 工作簿和 CSV 输入。Excel 按 Sheet 处理；CSV 作为一张数据表处理。输出统一为 Excel 工作簿。

### 1. 准备数据

支持 `.xlsx`、`.xls`、`.xlsm`、`.xlsb`、`.xltx`、`.xltm`、`.ods` 和 `.csv`。

时间列建议使用秒为单位的数值，并命名为 `Time`、`Time_s`、`Time (s)` 或 `TestTime`。其他信号可保留采集系统原始列名。CSV 自动识别常见 UTF-8/GBK 编码，并支持首行变量名、第二行中文变量说明的双层表头；文本时间戳可识别常见日期时间格式（包括带方括号的时间值），并转换为相对秒数。

### 2. 调用工具

在 MATLAB 中切换到仓库根目录：

```matlab
addpath(genpath(fullfile(pwd, 'matlab')));

% Excel
result = nevPreprocessExcel('D:\TestData\CDCS_Test.xlsx', ...
    'SampleTime_s', 0.05);

% CSV
% result = nevPreprocessExcel('D:\TestData\CDCS_Test.csv', ...
%     'SampleTime_s', 0.05);
```

默认处理 Excel 的所有 Sheet，或 CSV 的全部数据。指定时间列或采集信号列名时，可传入 `TimeColumn` 或 `SignalMap`。完整参数说明见 [MATLAB 数据导入与预处理](../matlab/data_import/README.md)。

### 3. 查看输出

默认输出文件为 `CDCS_Test_Output.xlsx`。原文件不会被修改；若默认输出文件已存在，工具会自动生成带序号的新文件名。

输出工作簿包括：

- 每个成功处理 Sheet 对应的 `*_Resampled` 数据表；CSV 对应 `CSV_Data_Resampled`。
- `QualityReport`：各 Sheet 的处理状态、无效时间行、重复时间戳、非单调时间步和缺失数据统计。
- `SignalQuality`：数值信号的缺失值、非有限值、最小值、最大值和已配置的通用范围检查。

### 4. 结果使用注意事项

- 默认采样间隔为 0.05 s，可根据试验方案调整。
- 线性插值仅用于相邻且均有效的数值样本；建议根据采样特性设置 `MaxInterpolationGap_s`。
- 原始采样点若落在固定时间网格上，即使其相邻时间间隔较大也会保留。
- 自动越界检查仅对单位明确的车速（km/h）和 SOC（%）信号提供通用提示，不代表法规判定。
- 应先检查 `QualityReport`，确认时间轴、重复点和缺失数据处理结果符合试验分析要求，再使用输出数据进行能耗计算。
- 不要将含公司内部或客户信息的原始试验文件上传到公开仓库。

# MATLAB 工具

MATLAB 实现按职责划分目录。当前首个可运行工具为 `data_import/nevPreprocessExcel.m`，用于 Excel 试验数据读取、数据质量检查和固定步长重采样。

**当前工具最低兼容版本：MATLAB R2020b。**

## 快速使用

在仓库根目录打开 MATLAB：

```matlab
addpath(genpath('matlab'));
result = nevPreprocessExcel('D:\TestData\CDCS_Test.xlsx');
```

详细参数见 [data_import/README.md](data_import/README.md)。

## 模块约定

每个公开函数应包含中文/英文说明、输入输出单位、参数默认值、异常条件和最小调用示例。建议优先使用 MATLAB `arguments` 块或 `inputParser` 进行参数校验，并为关键计算编写 `matlab.unittest` 测试。

## 运行测试

```matlab
addpath(genpath('matlab'));
results = runtests('matlab/tests');
table(results)
```

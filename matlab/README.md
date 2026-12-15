# MATLAB 工具

MATLAB 实现按职责划分目录。当前首个工具为 `data_import/nevPreprocessExcel.m`，用于 Excel 试验数据读取、数据质量检查和固定步长重采样。

**最低兼容版本：MATLAB R2020b。**

## 快速使用

在仓库根目录打开 MATLAB：

```matlab
addpath(genpath(fullfile(pwd, 'matlab')));
result = nevPreprocessExcel('D:\TestData\CDCS_Test.xlsx');
```

详细参数见 [data_import/README.md](data_import/README.md)。

## 运行测试

推荐在仓库根目录执行：

```matlab
run_matlab_tests
```

该脚本使用自身所在目录定位测试文件，避免相对路径被 MATLAB 解释为包或测试实体。

## 模块约定

每个公开函数应包含中文/英文说明、输入输出单位、参数默认值、异常条件和最小调用示例。关键计算应配套 `matlab.unittest` 测试。

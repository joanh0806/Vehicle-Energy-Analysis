# Vehicle Energy Analysis

**新能源汽车 CD/CS 试验数据处理与能耗分析工具箱**  
*NEV CD/CS Test Data Processing and Energy Analysis Toolkit*

本项目用于沉淀新能源汽车 CD（Charge-Depleting）/CS（Charge-Sustaining）试验数据处理、能耗计算、结果可视化和报告输出工具。采用模块化设计，初期支持 MATLAB 与 Python，逐步形成可复用、可测试、可扩展的工程工具集。

> 当前为个人工程工具项目。法规口径、试验边界条件和计算方法应以项目适用的有效标准及试验大纲为准；工具输出不替代法规符合性判定或正式试验报告。

## 当前版本

### MATLAB 数据读取与预处理 V1.0

入口函数：`matlab/data_import/nevPreprocessExcel.m`

- 读取 Excel 工作簿中的全部或指定 Sheet。
- 自动识别常见时间列名，也支持显式列名映射。
- 将变步长数据重采样到指定固定间隔，默认 0.05 s。
- 数值信号线性插值，非数值信号前值保持。
- 检查无效时间、非单调时间、重复时间戳、缺失值和车速/SOC 通用范围。
- 输出原文件名加 `_Output.xlsx`，包含数据结果及质量报告。
- 不修改源文件；默认不覆盖已有输出文件。

快速调用：

```matlab
addpath(genpath('matlab'));

result = nevPreprocessExcel('D:\TestData\CDCS_Test.xlsx', ...
    'SampleTime_s', 0.05);
```

详细说明见 [MATLAB 数据导入与预处理](matlab/data_import/README.md)，合成数据示例见 [run_preprocessing_example.m](examples/matlab/run_preprocessing_example.m)。

## 功能规划

| 模块 | 计划能力 | 状态 |
|---|---|---|
| 数据导入与预处理 | Excel 多 Sheet 读取、列名映射、数据质量检查、固定步长重采样 | MATLAB V1.0 |
| CD/CS 分析 | CD/CS 阶段识别、阶段切换点提取 | 规划中 |
| SOC 分析 | SOC 曲线、窗口统计、SOC 平衡性分析 | 规划中 |
| 能耗计算 | 电量、燃油量、阶段能耗及汇总指标 | 规划中 |
| 可视化 | 车速、SOC、电功率、燃油消耗等曲线 | 规划中 |
| 报告输出 | 汇总表、图表与批量结果导出 | 规划中 |
| Python 版本 | 逐步实现与 MATLAB 核心能力对齐 | 规划中 |

## 项目结构

```text
Vehicle-Energy-Analysis/
├── .github/workflows/       # 自动化检查流程
├── config/                  # 默认配置与信号映射模板
├── docs/                    # 方法说明、数据字典和用户指南
├── examples/                # 合成数据与演示脚本
├── matlab/
│   ├── common/
│   ├── data_import/          # Excel 数据读取与预处理
│   ├── data_process/
│   ├── cd_cs/
│   ├── energy/
│   ├── plotting/
│   ├── report/
│   └── tests/
└── python/
    ├── src/nev_cdcs/         # Python 包源码
    └── tests/
```

## 开发约定

1. **先定义输入与输出，再实现算法。** 每个工具应说明输入文件、必需信号、单位、采样要求、参数和输出字段。
2. **计算逻辑与法规参数分离。** 不将 SOC 阈值、阶段识别阈值、修正系数或法规版本硬编码在核心算法中；通过配置或函数参数传入。
3. **单位显式化。** 变量名或文档应体现单位，例如 `time_s`、`vehicle_speed_kph`、`battery_power_kw`。
4. **保留数据可追溯性。** 记录原始文件名、处理参数、软件版本及异常处理信息；不静默覆盖原始数据。
5. **测试优先。** 对边界条件、单位换算、时间轴重复/缺失、阶段切换和能耗积分建立测试。
6. **保护数据。** 不提交公司内部数据、客户资料、未公开车型信息、内部报告、访问令牌或个人信息。公开示例使用合成数据或明确获准公开的数据。

## 测试

MATLAB 单元测试位于 `matlab/tests/`，可在 MATLAB 中运行：

```matlab
addpath(genpath('matlab'));
results = runtests('matlab/tests');
table(results)
```

Python 测试：

```bash
python -m pip install -e "python/.[dev]"
python -m pytest python/tests
```

## 版本规划

- `0.1.0`：项目结构与 MATLAB Excel 数据读取、预处理工具。
- `0.2.0`：CD/CS 阶段识别与 SOC 分析。
- `0.3.0`：能耗计算及结果汇总。
- `0.4.0`：可视化与批量报告输出。

## License

项目尚未选择开源许可证。正式公开发布前，请确认代码权属及依赖许可证，并补充合适的 `LICENSE` 文件。

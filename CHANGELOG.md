# Changelog

本文件记录项目的重要变更。

## 2026-12-16

### Fixed
- 修复车辆采集 CSV 的 GBK 编码、双层表头和方括号文本时间戳导入问题。
- 增加相应 MATLAB 回归测试，验证文本时间转换及倒序时间数据排序。

## 2026-12-15

### Added
- 初始化 MATLAB / Python 双语言项目目录。
- 增加 MATLAB `nevPreprocessExcel`，支持 Excel 多 Sheet 与 CSV 单表读取。
- 增加时间列识别、数据质量检查、固定步长重采样和结果质量报告。
- 增加 MATLAB 单元测试与合成数据示例。

### Changed
- 更新数据导入说明，明确 Excel/CSV 输入约定。
- 修正 MATLAB 测试运行入口，使用 `run_matlab_tests`。
- 默认重复时间戳策略为数值列取均值。

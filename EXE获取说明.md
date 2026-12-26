# 不安装 Python 的 EXE 版本获取方法

当前工作区不能直接运行 Windows 打包器，因此这里提供了 Windows 云构建工作流。你的日常电脑不需要安装 Python。

## 一次性获取 EXE
1. 登录 GitHub，创建一个新的空仓库（Repository）。
2. 将本项目解压后的全部文件上传到仓库，包含隐藏目录 `.github/workflows/build-windows-exe.yml`。
3. 打开仓库的 Actions 页面，选择 `Build Windows EXE`。
4. 点击 `Run workflow`，等待 Windows 构建完成。
5. 在完成的工作流页面底部 Artifacts 下载 `LimitUpHunter-Windows-EXE`，解压得到 `LimitUpHunter.exe`。

## 日常使用
- 将 `LimitUpHunter.exe` 放在一个固定文件夹中。
- 双击运行；结果会保存在 EXE 同目录下的 `output` 文件夹，日志在 `logs` 文件夹。
- 需要每天自动运行时，在 Windows 任务计划程序中创建工作日 09:26 的任务，程序路径指向该 EXE。
- 电脑必须开机、未睡眠且网络正常。

## 说明
- 本项目仍依赖第三方行情服务，EXE 不代表行情服务离线可用。
- 首次运行可能被 Windows Defender / SmartScreen 提示未知发布者；只从你自己构建的仓库下载并核验文件。
- 当前版本仍是规则评分工具，不是经过回测校准的涨停概率模型。
- EXE 打包成功不代表行情字段永远稳定；接口变化时仍需更新程序。

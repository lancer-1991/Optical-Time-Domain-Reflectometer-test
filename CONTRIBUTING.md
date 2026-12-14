# 模拟 OTDR 学习器 · OTDR Simulator · Contributing

[中文](README.md) · [English](README.en.md) · [Issues](https://github.com/lancer-1991/Optical-Time-Domain-Reflectometer-test/issues/new/choose)

## 复现问题 · Reproduce

从 examples 中的示例开始，说明预期和实际结果。请勿上传现场报告、真实站名、测试人或客户资料。

Start with the supplied example. Describe expected and actual behavior. Keep field reports, site names, technician identities and customer data private.

- 模板行号、长度单位和接头数 / Row, units and splice count

## 验证 · Verify

在仓库根目录执行。Windows · Developer PowerShell · .NET Framework 4.8 Developer Pack。建议使用独立的 Python 虚拟环境。

Run from the repository root with Windows · Developer PowerShell · .NET Framework 4.8 Developer Pack. Isolate Python dependencies in a virtual environment.

```powershell
msbuild OtdrSimulator.csproj /t:Rebuild /p:Configuration=Release
powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests/Smoke.ps1
```

仅供教学。所有模拟输出均不得用作现场测量或验收依据。未验证图形界面和全部报告导出。

For education only. Simulated outputs cannot establish field measurements or acceptance. GUI and full report export are outside these checks.

## Pull request

一次修改聚焦一个问题，补充回归测试。提交前检查 git diff --cached，列出已测试的平台和仍待验证的部分。

Keep changes focused and include a regression test. Review the staged diff and identify tested platforms and gaps.

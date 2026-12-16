# 模拟 OTDR 学习器

[简体中文](README.md) · [English](README.en.md) · [Contributing](CONTRIBUTING.md) · [更新记录](CHANGELOG.md)

一个 Windows WinForms 光时域反射仪（OTDR）教学模拟器。支持从 Excel 批量导入任务，生成模拟 SOR 曲线、OTDR 报告 PDF，以及综合测试记录 Excel。

**生成的曲线、损耗、光功率和报告属于模拟数据，仅用于学习和演示，不能用于证明现场测量结果或用于工程验收。** PDF 中的曲线是示意图，同一条光纤的 PDF 和 SOR 波形可能不同。

## 官方 Windows 下载

从 [GitHub Releases](https://github.com/lancer-1991/Optical-Time-Domain-Reflectometer-test/releases/latest) 下载 ZIP，解压并运行 EXE。首次运行请通过 [邮件申请授权码](mailto:zhenglan876@gmail.com)，并附上授权窗口显示的设备码。收到授权码后粘贴到窗口即可离线激活。授权绑定当前 Windows 安装。

仓库源码继续以 MIT 许可证公开，按下方默认指令自行编译的版本可以直接运行。维护者可添加 /p:RequireActivation=true 构建带验签的版本。

## 对照两组模拟任务

用「导入表格」打开[教学工作簿](examples/training.xlsx)，选择空目录。两组都使用第 1–2 芯，文件名不同。

| 任务 | 长度 | 接头位置 |
| --- | --- | --- |
| DEMO-01 | 2 km | 无接头 |
| DEMO-02 | 5 km | 1.5 km、3.5 km |

仅供模拟教学。对照两组曲线时，请区分接头与光纤末端。

运行方式见[贡献指南](CONTRIBUTING.md)。

## 编译与运行

使用 Windows 和 .NET Framework 4.8 Developer Pack。可在 Visual Studio 中直接打开 `OtdrSimulator.csproj`，选择 `Release` 后生成项目。也可以在 Visual Studio 的 Developer PowerShell 中运行：

```powershell
msbuild .\OtdrSimulator.csproj /t:Rebuild /p:Configuration=Release
.\bin\Release\OtdrSimulator.exe
```

已安装 .NET Framework 4.8 Developer Pack 的 Windows 也可以直接使用系统自带的 MSBuild：

```powershell
& "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\MSBuild.exe" .\OtdrSimulator.csproj /t:Rebuild /p:Configuration=Release
```

项目无需还原 NuGet 包。Microsoft Excel 桌面版仅在将综合测试记录导出为 PDF 时需要。生成 OTDR 曲线 PDF、SOR 和综合测试记录 Excel 均可独立运行。

## 批量导入

1. 打开 [空白导入模板](templates/batch-import.xlsx)，或在程序中选择「导出模板」。
2. 从第二行填写数据，同一行代表一个批量生成任务。长度单位为 km，芯序范围为 1 到 288。没有接头时将「事件(接头)」填为 `0`。起始时间按年、月、日、时、分、秒分别填写。
3. 保存后用「导入表格」导入，指定输出目录并选择需要的文件格式。同一个输出目录里，请给不同任务使用不同的「文件名称」或芯序，避免覆盖同名文件。

## 许可证

[MIT License](LICENSE)。

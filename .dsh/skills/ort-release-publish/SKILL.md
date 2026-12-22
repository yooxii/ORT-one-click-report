---
name: ort-release-publish
description: 为 ORT一键报告编译 Release、以完整四段版本打包，并发布到公司共享更新目录。
---

# ORT Release 编译与共享目录发布

在仓库根目录运行 `tools/make-release.ps1`，默认会重新构建 Release、生成本地包并同步共享目录。

## 发布规则

- 用 Visual Studio 完整 MSBuild。优先通过 vswhere 查找，不使用 `dotnet msbuild` 构建含 COM 引用的主程序。
- 版本取正式 `AssemblyVersion`，并核对 `AssemblyFileVersion` 与 `ApplicationVersion` 一致。
- 本地包为 `bin/ORT实验室管理系统_<完整四段版本>.zip`，包内唯一顶层目录同名。
- 共享目录为 `\\bnt56\品保部\ORT實驗資料\21. ORT Programs\7. ORTSYS`。
- 共享归档包含完整四段版本和内容哈希前缀，复制并核对 SHA-256 后才更新 `latest.json`。
- 更新包必须有主程序、更新日志和 `apply-update.ps1`。排除 Data、logs、数据库、凭据、pdb、xml 和临时锁文件，不能把发布者的本机设置带给其他电脑。
- 不改动共享目录的业务数据库和现有历史发布包。
- PowerShell 5.1 中文脚本必须保留 UTF-8 BOM。更新器当前为纯 ASCII，修改中文后同样必须加 BOM。

## 执行与验证

1. 确认没有正在占用构建输出的 ORT 进程，不擅自结束用户进程。
2. 执行 `& .\tools\make-release.ps1`。默认会编译、打包、自检并发布。
3. 单独打包可用 `-SkipBuild`，仅本地验证可加 `-SkipPublish`。跳过编译前要确认输出版本和源代码一致。
4. 实测更新器使用 `& .\Tests\test-update.ps1`，只写临时安装目录。
5. 复核共享清单版本、归档长度、SHA-256，以及包内不含 Data、logs。
6. 汇报实际共享归档路径和验证结果。失败时保留错误证据，不能宣称发布成功。

程序更新仅覆盖本机程序副本。共享路径或映射网络盘运行会提示复制到本机，避免影响其他电脑。

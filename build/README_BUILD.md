# Windows 构建

采用 Python 3.13 + PyInstaller；依赖版本固定于 requirements.txt。

```powershell
py -3.13 -m venv .venv
.venv\Scripts\python -m pip install -r requirements-dev.txt
.venv\Scripts\python -m pytest -q
build\build_gui.bat
build\build_cli.bat
```

GUI 脚本依次构建文件夹版和单文件版；CLI 独立构建。脚本优先使用仓库 .venv，否则使用 py -3.13。失败时返回非零退出码，不继续打印成功。

构建入口 build.py 使用当前解释器，路径相对于仓库计算；不依赖开发者机器上的绝对路径。生成的 spec 和中间文件位于 .artifacts。不会删除用户的 comtypes 缓存或自动升级全局 pip。

```powershell
.venv\Scripts\python build\build.py --kind all --output .artifacts\release-2.1.0
.venv\Scripts\python build\package_release.py .artifacts\release-2.1.0
```

输出文件：
- GalBGMController/GalBGMController.exe（需保留同目录 _internal）
- GalBGMController-single.exe
- GalBGMController-CLI.exe

发布前运行两个 GUI 产物的 --diagnostics <json> 和隔离配置 --smoke-test 3；检查退出码和日志。先构建到独立目录，验证后复制至版本化安装目录，再备份并更新快捷方式，避免覆盖正在使用的 exe。

## 发布检查

`package_release.py` 检查两个 GUI 的 PE 版本，对三个产物分别用临时配置执行启动与退出测试，然后生成 `upload` 中的文件夹版 ZIP、单文件 GUI、CLI 和 SHA256SUMS.txt。ZIP 附带可选的桌面快捷方式更新工具。无 Explorer 的构建机可能记录托盘不可用警告，仍会验证窗口模式下的服务启动与正常退出。真实音频验收另用 README 中的无声测试程序。

主分支仅在最新提交标题严格为 `Release v<应用版本>` 且通过版本、单测、构建和打包检查时触发自动发布。维护者需要同步更新 `app_gui.py`、`build/version_info.txt` 和 `docs/releases/v<版本>.md`。发布作业先校验下载文件的 SHA-256，再创建对应提交的 GitHub Release，不覆盖现有版本。

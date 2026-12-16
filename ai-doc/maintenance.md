# 测试、打包和 Windows 验收

## 本地验证

使用干净的虚拟环境，Windows 推荐 64 位 Python 3.13。Qt 依赖固定在 requirements.txt 中。测试用临时文件夹和替身输入设备，Windows 上会短暂安装并卸载真实钩子，不模拟真实用户输入。

```sh
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
```

仅验证核心逻辑可运行 `python -m unittest tests.test_runtime tests.test_sequence tests.test_storage`。不需要 Qt。macOS 或 Linux 会跳过 Win32 钩子生命周期用例。Qt 测试自动使用 offscreen。

## 便携包

在 macOS、Windows 或 Linux 运行以下命令。Windows 也可运行 pack.bat。

```sh
python -m pip install -r packaging/requirements.txt
python packaging/windows.py
```

1. Python 版 Zig 工具链编译 `packaging/launcher.c` 为 Windows x64 GUI 程序，链接仓库内的图标和版本资源。启动器只识别 --smoke-test 选项。
2. 从 Python 官网和 PyPI 获取固定版本的 Windows 嵌入式 Python、PySide6 Essentials 和 Shiboken。脚本用固定 SHA-256 校验，首次下载后复用 build/downloads 缓存。换版本时同步依赖文件、哈希、Python 路径识别和第三方说明。
3. 只带所需 Qt 模块和插件。独立运行库与源码放进 runtime，复制许可和使用说明，不读取仓库根目录个人 JSON。检查 PE 架构、启动器子系统、资源、运行库依赖和 ZIP 校验值。构建成功才替换 dist/QuickSkill-Windows-x64.zip。
4. 修改 Logo 或版本时，更新 quickskill 下的 SVG、版本号和 packaging/launcher.rc，运行 `python packaging/icon.py`，再在 packaging 目录运行 `python -m ziglang rc -fo launcher.res launcher.rc`，一并提交更新后的资源。若 macOS SDK 与 Zig 的 rc 链接不兼容，可在 Windows 更新资源。常规打包不依赖本机资源编译器。

GitHub Actions 的 Windows portable 工作流可手动触发，也在 PR、master 推送和 v 开头标签运行。它在 Windows 上跑单元测试，再把 ZIP 解压到带中文和空格的目录，从其他工作目录启动 exe，等待自动退出。常规构建只上传 Actions 产物。

正式发布前更新应用版本、启动器资源、使用说明和 `docs/vX.Y.Z.md`。推送与应用版本完全匹配的 `vX.Y.Z` 标签后，工作流检查 Windows 测试、打包、启动和产品版本。通过后独立发布任务核对 SHA-256，发布同一份 ZIP 和校验文件。没有对应说明文件时使用 GitHub 自动生成的发行说明。普通分支推送不会创建 Release。

## 实机验收

- 用普通权限在 Windows 10 / 11 x64 解压完整文件夹。检查 100%、150% 缩放下的明暗主题、设置、输入法、窗口最小尺寸和托盘菜单。
- 用空白记事本和英文输入法验证示例。检查触发键仍传递给前台，长按触发键只执行一次，Ctrl 组合逆序释放。键盘布局及输入法可能改变字符输出。
- 用可查看输入事件的本地测试窗口检查左、右、中、侧键。确认宏输出不会触发自身，鼠标按下和抬起成对。
- 用较长的长按和等待测试 F12、开关键、切换前台、退出和异常恢复。确认没有积压或卡键。用户实体按键或权限切换仍会影响系统输入，无法保证每个目标都接受模拟事件。
- 限制进程为 notepad.exe，在不同程序中验证不会误发。打开设置和编辑器时按监听开关键，确认不会启动。
- 测试旧配置升级、重复导入、损坏文件、只读目录、第二次启动、备份恢复。断网时手动检查更新，界面应保持可用。
- 便携包没有代码签名。跨平台结构检查不能代替 Windows 实机验收。

## 设计依据

- [Python Windows 嵌入式发行包](https://docs.python.org/3.13/using/windows.html#the-embeddable-package)
- [Python 3.13.17 下载与校验值](https://www.python.org/downloads/release/python-31317/)
- [Win32 SendInput](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-sendinput)
- [Win32 timeBeginPeriod](https://learn.microsoft.com/en-us/windows/win32/api/timeapi/nf-timeapi-timebeginperiod)

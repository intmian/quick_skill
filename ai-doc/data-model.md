# 数据、语法和迁移

## quick.json

顶层为方案名到宏数组的映射。旧条目不必有 name。编辑保留条目中的额外字段。

```json
{
  "常用": [
    {"trigger_key": "alt+q", "name": "方向组合", "sequence": ["上", "下", "Z", "等待200ms", "右", "Z"]},
    {"trigger_key": "x1", "name": "按住右键", "sequence": ["rp350"]}
  ]
}
```

加载旧版 Unicode 转义、UTF-8 和带 BOM 的 JSON。文件不存在时在内存提供默认空方案。启动不重写配置。结构错误时保留原文件并提示。单条宏语法错误可从列表修复，不能启动包含错误的方案。导入先完整检查，重名自动追加编号，不覆盖。保存使用同目录临时文件、刷新和原子替换，原内容保存在同名 .json.bak。只保留一份上次版本。

## setting.json

```json
{
  "key_interval": 0.08,
  "key_up_interval": 0.01,
  "toggle": "",
  "target": "",
  "jitter": false,
    "jitter_percent": {"interval": 15, "hold": 5, "wait": 5, "gap": 5, "rounds": 5},
  "tray": true,
  "updates": false,
  "dark": false,
  "last_profile": ""
}
```

文件沿用秒，界面和时间线用整数毫秒。旧版非空设置没有 jitter 时按 true 读取。全局开关可留空、填功能键或组合键，不能占用 F12 或与宏重复。target 是不含路径的 exe 文件名，大小写无关。last_profile 用于下次选择上次开始监听的方案。改名或删除后若找不到方案会选第一项。

## 动作

普通卡片沿用旧字符串。带重复或拆分间隔的动作保存为对象，示例如下。

单条宏的可选字段 `key_interval_ms` 和 `key_hold_ms` 分别覆盖按下间隔和默认按住时长，范围为 0～60000 的整数毫秒。缺失的项独立继承全局，0 是显式值。卡片明确指定的按住时长优先级最高。

```json
{
  "trigger_key": "alt+q",
  "sequence": ["Q", {"action": "W", "count": 3, "gap_ms": 100}, "Ctrl+E"],
  "repeat_count": 2,
  "repeat_interval_ms": 1000,
  "jitter_mode": "inherit"
}
```

- `repeat_count` 和 `count` 默认 1，包含首次，最多 999。次间隔 `gap_ms` 从释放到下一次按下计算。轮间隔 `repeat_interval_ms` 仅在两轮之间生效。最后一次沿用正常的下一步起点。拆分动作时用 `after_ms` 覆盖到下一张卡片的释放后间隔，保留原有时序。等待不允许重复。
- `jitter_mode` 可为 inherit、off、custom。custom 使用本条的 `jitter_percent`，各项为 0 到 100 的整数。interval、hold、wait、gap、rounds 分别作用于普通按下间隔、按住时长、显式等待、次间隔（含 after_ms）、轮间隔。预览使用基准值。
- 单次触发所有轮次合计最多 100 万步，含等待。旧文件仍可直接读取，使用新动作对象的文件需要新版客户端。

- 规范键名由 `sequence.py` 定义。动作之间用空格，键之间用 +，@ 后跟毫秒整数。方向键、鼠标键、等待等显示文本可以重新输入。键名大小写不代表 Shift。
- 旧等待前缀为反引号；也接收单引号加数字、空200ms、等待200ms。鼠标旧前缀 lp、rp、x1、x2 后可接毫秒。没有时长就走默认间隔，明确为 0 的旧鼠标动作仍按 0 处理。
- 普通按键下一步起点增加 max(间隔, 按住)。指定长按下一步增加指定时长。等待直接增加等待时长。前导和尾随等待有效。总时长是最后一步结束时刻。
- 1.x 允许默认按住时间超过间隔造成键位重叠。2.0 先释放，刻意同时按下的键用 + 表达。
- 每个动作最多 6 键，序列最多 500 步，至少有一个按键动作。单步上限 60000 ms。旧版未实际支持的按键名或已预留的 F12 需要手动修改。

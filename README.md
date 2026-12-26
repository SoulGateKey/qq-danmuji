# QQ弹幕姬 (OneBot v11 Windows 原生 TTS 群聊播报器)

连接 **NapCat / OneBot v11** 正向 WebSocket，将指定 QQ 群的消息像直播间弹幕姬一样实时朗读出来。

**零模型、零云端接口**：直接调用 Windows 10/11 系统自带的 `Speech_OneCore` / `SAPI` 中文离线语音库（如 `Microsoft Yaoyao`、`Microsoft Huihui`、`Microsoft Kangkang`），开箱即用、极低内存占用。

## 功能特性

- **纯系统原生 TTS**：自动解锁 Windows `OneCore` 内置中文语音与传统 `SAPI5` 语音，无需下载任何语音大模型。
- **弹幕姬式自然口语优化**：
  - 自动优先读取群名片（无群名片时回退昵称）；
  - 同一人短时间内（默认 `15` 秒）连续发言自动省略重复的“某某说”；
  - 网址自动替换为“链接”（避免逐字母念长链接）；
  - `@` 消息自动解析群成员名称，播报“艾特某某” / “艾特全体成员”；
  - 自动识别表情包、图片、语音、视频、文件、小程序/分享卡片标题以及群内“戳一戳”；
  - 超长小作文自动截断（默认 `80` 字），连续重复字符（如 `哈哈哈哈哈哈哈`）自动折叠；
  - 消息队列防积压（默认上限 `15` 条，刷屏时自动丢弃最旧未读消息保持实时）；
  - WebSocket 断线自动重连与心跳保活。
- **交互式选群**：未配置群号时，启动后自动拉取已加群列表，输入序号或群号即可开始监听并保存配置。

## 环境要求

- Windows 10 / 11（系统已安装中文语言包的语音组件）
- Python 3.10+
- 已开启 **正向 WebSocket 服务器** 的 OneBot v11 客户端（如 [NapCatQQ](https://github.com/NapNeko/NapCatQQ)）

## 快速开始

1. **安装依赖**

```powershell
pip install -r requirements.txt
```

2. **配置连接信息**

复制示例配置为本地配置（`config.json` 已加入 `.gitignore`，不会被提交到 Git）：

```powershell
copy config.example.json config.json
```

编辑 `config.json` 中的 `ws_url`（以及可选的 `token`）：

```json
{
  "ws_url": "ws://127.0.0.1:3001/",
  "token": "你的Access_Token（未设置留空即可）",
  "groups": []
}
```

> 也可以通过环境变量 `ONEBOT_WS_URL` 与 `ONEBOT_TOKEN` 覆盖配置。

3. **启动弹幕姬**

双击 `start.bat`，或命令行运行：

```powershell
python main.py
```

首次运行若 `groups` 为空，程序会自动列出当前登录 QQ 加入的所有群，输入序号即可开始朗读。

## 常用命令行参数

```powershell
# 查看本机所有可用的 Windows 内置 TTS 语音
python main.py --list-voices

# 试听本机 TTS 朗读效果
python main.py --test-tts "群友说：测试一下弹幕姬语音播报"

# 列出当前账号加入的所有群聊
python main.py --list-groups

# 直接指定监听一个或多个群号，并切换音色与语速 (-10 ~ 10)
python main.py -g 123456789 987654321 --voice Kangkang --rate 2

# 监听全部群聊
python main.py --all-groups
```

## 配置项说明 (`config.example.json`)

| 字段 | 默认值 | 说明 |
| :--- | :--- | :--- |
| `ws_url` | `"ws://127.0.0.1:3001/"` | OneBot v11 正向 WebSocket 地址 |
| `token` | `""` | OneBot Access Token（无则留空） |
| `groups` | `[]` | 监听的群号数组，如 `[123456789]`；为空时启动交互选择 |
| `voice` | `"Yaoyao"` | 语音名匹配关键字（如 `Yaoyao` / `Huihui` / `Kangkang`） |
| `rate` | `1` | 语速，范围 `-10` ~ `10` |
| `volume` | `100` | 音量，范围 `0` ~ `100` |
| `speak_sender` | `true` | 是否播报发言人名称（“某某说：…”） |
| `speak_group_name` | `false` | 是否在最前面播报群名（同时监听多群时建议开启） |
| `same_sender_cooldown_sec` | `15` | 同一人连续发言免重复念名字的冷却秒数 |
| `read_self` | `false` | 是否朗读机器人自身发送的消息 |
| `read_poke` | `true` | 是否播报群内“戳一戳”事件 |
| `skip_pure_media` | `false` | 为 `true` 时忽略纯表情包/纯图片消息，只读文字 |
| `max_name_len` | `10` | 朗读发言人名字的最大字数截断 |
| `max_text_len` | `80` | 单条消息朗读的最大字数截断 |
| `max_queue_size` | `15` | 待朗读队列上限，超出时自动丢弃最早积压的消息 |
| `ignore_users` | `[]` | 忽略的群成员 QQ 号列表（可用于屏蔽其他机器人） |
| `ignore_prefixes` | `[]` | 忽略特定前缀开头的消息（如 `["/", "!"]`） |

## License

MIT

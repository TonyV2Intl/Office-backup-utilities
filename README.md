# [OBU] Office Backup Utilities

[![Ask DeepWiki](https://deepwiki.com/badge.svg)](https://deepwiki.com/TonyV2Intl/Office-backup-utilities)

**一个用来备份当前打开的PPT和Word文档并上传到云存储的Python小程序**  
**A Python-based mini program for backing up currently opened Powerpoint & Word documents and uploading them to cloud storage.**  
  
源代码以MIT协议公开，全部有注释，欢迎研究、交流与改进  
The source code is open under the MIT license and is fully annotated. Study, communications and modifications are welcome.  

> [!NOTE]
> WPS的备份功能**理论上只支持WPS专业版，个人版不可用（除非劫持了Powerpoint的COM接口）**，且**只能备份PPT，不能备份Word**，WPS2019教育考试专用版经实测可用，可至<https://hellowindows.cn>中的Office/WPS分区下载，来自此网站的WPS2019教育考试专用版123云盘链接：<https://www.123pan.com/s/ZrzA-2UZgh>

## 版本选择

**稳定版本：6.5（推荐，最新，功能全面）或4.2（经过长期使用，运行稳定，依赖项少）<br>
6.5Core版本在仅保留6.5版本基本的本地备份功能与新特性的同时最小化了依赖项，可按需取用**

|版本|本地备份|托盘图标|对接Openlist|对接123云盘|配置文件编辑器|
|--|--|--|--|--|--|
|**6.5**|✅（单个程序）|✅|✅|✅（可通过Openlist挂载）|✅|
|**6.5Core**|✅（单个程序）|❌|❌|❌|✅|
|5.0|✅（单个程序）|✅|❌|✅（直接通过Python对接）|✅|
|4.2|✅（三个独立程序）|❌|❌|❌|❌|

## 技术架构与核心工作流程

以下是 6.5 版本的核心技术栈与运行流程：

```mermaid
flowchart TD
  subgraph n_0 ["主循环"]
    n_7("PPT备份函数")
    n_8("Word备份函数")
    n_9("WPS备份函数")
    n_11("自定义ProgID备份函数")
    n_10("精确备份函数（在子线程中运行）")
    n_6("等待配置的轮询间隔")
  end
  n_1(["程序启动"])
  n_2("读取配置文件")
  n_3("初始化日志系统")
  n_4("设置控制台窗口显示/隐藏")
  n_5("初始化全局变量（SaveAs激活标记 / 会话出现标记 / 强制上传标记）")

  n_1 --> n_2
  n_2 --> n_3
  n_3 --> n_4
  n_4 --> n_5
  n_5 --> n_7
  n_7 --> n_8
  n_8 --> n_9
  n_9 --> n_11
  n_11 --> n_10
  n_10 -.-> n_6
  n_6 -.-> n_7
```

```mermaid
flowchart TD
    subgraph n_14 [单个备份函数内部流程]
        n_15("检查/创建备份目录")
        n_16("通过COM接口获取应用实例
        Dispatch / GetObject")
        n_17("遍历所有打开的文档")
        n_18{"备份文件是否存在?"}
        n_19{"SaveAs方法是否已激活?"}
        n_20("计算源文件与备份文件MD5")
        n_21{"MD5是否相同?"}
        n_22("移除目标文件只读属性")
        n_23("复制到 .part 后原子替换")
        n_24("修改备份文件修改时间")
        n_25("使用SaveAs方法备份
        标记SaveAs已激活")
        n_26{"OpenList是否启用?"}
        n_27{"OpenList是否启用?"}
        n_28("添加到上传队列
        触发延迟初始化")
        n_29("检查OpenList远端是否存在
        不存在则添加上传队列")
        n_30("跳过备份（SaveAs已激活）")
        n_31("跳过备份（MD5相同）")
        n_32("完成")
    end

    n_15 --> n_16
    n_16 --> n_17
    n_17 --> n_18
    n_18 -->|不存在| n_22
    n_18 -->|存在| n_19
    n_19 -->|是| n_30
    n_19 -->|否| n_20
    n_20 --> n_21
    n_21 -->|相同| n_31
    n_21 -->|不同| n_22
    n_22 --> n_23
    n_23 -->|成功| n_24
    n_23 -->|失败 FileNotFoundError| n_25
    n_24 --> n_26
    n_25 --> n_26
    n_26 -->|是| n_28
    n_26 -->|否| n_32
    n_28 --> n_32
    n_30 --> n_32
    n_31 --> n_27
    n_27 -->|是| n_29
    n_27 -->|否| n_32
    n_29 --> n_32
```

```mermaid
flowchart TD
    subgraph n_init [OpenList 初始化流程]
        n_i1("文件添加到上传队列")
        n_i2{"OpenList已初始化
        或正在初始化?"}
        n_i3("按登录方式获取客户端
        账号+密码登录 / 装载长效令牌")
        n_i4{"获取成功?"}
        n_i5{"上传已被禁用?
        （配置不完整）"}
        n_i6("结束（仅当前会话禁用）")
        n_i7("验证目标文件夹")
        n_i8{"文件夹有效?"}
        n_i9("拉取远端文件列表
        更新缓存")
        n_i10("清理上传队列
        保留本地已变化项")
        n_i11("标记就绪
        启动上传线程")
        n_i12("按 openlist_init_retry_enable
        固定间隔重试，或仅本次会话禁用")
        n_i13("结束")
    end

    n_i1 --> n_i2
    n_i2 -->|是| n_i13
    n_i2 -->|否| n_i3
    n_i3 --> n_i4
    n_i4 -->|否| n_i5
    n_i4 -->|是| n_i7
    n_i7 --> n_i8
    n_i8 -->|否| n_i5
    n_i8 -->|是| n_i9
    n_i5 -->|是| n_i6
    n_i5 -->|否| n_i12
    n_i9 --> n_i10
    n_i10 --> n_i11

    subgraph n_upload [OpenList 上传流程]
        n_u1("上传线程启动")
        n_u2{"队列为空或
        上传已禁用?"}
        n_u3("退出线程")
        n_u4("取出下一个文件")
        n_u5{"本地文件存在?"}
        n_u6("移除失效队列项")
        n_u7("复用或重新获取客户端")
        n_u8("验证目标文件夹")
        n_u9("上传（显式覆盖同名文件）")
        n_u10{"上传成功?"}
        n_u11("移除队列项
        更新远端缓存")
        n_u12("保留在队列中")
        n_u13{"本轮有失败?"}
        n_u14{"达到最大重试次数?"}
        n_u15("等待重试间隔")
        n_u16("放弃剩余文件并退出")
    end

    n_u1 --> n_u2
    n_u2 -->|是| n_u3
    n_u2 -->|否| n_u4
    n_u4 --> n_u5
    n_u5 -->|否| n_u6
    n_u5 -->|是| n_u7
    n_u7 --> n_u8
    n_u8 --> n_u9
    n_u9 --> n_u10
    n_u10 -->|是| n_u11
    n_u10 -->|否| n_u12
    n_u6 --> n_u13
    n_u11 --> n_u13
    n_u12 --> n_u13
    n_u13 -->|否| n_u2
    n_u13 -->|是| n_u14
    n_u14 -->|是| n_u16
    n_u14 -->|否| n_u15
    n_u15 --> n_u4

    n_i11 --> n_u1
```

**核心技术栈：**

| 技术模块 | 实现方式与细节 |
| --------- | ------------- |
| **COM 组件交互** | 通过 `pywin32` 库的 `win32com.client` 与 Office 应用交互；PPT/Word 使用 `Dispatch` 方式，WPS 使用 `GetObject` 方式；支持通过 `SaveAs` 方法处理移动存储介质移除的异常场景 |
| **文件操作** | 先复制到 `.part` 临时文件再用 `os.replace` 原子替换，保留元数据且中断不会留下半截备份；`os.utime` 自定义修改时间戳；自动处理只读文件属性（`remove_readonly`）；`shutil.copytree` 实现文件夹精确备份，支持 `dirs_exist_ok` |
| **MD5 校验机制** | 通过 `hashlib` 分块（1MB）计算文件 MD5；文件已存在时自动比对 MD5，未变化则跳过备份，变化才重新备份；替代原有的固定跳过次数方案，更智能准确 |
| **多线程架构** | `threading` 实现多线程：OpenList 后台初始化线程、上传处理线程、精确备份子线程、托盘图标线程；使用 `threading.Lock` 保证上传队列操作原子性；守护线程随主程序自动退出 |
| **超时检测机制** | 自定义 `@timeout` 装饰器，使用 `threading.Timer` 计时 + 主线程执行；超过配置阈值（默认10分钟）自动重启程序；解决 Windows 7 开机自启时可能出现的主线程死锁问题 |
| **配置管理** | JSON 格式配置文件（`OBU6.5.json`）；程序启动时自动读取并补全缺失配置项；支持运行时动态修改配置（如精确备份成功后自动禁用） |
| **日志系统** | 统一 `log_print` 函数，自动追加时间戳与运行计数；支持控制台输出与文件写入双渠道；日志文件 `OBUlatest.log`，支持自动归档前次日志为 `OBUprevious.log`；支持按来源（`source` 参数）分类日志 |
| **OpenList 云存储对接** | 使用 `alist3==1.3.1` 库的异步 API（`AListAsync`）负责登录、目录操作；初始化时拉取远端文件列表缓存（若远端目录为空 `null` 会做显式处理避免报错），缓存默认 30 分钟，到期后的下一次检查会在后台刷新；上传队列机制，支持失败重试与最大重试次数配置；直接覆盖远端同名文件；**支持两种上传模式并可在配置中切换**：`standard` 模式（默认）使用 alist3 原生整文件 PUT，兼容官方 OpenList 后端；`chunked` 模式使用自行实现的 `Stream Chunking` 客户端（90MB 块 + `Content-Range` 头，基于 `aiohttp`），兼容 [OpenList_Chunk](https://github.com/zmabin/OpenList_Chunk) 后端并可绕开 Cloudflare Free计划下100MB的最大上传文件大小限制 |
| **托盘图标（仅全功能版）** | `pystray` + `Pillow` 实现系统托盘图标；右键菜单支持显示/隐藏控制台、退出程序；图标使用 Base64 编码内嵌，无需外部文件依赖 |
| **控制台窗口控制** | `ctypes` 调用 Windows API（`GetConsoleWindow` + `ShowWindow`）控制控制台显示/隐藏；可配置启动时是否显示控制台窗口 |
| **打包发布** | 使用 Nuitka 编译为单文件 `.exe`，`--onefile` 模式；`--windows-icon-from-ico` 设置程序图标；MSVC 编译器确保 Windows 7 兼容性；GitHub Actions 自动构建 |
| **异常处理** | 分层异常捕获：COM 异常、文件操作异常、网络异常；全局异常处理器记录未捕获错误；关键操作失败时优雅降级（如 OpenList 连接失败按配置定时重试，重试关闭时仅当前会话禁用上传） |

## 使用方法

### 6.5版本-直接运行（二进制文件）

1. 下载Release中的Officebackup6.5.exe（支持Windows7及以上系统）；如果要使用Openlist上传功能，请**自行部署 [OpenList](https://doc.oplist.org) 或其增强分支 [OpenList_Chunk](https://github.com/zmabin/OpenList_Chunk) 服务并挂载存储**，确保服务能在运行程序的环境下访问（除非是局域网访问（应该不可能），否则需要拥有公网可访问的域名/IP，或做好内网穿透）
2. 下载ConfigEditor.exe，放置在主程序的同级目录下，按需修改配置项，方法[见下](#配置文件编辑器config-editor)
3. （可选）把程序放在某个隐蔽的角落，右键创建一个快捷方式，按win+r打开运行框，输入shell:startup，这个文件夹是Windows启动项的文件夹，把快捷方式丢进去就可以实现开机自动以最小化窗口运行（不能直接将程序放在此文件夹中，无法生效）

### 6.5版本-从源码运行

1. 安装Python 3.8及以上版本  
2. 在命令行中执行以下命令安装依赖：  

    ```shell
    pip install -U pywin32 Pillow pystray alist3==1.3.1
    ```

    也可在程序所在目录内使用：

    ```shell
    pip install -r requirements.txt
    ```

    如果是6.5Core版本，只需要安装pywin32库：

    ```shell
    pip install pywin32
    ```

3. 下载Officebackup6.5.py和ConfigEditor.py，放置在同级目录下，使用方法[同上](#65版本-直接运行二进制文件)

### 4.2版本-直接运行（二进制文件）

按需下载Release中的pptbackup.4.2.exe、wordbackup.4.2.exe、pptbackup.4.2-WPS.exe，只能使用默认的备份路径（"C:\pptbackup"或"C:\wordbackup"）和轮询周期（180秒），无法修改，如果需要修改备份路径或轮询周期，请使用下面的方法[从源码运行](#42版本-从源码运行)  

### 4.2版本-从源码运行

1. 安装Python 3.8及以上版本  
2. 在命令行中执行以下命令安装pywin32库：

    ```shell
    pip install pywin32
    ```

3. 自行修改倒数第7行save_folder变量指定的保存路径（前面的r表示绝对路径），默认在C盘根目录下创建pptbackup文件夹；倒数第9行的time.sleep()里可以自行调节轮询的时间周期，单位是秒，默认为3分钟一次（180秒）  
4. （可选）把源码放在某个隐蔽的角落，右键创建一个快捷方式（可以右键打开属性，设置为打开时最小化窗口），按win+r打开运行框，输入shell:startup，这个文件夹是Windows启动项的文件夹，把快捷方式丢进去就可以实现开机自动以最小化窗口运行（不能直接将程序放在此文件夹中，无法生效）  
5. （可选，不建议）如果想要完全静默运行，不弹出运行框，先将Python文件名中的空格删除（例如将pptbackup 4.0.py改为pptbackup4.0.py，否则无法索引到），新建一个文本文档，输入以下代码，其中引号部分要换成Python文件的路径（Windows10/11可以直接右键，点复制文件路径）：  

    ```vb
    Set ws = CreateObject("Wscript.Shell")
    ws.run "C:\pptbackup4.0.py",vbhide
    ```

    保存退出，将文件后缀名由.txt改为.vbs，弹出提示框确认更改；最后与第3步一样，为VBS文件创建快捷方式，放到shell:startup文件夹内（不能直接将VBS脚本放在此文件夹中，无法生效；放入VBS脚本后，Python文件的快捷方式就不用放置了，否则将启动两个程序）  
    此种方式若需要停止程序运行，只能到任务管理器中结束所有Python相关进程，不方便监控程序运行情况，请酌情使用  

### 配置文件编辑器（Config Editor）

#### 配置编辑页面

![ConfigEditor配置编辑页面](./ReadmeIMG/ConfigEditor1.png "ConfigEditor配置编辑页面")  

在左上角选择程序对应的版本（6.5、6.5Core或5.0），在下方按需修改配置项，所有修改将实时保存到配置文件

在右上角可以进行这些操作：  

* `恢复默认配置`：恢复当前版本的默认配置  
* `撤销（上一步）`、`重做（下一步）`：撤销或重做修改  
* `（切换到原始/简明键名）`：在 显示Json文件的原始键名 和 显示其对应的中文含义 之间切换
* `一键启动`：启动当前版本的程序（需要同级目录下有对应版本程序的.py或.exe文件）  

> [!IMPORTANT]
>
> 1. 6.5版本中，若要启用Openlist上传功能，必须填入Openlist的服务器URL（`openlist_url`），并按登录方式提供凭据：账号+密码方式需填 `openlist_username`（密码可为空），长效令牌方式需填 `openlist_token`；`openlist_target_folder` 留空时使用根目录 `/`。程序启动时将校验参数完整性，若不完整将强制禁用Openlist上传功能
> 2. 填入的Openlist用户建议至少拥有`写入内容（创建/上传/修改）`和`删除`权限（上传冲突处理与连通性测试会删除文件）<br>
> ![Openlist用户配置](./ReadmeIMG/OpenlistUser.png "Openlist用户配置")  

> [!NOTE]
> **OpenList 登录方式与连接重试**
>
> · `openlist_auth_mode` 选择登录方式：<br>
> 　·`"password"`（默认）：使用 `openlist_username` + `openlist_password` 登录，启动时获取一次令牌并在进程内复用；令牌有效期以 OpenList 服务端为准（默认 48 小时），程序会在到期前约 5 分钟自动重新登录，`openlist_token_expire_hours` 应与服务端配置保持一致<br>
> 　·`"token"`：使用长效令牌，不调用登录接口、不会过期；令牌在 OpenList 管理界面 → 其他 → 页面最底部获取，填入 `openlist_token`<br>
> · 令牌方式下 `openlist_username`、`openlist_password`、`openlist_token_expire_hours` 不生效；两种方式都只要求 `openlist_url` 和对应凭据非空；`openlist_target_folder` 留空时使用根目录 `/`<br>
> · 启动时连接失败（网络未就绪、OpenList 容器尚未启动等）不再整会话禁用上传：`openlist_init_retry_enable` 为 `true` 时按 `openlist_init_retry_interval`（默认 3600 秒）固定间隔重试，上传队列继续累积，连接恢复后自动补传；设为 `false` 则沿用旧行为，仅当前会话禁用<br>
> · 远端文件列表缓存默认 30 分钟（`upload_cache_expire_seconds`），到期后的下一次检查会在后台重新拉取；在 OpenList 网页端删除文件而本地文件未变化时，最多延迟一个缓存周期（外加一个轮询间隔）才会重新上传

> [!WARNING]
> 如果Openlist上传时报413错误，请按下方步骤依次排查：
>
> 1. 如果使用了Nginx或Openresty进行反向代理，请确保配置文件（`Nginx.conf`）中的`client_max_body_size`参数设置为大于等于上传文件的大小（Nginx默认为1MB，绝对不够用），下方为1Panel的修改示例（改成了5000MB）：
> ![1Panel-OpenResty配置](./ReadmeIMG/1PanelOpenresty.png "1Panel-Openresty配置")
> 2. 如果使用的是Cloudflare Free计划的域名，免费版会有100MB的最大上传文件大小限制：
> ·**方案A（推荐，无需暴露服务器IP）**：将服务端后端升级为 [OpenList_Chunk](https://github.com/zmabin/OpenList_Chunk)（这是OpenList的一个增强分支，配置文件和数据库完全兼容，从官方分支迁移的步骤请参见下方的tip），然后将 `openlist_upload_mode` 手动设置为 `chunked`（默认块大小 90MB 绕过 100MB 限制，保留CDN加速与防护）
> ·方案B：若需使用官方后端，需要关闭该条解析的小黄云（代理），使用仅DNS模式，确保请求不经过Cloudflare网络（会暴露服务器IP）
> ![Cloudflare-仅DNS模式](./ReadmeIMG/CloudflareDNS.png "Cloudflare-仅DNS模式")
> 3. 如果都不行或觉得不妥，建议直接通过IP加端口号访问，如有防火墙或安全组记得放开Openlist所在端口（若使用Docker部署，默认为5244）

> [!TIP]
> **从Openlist官方分支迁移的方式**
>
> 1. 在管理页面备份当前配置，然后停用官方容器
> 2. 参阅OpenList_Chunk的[安装说明](https://github.com/zmabin/OpenList_Chunk/wiki/Migration-Instructions) 进行安装，如果使用Docker部署，启动后日志出现报错：`当前用户没有 ./data 目录（/opt/openlist/data）的写和/或执行权限`，这个错误是由于OpenList从v4.1.0版本开始为了安全而改用普通用户（UID 1001）运行容器所导致的，请运行`docker run --rm -v ./data:/opt/openlist/data axiilay/chown`来修复权限
> 3. 启动Chunk分支的新容器，在管理页面还原配置，注意管理员和访客账户需要手动设置，无法通过配置文件还原

> [!NOTE]
> 关于 `openlist_upload_mode` 的说明
> ·`"standard"`（默认）：使用 alist3 库的原生上传方法，一次性 PUT 整个文件，兼容官方 OpenList 以及老版本的自建服务，但受 CDN 单次请求体大小限制影响较大
> ·`"chunked"`：使用 **Stream Chunking + Content-Range** 的方式上传文件，每个HTTP请求仅携带90MB内容，兼容 OpenList_Chunk 后端，可有效绕过 CDN 上传大小限制；服务端零磁盘占用，通过 `io.Pipe` 直接将块管道入存储驱动

> [!NOTE]
> **精确备份（文件夹备份）说明**
>
> 精确备份功能用于将整个文件夹（包括其子目录和所有文件）完整复制到指定的目标路径。与常规的 Office 文档备份不同，此功能不依赖于 COM 接口，适用于任意类型的文件备份。
>
> **配置方法：**
>
> 1. 在配置文件中将 `accurate_backup_enable` 设为 `true`，或通过 ConfigEditor 勾选"启用精确备份"
> 2. 设置 `accurate_backup_source_path`（源路径）为要备份的文件夹绝对路径
> 3. 设置 `accurate_backup_target_path`（目标路径）为备份存放的文件夹绝对路径，在Config Editor中可以根据源路径在后方自动追加`源文件夹名称-backup`
> 4. 确保源路径和目标路径均不为空，否则跳过本次备份并记录日志；备份时，如果源文件夹不存在则跳过本次备份等待下次轮询
>
> **运行机制：**
>
> · 精确备份在每次轮询周期的独立守护线程中运行，不会阻塞主循环  
> · 使用 `shutil.copytree` 实现完整目录复制，支持 `dirs_exist_ok=True`，允许备份已经有文件的目录<br>
> · 目标路径等于源路径或位于源目录内部时拒绝执行，仅当前会话禁用精确备份（不写盘），改好路径后重启即可恢复<br>
> · 备份结束后（无论成功，还是因磁盘满、设备断开等原因失败）都会把 `accurate_backup_enable` 设为 `false` 并持久化到配置文件（写盘失败时仅本次会话生效）：此时目标目录已不再为空，重复复制只会造成合并式覆盖，源目录里已删除的文件也会残留在备份中<br>
> · 只有"源文件夹不存在"时才跳过本次并等待下一轮，该分支不会关闭功能  
> · 如需再次备份，请在备份成功后手动重新启用该功能并（可选）更新源路径或目标路径  

> [!NOTE]
> **自定义 ProgID 说明**
>
> 内置的 WPS 备份只对接 WPS 演示（`KWPP.Application`），WPS 文字不在其列。自定义 ProgID 用于补齐这类未内置、但同样通过 COM 暴露 `Presentations` 或 `Documents` 集合的应用。
>
> **配置方法：**
>
> 1. 将 `custom_backup_enable` 设为 `true`，或通过 ConfigEditor 勾选"启用自定义 ProgID"
> 2. `custom_progid` 填应用的 ProgID，例如 WPS 文字为 `KWPS.Application`、WPS 演示为 `KWPP.Application`
> 3. `custom_backup_path` 为备份目录，默认 `C:\Officebackup\custombackup`，建议与 PPT/Word 目录分开，避免同名文件互相覆盖
> 4. `custom_com_access_mode` 选择获取 COM 对象的方式：`auto` 先 `GetObject` 再回退 `Dispatch`；`getobject` 只连接已运行的实例；`dispatch` 由 COM 启动或连接
> 5. `custom_collection_attr` 选择文档集合属性：`auto` 依次探测 `Presentations`、`Documents`；也可手动填 `Presentations`、`Documents` 或该应用实际暴露的其它属性名
>
> **运行机制：**
>
> · `custom_com_access_mode` 为 `auto` 时，先用 `GetObject` 连接已运行的实例，失败后才 `Dispatch`（可能启动应用）；无法识别的取值会记录日志并回退到 `auto`  
> · `custom_collection_attr` 为 `auto` 或留空时，依次尝试 `Presentations` 和 `Documents`，两者都不可用时记录日志并跳过本轮；手动指定后若属性不存在，会提示检查该配置项  
> · 与其它备份一致，只复制已保存到磁盘的文件，正在编辑未保存的部分不会被捕获  
> · `custom_progid` 或 `custom_backup_path` 为空时，仅在当前轮次跳过并记录日志，不写回配置文件<br>
> · ConfigEditor 的连通性测试不覆盖自定义 ProgID，验证请直接查看运行日志或备份目录  

6.5版默认配置文件以及各配置项含义解释：

```json
{
    //指定备份路径，注意路径中的反斜杠需要转义
    "ppt_backup_path": "C:\\Officebackup\\pptbackup",   //PPT、WPS备份路径
    "word_backup_path": "C:\\Officebackup\\wordbackup",   //Word备份路径
    "custom_backup_path": "C:\\Officebackup\\custombackup",   //自定义ProgID应用的备份路径
    //指定轮询间隔
    "interval": 60,   //指定执行完一轮操作后等待的时间间隔，单位为秒（默认60秒）
    //功能开启或禁用
    "ppt_backup_enable": true,   //PPT备份功能
    "word_backup_enable": true,   //Word备份功能
    "wps_backup_enable": true,   //WPS备份功能
    "custom_backup_enable": false,   //自定义ProgID备份功能，用于WPS文字等未内置支持的兼容应用
    "custom_progid": "",   //自定义应用的COM ProgID，例如WPS文字的KWPS.Application
    "custom_com_access_mode": "auto",   //获取COM对象的方式："auto"（先GetObject后Dispatch）、"getobject"（仅连接已运行实例）、"dispatch"（由COM启动）
    "custom_collection_attr": "auto",   //文档集合属性名："auto"（自动探测Presentations、Documents）或手动填写，如Documents
    "upload_to_openlist_enable": true,   //上传到OpenList功能
    //OpenList参数
    "openlist_url": "",   //OpenList服务器URL（含http://或https://）
    "openlist_auth_mode": "password",   //登录方式："password"为账号+密码（默认），"token"为长效令牌
    "openlist_username": "",   //OpenList用户名（账号+密码方式使用）
    "openlist_password": "",   //OpenList密码（账号+密码方式使用）
    "openlist_token": "",   //OpenList长效令牌（令牌方式使用，在管理界面-其他-最底部获取，不会过期）
    "openlist_token_expire_hours": 48,   //账号+密码登录得到的令牌有效期，单位为小时（OpenList默认48小时）
    "openlist_target_folder": "",   //目标文件夹路径（开头/可省略，程序会自动补全；留空或"/"表示根目录）
    "openlist_upload_mode": "standard",   //OpenList上传模式，"standard"为标准上传（alist3库的原生方式，默认，兼容官方OpenList后端），"chunked"为分块上传（绕过CDN大小限制，需使用OpenList_Chunk后端）
    "openlist_init_retry_enable": true,   //OpenList初始化失败后是否按固定间隔自动重试
    "openlist_init_retry_interval": 3600,   //初始化失败后的重试间隔，单位为秒（默认1小时）
    //文件夹精确备份功能
    "accurate_backup_enable": false,   //是否启用精确备份功能
    "accurate_backup_source_path": "",   //源路径，要备份的文件夹绝对路径
    "accurate_backup_target_path": "",   //目标路径，备份存放的文件夹绝对路径
    //托盘图标、控制台行为与日志保存设置
    "hide_tray_icon": false,   //是否隐藏托盘图标，True为隐藏，False为显示（默认）
    "show_console_window_at_startup": false,   //程序启动时显示控制台窗口，True为显示，False为隐藏（默认）
    "save_log": true,   //是否保存日志到OBUlatest.log文件，True为保存（默认），False为不保存
    "archive_previous_log": true,   //是否在程序启动时归档之前的日志（重命名为OBUprevious.log），True为归档（默认），False为直接删除旧日志
    "log_abnormal_upload": false,   //是否记录上传异常的文件到OBUabnormal.txt，True为记录，False为不记录（默认）
    //超时和重试设置
    "backup_timeout": 600,   //备份操作超时时间，单位为秒（默认10分钟）
    "upload_retry_wait": 30,   //上传重试等待时间，单位为秒（默认30秒）
    "upload_max_retries": "",   //上传最大重试次数，默认为空，表示无限次重试
    "upload_cache_expire_seconds": 1800   //远端文件列表缓存有效期，单位为秒（默认30分钟）
}
```

#### 连通性测试页面

![ConfigEditor连通性测试页面](./ReadmeIMG/ConfigEditor2.png "ConfigEditor连通性测试页面")  

在此页面中，可以测试COM接口和网络存储的连通性：  

* COM接口测试：检查能否正常捕获Powerpoint、Word和WPS实例，若捕获到则会列出打开的文件名称；配置了自定义 ProgID 时还会按当前配置的获取方式与集合属性测试连接，并列出该应用打开的文档
* 网络存储连通性测试：需要先在左侧选择对应版本（6.5对应Openlist，5.0对应123云盘API），并确保配置文件内的相关参数完整，然后运行测试：6.5版本会按所选登录方式连接Openlist（账号密码登录或使用长效令牌），并创建一个临时文件，运行上传和删除测试；5.0版本会发送HTTP GET请求到<https://open.123pan.com/api/v1/file/list>，检查返回状态码是否为200

## 程序由来

做这个程序是因为之前有这样的烦恼：老师一下课就把PPT关掉，U盘拔走，上课没记完的笔记就没法再补了，以后老师也不一定会把PPT公开。所以就想写一个程序，能自动将打开的PPT存到本地，最好是后台静默运行而不是通过模拟点击来实现，不然会~~被老师发现~~打扰老师上课，于是这个程序就应运而生了————它能自动识别打开的PPT或Word文档，并将其保存至指定路径  
  
**使用此程序前请注意，老师的课件都有知识产权，倾注了每个老师的心血，在自己的班级内与同学分享是可以的，但是请不要外传，因使用不当而导致的后果请自行承担**  
  
3.0版及以上程序的基本原理：使用win32com.client库，通过COM接口与Office应用程序交互，获取文件路径，再使用shutil库进行文件的复制操作（所以3.0版及以上程序只能备份已保存的文件，正在编辑中的部分无法保存，2.0版程序使用的是SaveAs方法，也许可以进行实时备份，请自行测试）  
  
## 完整更新日志（与Release描述相同）

### 2024-12-28（1.0发布）

### 2025-01-29（建立仓库，2.0发布）

·修复了Windows7系统上由于没有活动的ppt窗口而出现pywintypes.com_error报错后直接结束程序运行的问题；通过try…except语句和while死循环确保正常运行  
·修复了在Office 2016上封装PPT为PDF文件时单独弹出进度条窗口打断全屏放映的问题；现在取消了封装步骤，会直接将PPT以原格式（即.ppt或.pptx）保存，不会打断全屏放映  

### 2025-04-16（3.0发布）

·应同学要求增加了Word文档备份程序，仓库相应进行更名  
·代码重构：由于PPT和Word的COM实例行为有差异（新增PowerPoint独立实例默认附加到现有实例，而 Word 的独立实例则无法获取实际打开的文档），而且执行SaveAs之后文档打开路径会自动变更为备份路径，导致文档内超链接失效等问题。为了双版本代码逻辑统一，现在**使用shutil库直接把需备份复制到指定目录**，代替了之前版本的SaveAs方法（所以3.0版程序只能备份已保存的文件，正在编辑中的部分无法保存，如需实时备份可尝试2.0版本）  
·所有代码后都添加了注释，方便理解与修改  

### 2025-05-01（4.0发布）

**应该是最后一次大更新，重要修改点已经加粗**  
·加入了运行次数计数器，在时间戳后显示  
·加入了对同名文件的检查，现在只会复制第一次，后续检查到同名文件存在会直接跳过复制操作  
·加入了计时器，能显示复制操作的用时  
**·加入了对文件修改时间、访问时间的修改，便于排序和查看**（大部分文件系统都使用修改时间来排序，而不是创建时间）：没有此操作时，文件的创建时间和访问时间是备份操作执行的时间，而修改时间是最后一次文档被保存的时间；此操作将修改时间赋给访问时间，~~用于看老师的课件是什么时候做的~~，再将访问时间赋给修改时间，用于排序  
·增加了Windows10及以上系统在没有可供备份的PPT时的提示，并标注为正常轮询（Normal Request），之前的版本是静默运行；相应的，由于pywintypes.com_error报错而输出的提示则标注为异常（Exception），并打印出具体异常类型  
**·修复了在PPT/Word实例仍处于打开状态时，存储在U盘等移动存储介质上的文件 在U盘被直接物理移除后 进行复制操作 而导致FileNotFoundError异常 不断报错的问题，在第二层（调用层）循环中用except语句捕获此异常，再使用2.0版本中的SaveAs方法进行备份，同时还适用于处理 在程序运行过程中 目标文件夹被删除 而导致的报错**（使用此种方法备份后的输出为"Detected access control, activated SaveAs method, successfully backuped……"，即”检测到访问控制，激活SaveAs方法，成功备份了……“）  

### 2025-05-06（4.0修改）

·pptbackup增加了对WPS专业版的支持  
·将三个版本使用Pyinstaller封装成了.exe可执行文件  
关于这两条更新的详情见文档开头  

### 2025-05-11（4.1发布）

**第三条更改将会使程序在处理FileNotFound异常时报错，请勿使用此版本！**  
·取消了定义层的死循环，将等待时间放到了调用层，逻辑更合理  
·删除了多余变量：runiddisplay和copyusedtimedisplay，使用str(runid)和str(copyusedtime)代替  
·捕获进程部分将Dispatch/DispatchEx('')更改为GetObject(Class='')  
·添加了skippedtime变量，如果备份文件已经存在且跳过次数少于5次（<=5），跳过此次备份操作，否则继续备份  

### 2025-06-01（4.2预发布）

### 2025-06-21（4.2发布）

**·导入collections库的defaultdict方法，用于跟踪单个文件的跳过次数，防止变量污染；为每个需要备份文件都生成file_skip_count和SaveAs_method_activated两个变量，替代了原来的全局skippedtime变量**  
·捕获进程部分的更改还原，PPT/Word仍然将使用Dispatch/DispatchEx('')，WPS继续使用GetObject(Class='')  
·为创建备份文件夹和开始备份操作增加了输出  

### 2025-09（5.0开始开发）

### 2025-10-25（5.0虚拟机测试通过）

**·新增自动上传至网盘功能（使用第三方pan123库），目前支持123云盘**，可以自行修改相关源码以适配其他网盘  
·将PPT、Word、WPS三个软件的备份功能整合到单个程序内，~~引入内建Threading库多线程功能，三个软件的备份、网盘上传和托盘图标分布在5个独立子线程中；将死循环和异常处理都移动到了各线程内部，保证持续运行；三个备份功能与上传功能之间均有1秒钟间隔（注：不能通过在控制台Ctrl+C结束程序，因为KeyboardInterrupt只能结束主线程，而所有功能都分布在不同的子线程中）~~（目前多线程版本有Bug，在主线程结束后子线程内无法捕获到PPT与Word实例，故没有添加至Release，可至仓库内OfficebackupMulti5.0 (Not in use).py查看；Release中的OfficebackupSingle5.0则是将所有函数放到死循环中顺序执行）  
**·新增通过json文件修改配置功能（使用内建json库）**，支持自动创建与补全，替代了原先的硬编码方式；配置文件包括：备份路径、轮询间隔、功能开关、网盘API对接、托盘图标左键行为设置）  
**·默认隐藏控制台窗口（使用内建ctypes库）**，不再需要vbs脚本隐藏，可以在配置文件内修改默认行为（仅Win7、Win10可隐藏命令行窗口，Win11只能最小化到任务栏）  
**·新增托盘图标（使用内建pystray库）**，右键图标能弹出菜单，可以隐藏/显示控制台窗口或退出程序  
**·新增日志存储功能**，会在程序运行目录下创建latest.log（是纯文本文件，可用任意文本编辑器打开，如记事本），所有在命令行中print的内容将会通过log_file.write()方法自动写入文件保存，**每次启动程序都会自动删除同目录下已有的latest.log文件，如需保存请在程序重新运行前将旧的日志文件重命名或移动到其他目录**；同时**改进了日志输出逻辑**，将所有日志信息传入到新定义的log_print()函数中，**统一进行时间戳追加、写入.log文件等操作**  

### 2025-10-31晚（5.0实装测试后改进）

### 2025-11-01凌晨（5.0发布）

·修复了开机自启后程序无法第一时间联网获取云盘token、标记token_aquired=False时出现的逻辑问题，**确保在任何情况下token_aquired和acccess_token变量都有定义**，避免在上传函数内第二次获取token时出现变量未定义错误导致程序直接终止

### 2026-05-05凌晨（6.0发布）

1. **Openlist支持**：由于123云盘API不再对非会员用户开放，于是移除了对123云盘API的支持，**转而改用`alist3`库对接[Openlist](https://doc.oplist.org)**（一个著名的文件列表程序，支持50+种存储的挂载）；同时**将上传操作改为异步操作，在独立线程中运行**，避免阻塞主线程，支持配置最大重试次数和重试等待时间

2. **超时检测机制**：实际测试中发现，在Windows7上以开机自启方式运行新版程序（6.0测试版）时，出现了运行一段时间后主线程死锁的问题，且每次开机都能稳定复现，如果不是在开机自启时运行的会话则不会出现死锁，且5.0版程序未发生过此类问题；针对该问题，**使用 `@timeout` 装饰器实现了超时检测功能**，在独立线程中针对四个备份操作函数（PPT、Word、WPS、文件夹精确备份）的执行时间计时，**如果超过阈值将强制结束当前程序并重启**，支持通过配置文件自定义超时时间

3. **MD5校验机制**：原先通过指定`max_skipping_time`配置项来判断重复出现的文件是否需要备份，不够智能；现在会**自动计算同名文件的MD5值并进行比较**，判断文件是否变化，只有文件变化才会备份，否则直接跳过

4. **图标处理**：使用**Base64编码直接将图标数据嵌入到代码中**，摆脱对外部图标文件的依赖，避免打包为.exe时出现的即使指明包含图标文件却仍然需要手动将图标放在程序同级目录下的问题

5. **日志系统改进**：日志文件重命名为`OBUlatest.log`和`OBUprevious.log`，增加了默认开启的日志归档选项，保留前一次会话的日志便于Debug，而不是像5.0版本一样直接覆盖；增加了`source`参数来区分日志来源（是来自主程序还是Openlist的备份操作）；新增`global_exception_handler()`函数，捕获程序中所有未自动处理的异常，并写入日志文件

6. 只读文件处理：新增`remove_readonly()`函数，备份前移除目标文件的只读属性

7. 全功能主程序（6.0版本）可通过修改`hide_tray_icon`配置项来决定是否显示托盘图标

8. 优化导入语句顺序，将原先分散在文件各处的导入语句统一移到文件开头

9. 全部使用Github Actions的Windows环境来进行Nuitka的.exe编译，使用MSVC14.0编译器以兼容Windows7

### 2026-06-09（6.1发布）

1. OpenList 上传机制完善
·在校验文件MD5值发现文件未发生变化时，增加对文件是否存在于Openlist的检查，避免漏传
·新增 `is_file_in_upload_queue()` 函数：检查文件是否已在上传队列中，避免重复入队
·新增 `is_file_recently_uploaded()` 函数：检查文件是否在最近一段时间内已上传，避免重复上传相同文件
·新增 `uploaded_files_cache` 缓存：将已上传成功的文件记录在本地缓存中并保留一段时间，避免服务器端文件索引延迟导致的重复上传
·修复多上传线程并发问题：使用 `upload_thread_lock` 和 `upload_thread_running` 标志确保只有一个上传线程运行，在启动新线程前将会检查是否已存在相同文件的上传线程，避免重复创建

2. 新增 `OBUabnormal.txt` 异常记录功能（默认关闭，可通过 `log_abnormal_upload` 配置项开启），所有上传错误都会被记录到该文件

3. 新增配置项
·`log_abnormal_upload` ：是否记录上传异常到 `OBUabnormal.txt` 文件
·`upload_cache_expire_seconds` ：上传缓存有效期（默认为30分钟，与Openlist默认缓存有效期一致）

4. 简化 `Officebackup6.1.py` 的异常处理逻辑与日志输出逻辑，并在日志开头添加了版权信息和当前会话开始运行的时间戳

5. 仓库相关内容更新
·简化了Github Actions的打包配置，将主程序和Config Editor的打包都合并在单个工作流中管理
·新增 `openlist-api-architecture.yaml` 文件，记录此程序使用到的 OpenList API 架构信息，可以用于相关平台的信息导入（例如Cloudflare API Shield，在导入时要将servers-url替换为自己的Openlist域名）
·`.gitignore` 忽略 `*.txt` 文件（为了在开发环境下排除 `OBUabnormal.txt`），`requirements.txt` 移除了不需要的 svglib 和 rlpycairo 依赖

### 2026-06-21（6.2发布）

1. OpenList 上传机制完善
·在校验文件MD5值发现文件未发生变化时，增加对文件是否存在于Openlist的检查，如果远端不存在则添加到上传队列
·新增队列重复检查：在添加上传队列前检查队列中是否已存在同名文件，避免重复入队
·新增上传缓存机制：上传成功后记录到本地缓存，后续主循环检查时直接返回"已存在"，避免因服务器端文件索引延迟导致的重复上传
·缓存有效期默认30分钟（可通过 `upload_cache_expire_seconds` 配置项调整）
·修复多上传线程并发问题：使用线程锁和运行标志确保同一时间只有一个上传线程在运行

2. 路径格式标准化
·OpenList 目标文件夹路径统一处理末尾斜杠和开头斜杠，确保路径格式一致性
·修正了根目录（`/`）下路径拼接逻辑，使用条件判断代替 `os.path.join` 避免重复斜杠

3. 精确备份机制增强
·`shutil.copytree` 增加 `dirs_exist_ok=True` 参数，允许覆盖已存在的目标文件夹
·新增 `accurate_backup_running` 标志，防止精确备份子线程并发运行
·精确备份成功后自动禁用该功能，避免同一目录重复备份，并更新配置文件持久化此设置
·精确备份改为在独立守护线程中运行，不再占用主循环时间

4. ConfigEditor 配置编辑器增强
·新增精确备份目标路径的文件夹浏览选择器，支持自动补全路径
·新增 `upload_cache_expire_seconds` 配置项编辑支持，归类到"超时与重试"分组
·新增 `log_abnormal_upload` 配置项编辑支持
·配置恢复逻辑优化，在恢复默认配置前备份当前配置

5. 核心代码精简
·大幅度简化 `Officebackup6.2.py` 和 `Officebackup6.2Core.py` 的主函数循环逻辑，提高代码可读性和可维护性

6. Readme文件增加技术架构与核心工作流程图

### 2026-08-09（6.3发布）

1. **增加对 OpenList_Chunk 增强分支分块上传的支持**
·新增 `chunked_stream_upload()` 函数，使用 **Stream Chunking + Content-Range** 方式实现分块流式上传（默认块大小 90MB），基于 `aiohttp` 库逐块 PUT 到 `/api/fs/put` 端点
·兼容 [OpenList_Chunk](https://github.com/zmabin/OpenList_Chunk) 后端，服务端通过 `io.Pipe` 零拷贝管道直接写入存储驱动，可有效绕过Cloudflare Free计划100MB的最大上传文件大小限制
·流式读取文件块，不再将整个文件一次性读入内存（原 `alist3` 库的 `upload()` 方法会全量读取）

2. **修复空文件夹远端文件列表获取报错**
·`alist3` 库的 `list_dir()` 方法在目标文件夹为空时会抛出 `'NoneType' object is not iterable` 异常（AList API 对空文件夹返回 `content: null` 而非空数组）
·改为直接调用 `/api/fs/list` API 并显式判断 `content` 是否为 `None`，空文件夹正常返回 0 个文件

3. **新增 `openlist_upload_mode` 配置项**
·`"standard"`（默认）：使用 `alist3` 库原生 `upload()` 方法，一次性 PUT 整文件，兼容官方 OpenList 后端
·`"chunked"`：使用自行实现的 Stream Chunking 客户端，需 OpenList_Chunk 后端，可绕过 CDN 上传大小限制
·ConfigEditor 中以只读下拉框（Combobox）形式提供选择，归类到"OpenList参数"分组

4. **API 架构文档拆分**
·原 `openlist-api-architecture.yaml` 拆分为 `openlist-official-api-architecture.yaml`（官方 OpenList 标准 API）和 `openlist-chunk-api-architecture.yaml`（OpenList_Chunk 独有的分块上传扩展 API）两个独立文件
·使用官方 OpenList 后端的用户只需导入 official 文件；使用 OpenList_Chunk 后端的用户可导入两个文件

5. **README 文档更新**
·核心技术栈表中"OpenList 云存储对接"部分更新，补充两种上传模式说明
·413 错误处理段落重构：新增 Nginx 流式上传配置示例（`proxy_request_buffering off` 等），Cloudflare 部分新增"方案A（推荐 OpenList_Chunk + chunked 模式）"
·默认配置文件 JSON 示例新增 `openlist_upload_mode` 配置项
·新增 `openlist_upload_mode` 两种取值的详细说明
·新增从 OpenList 官方分支迁移到 OpenList_Chunk 的 TIP 提示

### 2026-11-29（6.4发布）

1. **修复托盘图标退出后残留**
·原代码在 `icon.stop()` 后立即 `os._exit()`，而图标真正删除（`Shell_NotifyIcon(NIM_DELETE)`）发生在图标线程处理完 `WM_STOP` 之后，进程提前结束会在通知区域留下必须划过鼠标才消失的"幽灵图标"
·新增 `stop_tray_icon()`：先置 `icon.visible = False` 同步触发删除，再 `stop()` 并等待图标线程退出，等待超时后兜底再删一次
·托盘菜单退出、超时自动重启、控制台关闭/注销/关机事件、未捕获异常四条退出路径统一走该清理流程，`hide_tray_icon=true` 时所有清理均为空操作

2. **配置文件读取加固**
·解析失败时先备份为 `OBU6.4.json.bak-时间戳` 再重建默认配置，不再无声覆盖用户设置；原文件在重建成功前保持不动
·写入改为临时文件 + `os.replace` 原子替换，避免断电或崩溃留下半截 JSON
·读取使用 `utf-8-sig`，记事本保存的带 BOM 配置不再被误判为损坏
·损坏判定扩大到 JSON 语法错误、非 UTF-8 编码、顶层不是对象

3. **运行期状态不再写回配置文件**
·上传被临时禁用、精确备份路径为空等运行期赋值只作用于当前进程，重启后仍按配置文件执行
·唯一例外是精确备份开关：跑完一次（含复制中途失败）后永久写入 `false`，因为 `copytree` 的合并式覆盖会让备份目录残留已删除的文件、旧文件被反复覆盖

4. **新增自定义 ProgID 备份**
·新增 `custom_backup_enable`、`custom_progid`、`custom_backup_path`，可备份 WPS 文字（`KWPS.Application`）等未内置支持的 COM 应用
·`custom_com_access_mode` 支持 `auto`（先 `GetObject` 再 `Dispatch`）、`getobject`、`dispatch` 三种获取方式
·`custom_collection_attr` 支持自动探测 `Presentations` / `Documents`，也可手工指定属性名；填错时日志给出明确提示
·复用统一的备份管线，MD5 判重、只读属性处理、SaveAs 兜底、上传入队与内置项完全一致

5. **ConfigEditor 修复与增强**
·"自定义 ProgID"分组新增"获取方式""集合属性"两个下拉框，前者只读、后者可直接输入其它属性名；打开旧配置时自动补全新增键
·修复三处延迟执行的错误提示：回调在 `except` 块外引用 `e`，而 Python 3 在块结束时已删除该绑定，导致提示时抛 `NameError` 而不是显示失败原因
·修复上传测试早于登录回调完成时结果永远不显示的问题
·OpenList 测试的 `traceback.print_exc()` 移到 `except` 块内，可打印真实调用栈
·清除全部 pyflakes 告警（4 处无占位符 f-string、无效 `nonlocal`、未使用赋值）

### 2026-12-06（6.5发布）

1. **上传可靠性**
·上传前不再删除远端同名文件，改为显式 `Overwrite` 覆盖，上传失败或进程中断时云端旧版本不再丢失
·新增强制上传标记：本地内容已变化的文件即使远端同名也会重新上传，初始化清理队列时不再误丢弃
·上传前检查本地文件是否存在，备份文件被清理或备份盘断开时移除失效队列项，不再无限重试刷日志
·`upload_max_retries`、`upload_retry_wait` 非法时回退默认值，上传线程入口保证运行标志必定复位
·SaveAs 分支补上上传开关判断；源文件恢复可读后清除 SaveAs 标记，恢复正常 MD5 比对

2. **OpenList 登录与初始化**
·新增 `openlist_auth_mode` 登录方式：`password`（账号+密码，默认，登录一次并复用令牌）或 `token`（长效令牌，不登录、不过期）
·新增 `openlist_token`、`openlist_token_expire_hours`（默认 48 小时），密码方式在令牌到期前约 5 分钟自动重新登录
·初始化失败不再整会话禁用上传：`openlist_init_retry_enable` 开启时按 `openlist_init_retry_interval`（默认 3600 秒）固定间隔重试，队列继续累积，连接恢复后自动补传
·初始化、缓存刷新、连接测试遇到 401 时丢弃旧客户端并重新登录；认证判定改为 401 数字与明确短语，文件名含 token 不再误判
·目标文件夹校验遇到 401 不再误判为路径无效并禁用上传；初始化过程异常必定复位启动标志
·恢复 `upload_cache_expire_seconds` 远端文件缓存（默认 1800 秒），到期后台刷新，刷新失败保留旧缓存
·上传模式增加白名单校验，未知取值回退 `standard`

3. **本地备份可靠性**
·备份写入 `.part` 临时文件，成功后再 `os.replace` 原子替换，中断不会留下半截文件或破坏旧备份
·精确备份拒绝目标等于源或位于源目录内部，避免 `copytree` 自我递归；成功后仅原子写回 `accurate_backup_enable=false`
·Core 版与标准版对齐：配置损坏先备份再重建、原子写、数值兜底、精确备份防护、SaveAs 标记复位、集合读取前失败不崩溃
·MD5 计算块大小由 8 KB 提升至 1 MB

4. **单实例与超时**
·新增命名互斥体单实例保护，重复启动弹窗退出；超时重启携带 `--restarted` 参数，新实例等待旧实例释放后再启动
·Core 版使用独立互斥体 `Local\OfficeBackupUtilitiesCore`，与标准版互不影响
·超时计时改用 `threading.Timer` 并在退出时取消，避免计时线程残留与竞态

5. **配置与日志健壮性**
·配置读取支持 BOM，顶层非对象或编码错误按损坏处理；损坏文件先备份为 `.bak-时间戳` 再重建默认配置
·配置写入统一改为临时文件 + `os.replace` 原子替换
·`interval`、`backup_timeout`、`upload_retry_wait` 为 0 或非法值时，启动时自动回退默认值，避免忙轮询或立即重启
·`log_print`、日志初始化、全局异常处理器增加异常保护，日志文件被占用、磁盘满或无控制台时不再中断备份或阻止启动

6. **ConfigEditor**
·新增"登录方式"只读下拉、长效令牌与令牌有效期输入
·整数字段增加范围校验与失焦恢复，只接受 ASCII 数字，上标 `²` 等字符不再触发异常
·配置读取支持 BOM 并校验根节点必须是 JSON 对象，保存改为原子写
·连接测试登录失败会显示原因，不再停在"测试中"；测试上传显式覆盖，避免残留测试文件导致误报
·6.5Core 版本连通性测试给出明确提示（该版本没有云盘上传功能）
·COM 接口测试新增“自定义 ProgID”一行：按当前配置的 `custom_progid`、`custom_com_access_mode`、`custom_collection_attr` 连接并列出文档，失败时给出获取方式、集合属性或 ProgID 的具体原因

7. **清理**
·删除死代码 `is_file_in_upload_queue`、`is_file_on_openlist`、`file_skip_count`

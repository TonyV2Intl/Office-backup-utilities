import win32com.client as win32   #导入win32com.client库，用于通过COM接口与Microsoft Office应用程序交互
import pystray   #导入pystray库，用于创建系统托盘图标
from pystray import MenuItem as item   #从pystray库中导入MenuItem类，用于创建托盘菜单项
from PIL import Image   #导入PIL库的Image模块，用于处理图标图像（pystray需要）

import os   #导入os模块，用于处理文件和目录路径操作
import shutil   #导入shutil模块，用于复制文件并保留元数据
import time   #导入time模块，用于时间相关操作
import datetime   #导入datetime库，用于计算备份所用时间
from collections import defaultdict  #导入collections库的defaultdict方法，用于跟踪单个文件的跳过次数
import hashlib   #导入hashlib库，用于计算文件MD5值
import sys   #导入sys模块，用于处理系统相关操作
import traceback   #导入traceback模块，用于获取详细的异常信息
import threading  #导入threading库，用于多线程操作
import json  #导入json库，用于处理配置文件的读写
import math  #导入math库，用于检查数值是否有限
import re  #导入re库，用于精确匹配HTTP状态码
import ctypes   #导入ctypes库，用于调用Windows API函数
import subprocess  #导入subprocess模块，用于启动新进程
import asyncio  #导入asyncio模块，用于异步操作


#单实例互斥：避免托盘程序被重复启动后，两个进程同时轮转日志、对同一远端文件互删互传
_single_instance_mutex = None   #保存互斥体句柄，进程存活期间不能释放

def _acquire_single_instance():   #返回True表示可以继续启动
    global _single_instance_mutex   #声明全局变量，持有句柄防止被回收
    if os.name != 'nt':   #非Windows环境（语法检查、单元测试）不做限制
        return True
    try:
        kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)   #使用独立的last_error，避免被其他调用覆盖
        kernel32.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_bool, ctypes.c_wchar_p]   #显式声明参数类型，防止64位句柄被截断
        kernel32.CreateMutexW.restype = ctypes.c_void_p
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        is_restarted = '--restarted' in sys.argv   #超时重启拉起的子进程需要等待旧进程退出
        deadline = time.time() + (20 if is_restarted else 0)   #手动重复启动立即提示，重启场景最多等20秒
        while True:
            handle = kernel32.CreateMutexW(None, False, 'Local\\OfficeBackupUtilities')   #创建或打开同名互斥体
            if not handle:   #创建失败（权限异常等）时放行，避免程序完全无法启动
                return True
            if ctypes.get_last_error() != 183:   #ERROR_ALREADY_EXISTS说明已有实例在运行
                _single_instance_mutex = handle   #持有句柄直到进程结束
                return True
            kernel32.CloseHandle(handle)   #本进程不需要这个句柄
            if time.time() >= deadline:   #等待超时，旧实例仍未退出
                ctypes.windll.user32.MessageBoxW(None, 'Office Backup Utilities 6.5 已在运行，请勿重复启动。\n\nOffice Backup Utilities 6.5 is already running.', 'Office Backup Utilities', 0x40)
                return False
            time.sleep(0.25)   #等待旧进程释放互斥体
    except Exception:   #任何API异常都不应阻止程序启动
        return True

if not _acquire_single_instance():   #已有实例在运行
    sys.exit(0)   #直接退出，避免干扰正在运行的实例



#设定默认配置文件
default_config = {
    #指定备份路径，注意路径中的反斜杠需要转义
    "ppt_backup_path": "C:\\Officebackup\\pptbackup",   #PPT、WPS备份路径
    "word_backup_path": "C:\\Officebackup\\wordbackup",   #Word备份路径
    "custom_backup_path": "C:\\Officebackup\\custombackup",   #自定义ProgID应用的备份路径
    #指定轮询间隔
    "interval": 60,   #指定执行完一轮操作后等待的时间间隔，单位为秒（默认60秒）
    #功能开启或禁用
    "ppt_backup_enable": True,   #PPT备份功能
    "word_backup_enable": True,   #Word备份功能
    "wps_backup_enable": True,   #WPS备份功能
    "custom_backup_enable": False,   #自定义ProgID备份功能（用于WPS文字等未内置支持的兼容应用）
    "custom_progid": "",   #自定义应用的COM ProgID，例如WPS文字的KWPS.Application
    "custom_com_access_mode": "auto",   #获取COM对象的方式："auto"（先GetObject后Dispatch）、"getobject"（仅连接已运行实例）、"dispatch"（由COM启动）
    "custom_collection_attr": "auto",   #文档集合属性名："auto"（依次探测Presentations、Documents）或手动填写，如Documents
    "upload_to_openlist_enable": True,   #上传到OpenList功能
    #OpenList参数
    "openlist_url": "",   #OpenList服务器URL
    "openlist_auth_mode": "password",   #OpenList登录方式："password"为账号+密码（默认），"token"为长效令牌
    "openlist_username": "",   #OpenList用户名（账号+密码方式使用）
    "openlist_password": "",   #OpenList密码（账号+密码方式使用）
    "openlist_token": "",   #OpenList长效令牌（令牌方式使用，在管理界面-其他-最底部获取）
    "openlist_token_expire_hours": 48,   #账号+密码登录得到的令牌有效期，单位为小时（OpenList默认48小时）
    "openlist_target_folder": "",   #目标文件夹路径（相对路径，根目录用"/"表示）
    "openlist_upload_mode": "standard",   #OpenList上传模式，"standard"为标准上传（原alist3库方式，默认，兼容官方OpenList后端），"chunked"为分块上传（绕过CDN大小限制，需OpenList_Chunk后端）
    "openlist_init_retry_enable": True,   #OpenList初始化失败后是否定时重试
    "openlist_init_retry_interval": 3600,   #初始化失败后的重试间隔，单位为秒（默认1小时）
    #文件夹精确备份功能
    "accurate_backup_enable": False,   #是否启用文件夹精确备份功能
    "accurate_backup_source_path": "",   #精确备份源文件夹路径
    "accurate_backup_target_path": "",   #精确备份目标文件夹路径
    #托盘图标、控制台行为与日志保存设置
    #"tray_left_click_behavior": "open_console",   #托盘图标左键点击行为，选项有"open_console"（打开控制台）和"exit_program"（退出程序）（无法生效）
    "hide_tray_icon": False,   #是否隐藏托盘图标，True为隐藏，False为显示（默认）
    "show_console_window_at_startup": False,   #程序启动时显示控制台窗口，True为显示，False为隐藏（默认）
    "save_log": True,   #是否保存日志到OBUlatest.log文件，True为保存（默认），False为不保存
    "archive_previous_log": True,   #是否在程序启动时归档之前的日志（重命名为OBUprevious.log），True为归档（默认），False为直接覆盖
    "log_abnormal_upload": False,   #是否记录上传异常的文件到OBUabnormal.txt，True为记录，False为不记录（默认）
    #超时和重试设置
    "backup_timeout": 600,   #备份操作超时时间，单位为秒（默认10分钟）
    "upload_retry_wait": 30,   #上传重试等待时间，单位为秒（默认30秒）
    "upload_max_retries": "",   #上传最大重试次数，默认为空，表示无限次重试
    "upload_cache_expire_seconds": 1800   #远端文件列表缓存有效期，单位为秒（默认30分钟）
}
CONFIG_PATH = 'OBU6.5.json'   #配置文件路径（与程序同目录）

# 注意：运行期对 config 的修改（上传被临时禁用、路径为空时禁用精确备份等）只作用于当前进程，绝不写回配置文件。
# 唯一例外是精确备份跑完一次后把 accurate_backup_enable 永久置为 False（copytree 合并式覆盖会污染备份目录，
# 同一目录只允许备份一次），由 _persist_accurate_backup_disabled() 只改这一个键，其余键一律沿用磁盘现值。
def _write_config_atomic(data, path=CONFIG_PATH):   #原子写入配置文件，避免断电或崩溃留下半截JSON
    tmp_path = path + '.tmp'   #先写入临时文件
    try:
        with open(tmp_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=4, ensure_ascii=False)   #写入完整内容
            f.flush()   #刷新Python缓冲区
            os.fsync(f.fileno())   #落盘，确保数据真正写入磁盘
        os.replace(tmp_path, path)   #同目录原子替换，旧文件要么完整保留、要么被完整替换
    except Exception:   #序列化或写入失败时清理临时文件
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:   #清理失败不掩盖原始异常
            pass
        raise

def _backup_broken_config(path=CONFIG_PATH):   #解析失败的配置先备份，保留现场供用户手工恢复
    backup_path = path + '.bak-' + time.strftime('%Y%m%d-%H%M%S')   #备份名带时间戳，避免覆盖旧备份
    shutil.copy2(path, backup_path)   #复制而不是改名，原文件在重建成功前保持不动
    return backup_path

try:   #读取并解析配置文件
    with open(CONFIG_PATH, 'r', encoding='utf-8-sig') as f:   #尝试读取配置文件（utf-8-sig 兼容记事本写入的BOM）
        config = json.load(f)   #加载JSON配置内容
    if not isinstance(config, dict):   #顶层必须是对象，数组或字符串同样视为损坏
        raise ValueError('Configuration root must be a JSON object')
except FileNotFoundError:   #配置文件不存在（首次运行）
    config = dict(default_config)   #使用默认配置的副本，避免后续运行期修改污染 default_config
    _write_config_atomic(config)   #创建默认配置文件
except (json.JSONDecodeError, UnicodeDecodeError, ValueError) as e:   #配置文件无法解析
    try:
        print('Failed to parse ' + CONFIG_PATH + ': ' + str(e))   #提示解析失败原因
    except Exception:   #无控制台时忽略
        pass
    try:
        backup_path = _backup_broken_config()   #先备份损坏的原文件
        try:
            print('Original file has been backed up to ' + backup_path + ', rebuilding with default configuration')   #提示备份位置
        except Exception:   #无控制台时忽略
            pass
    except Exception as backup_error:   #备份失败（磁盘满、只读目录）不能阻止程序用默认配置启动
        try:
            print('Failed to back up broken configuration: ' + str(backup_error) + ', rebuilding with default configuration')   #提示备份失败
        except Exception:   #无控制台时忽略
            pass
    config = dict(default_config)   #使用默认配置的副本
    _write_config_atomic(config)   #再写入全新的默认配置
else:   #解析成功，按默认配置补全缺失键
    config_changed = False   #标记配置是否有变更
    for key, value in default_config.items():   #如果现有配置文件有缺漏，根据默认配置项自动补全
        if key not in config:   #检查配置项是否存在
            config[key] = value   #添加缺失的配置项
            config_changed = True   #标记配置已变更
    if config_changed:   #如果配置文件有新增项，写回配置文件
        _write_config_atomic(config)   #原子写回更新后的配置

_config_snapshot = dict(config)   #记录启动时的配置快照，供精确备份自动关闭时作兜底基底（不含运行期临时改动）
_accurate_backup_disabled_persisted = False   #精确备份的关闭是否已写入磁盘，避免重复写盘



_save_log_configured = bool(config.get('save_log'))   #记录配置文件中的原始值，供兜底快照还原

if config.get('save_log'):   #检查是否启用日志保存功能
    try:
        if os.path.exists('OBUlatest.log'):   #如果日志文件存在
            if config.get('archive_previous_log'):   #如果启用归档功能
                # 将旧日志重命名为OBUprevious.log
                if os.path.exists('OBUprevious.log'):   #检查旧归档日志是否存在
                    os.remove('OBUprevious.log')   #删除旧归档日志
                os.rename('OBUlatest.log', 'OBUprevious.log')   #重命名当前日志为归档日志
            else:   #如果禁用归档功能，直接删除旧日志
                os.remove('OBUlatest.log')   #删除旧日志文件
        log_file = open('OBUlatest.log', 'a', encoding='utf-8')   #以追加模式打开日志文件
        # 写入版权信息和开始运行时间戳到控制台和日志文件
        header = 'Office Backup Utilities 6.5\nCopyright (C) 2024-2026 TonyV2Intl\nSession starts at: ' + time.strftime('%Y-%m-%d %H:%M:%S')   #构建日志头信息
        try:
            print(header + '\n')   #打印到控制台
        except Exception:   #无控制台时忽略，日志仍写文件
            pass
        log_file.write(header + '\n\n')   #写入日志文件
        log_file.flush()   #刷新文件缓冲区，确保日志消息立即写入文件
    except Exception as e:   #日志被占用、目录只读或磁盘满时不能阻止程序启动
        config['save_log'] = False   #本次会话不再尝试写日志
        try:
            print('Failed to initialize log file: ' + str(e) + ', logging disabled for this session')
        except Exception:   #无控制台时连提示也无法输出
            pass

runid = 0   #日志序号必须在任何一次 log_print 之前初始化

def log_print(msg, source='main'):   #定义日志打印函数
    global runid    #声明全局变量runid，以便在函数内修改其值
    runid+=1   #运行计数器累加
    log_msg= time.strftime('[%H:%M:%S-#') + str(runid) + '-' + source + '] ' + msg   # 打印带时间戳和来源的日志消息到控制台
    try:
        print(log_msg)   # 打印日志消息到控制台（pythonw/无控制台时 stdout 为 None）
    except Exception:   #控制台不可用时忽略，日志仍写文件
        pass
    if config.get('save_log'):   #如果启用日志保存功能，则将日志消息写入日志文件
        try:
            log_file.write(log_msg + '\n')   # 将日志消息写入日志文件
            log_file.flush()   #刷新文件缓冲区，确保日志消息立即写入文件
        except Exception:   #日志文件被关闭、磁盘满或被删除时不能让业务逻辑崩溃
            config['save_log'] = False   #写不进去就停止尝试，避免每次日志都抛异常
            try:
                print(time.strftime('[%H:%M:%S]') + ' Log file is no longer writable, logging disabled for this session')
            except Exception:   #无控制台时连提示也无法输出
                pass



def _numeric_config(key, default, minimum):   #读取数值配置，非法或过小时回退默认值
    value = config.get(key, default)   #取当前配置值
    try:
        if isinstance(value, bool):   #True/False不是有效数值
            raise ValueError
        number = float(value)   #兼容JSON里的整数、浮点数和数字字符串
    except (TypeError, ValueError, OverflowError):   #非数字内容或大到无法转换
        log_print('Invalid ' + key + ' value ' + repr(value) + ', using default ' + str(default))   #记录回退原因
        return default
    if not math.isfinite(number) or number < minimum:   #NaN、无穷大、0或负数都不能用于sleep/计时
        log_print('Invalid ' + key + ' value ' + repr(value) + ' (minimum ' + str(minimum) + '), using default ' + str(default))   #记录回退原因
        return default
    return int(number) if number.is_integer() else number   #整数值保持int，避免写回配置时变成60.0

#数值配置兜底：0或非数字会让主循环忙轮询、超时线程立即重启，启动时统一纠正（只改内存，不写盘）
for _key, _default, _minimum in (
    ('interval', 60, 1),
    ('backup_timeout', 600, 1),
    ('upload_retry_wait', 30, 1),
    ('openlist_init_retry_interval', 3600, 1),
    ('openlist_token_expire_hours', 48, 1),
    ('upload_cache_expire_seconds', 1800, 1),
):
    config[_key] = _numeric_config(_key, _default, _minimum)
_config_snapshot = dict(config)   #快照同步为纠正后的值，兜底写盘不会把非法值带回去
_config_snapshot['save_log'] = bool(config.get('save_log')) or _save_log_configured   #日志初始化失败只影响本次会话，不能永久写回false
del _key, _default, _minimum   #清理临时循环变量



console_visible = config.get('show_console_window_at_startup')   #获取控制台窗口初始状态参数（默认为隐藏）
console_window = ctypes.windll.kernel32.GetConsoleWindow()   #获取控制台窗口句柄
if not console_visible:   #如果配置为隐藏控制台窗口
    ctypes.windll.user32.ShowWindow(console_window, 0)   #隐藏控制台窗口（SW_HIDE）



#初始化变量
SaveAs_method_activated = defaultdict(bool)  # 使用字典记录每个文件是否已激活SaveAs方法
Existed_in_this_session = defaultdict(bool)  # 使用字典记录每个文件是否在本次运行中出现过，让之前会话中已经备份过的文件在程序重启后正常进行第一次备份
upload_queue = []  # 初始化上传队列
upload_queue_forced = set()  # 因本地内容变化而必须上传的文件名，初始化清理时不能按“远端同名”丢弃
upload_thread_lock = threading.Lock()  # 上传线程锁，确保只有一个上传线程在运行
upload_thread_running = False  # 上传线程运行标志
openlist_remote_files = set()  # 远端OpenList目标文件夹中的文件列表（文件名集合）
openlist_remote_files_updated_at = 0.0  # 远端文件列表最后一次成功刷新的时间
openlist_remote_files_last_attempt = 0.0  # 远端文件列表最后一次尝试刷新的时间（失败退避用）
openlist_cache_refresh_thread = None  # 后台刷新远端文件列表的线程
openlist_cache_refresh_lock = threading.Lock()  # 保证同一时间只有一个刷新线程
openlist_init_retry_at = 0.0  # 下次允许重试OpenList初始化的时间
openlist_ready = False  # OpenList初始化完成标志
openlist_init_started = False  # OpenList初始化线程启动标志（用于延迟初始化和失败重试）
openlist_client = None  # 复用的OpenList客户端（初始化时登录一次，之后只刷新过期令牌）
openlist_client_token_time = 0.0  # 当前令牌的获取时间
openlist_client_lock = threading.Lock()  # 保护客户端与令牌的创建、失效
_openlist_auth_mode_warned = False  # openlist_auth_mode 写错时只提示一次
accurate_backup_running = False  # 精确备份线程运行标志
icon = None   #托盘图标对象（在模块末尾创建，这里先初始化为None，确保退出流程可安全调用）
icon_task = None   #托盘图标线程对象（未启用托盘时为None）
shutdown_lock = threading.Lock()   #退出流程互斥锁，保证退出逻辑只执行一次
shutdown_started = False   #退出流程是否已开始

def add_to_upload_queue(file_name, file_path, force=False):   #原子性地添加文件到上传队列（检查+添加在同一锁内），并触发延迟初始化
    added = False   #标记是否真正加入队列
    
    with upload_thread_lock:   #获取上传线程锁，保证原子操作
        if force:   #本地内容已变化：即使远端同名也必须覆盖上传
            upload_queue_forced.add(file_name)   #记录强制上传标记，初始化清理时保留
        if any(item[0] == file_name for item in upload_queue):   #检查文件是否已在队列中
            return False   #已存在则返回False，不重复添加
        upload_queue.append((file_name, file_path))   #添加文件到上传队列
        added = True   #记录添加结果

    if added:   #只有真正入队才检查初始化，避免重复入队时反复触发
        _maybe_start_openlist_init()   #未初始化且已到重试时间时启动初始化线程
    
    return added   #只有真正加入队列才返回True，便于调用方区分重复入队

#从配置文件读取变量
sleeptime=config.get('interval')   #轮询间隔（默认为60秒）
ppt_save_folder=config.get('ppt_backup_path')   #ppt备份路径
word_save_folder=config.get('word_backup_path')   #word备份路径
'''behavior = config.get('tray_left_click_behavior')  # 托盘图标左键点击行为（默认为打开控制台）（无法生效）'''



# OpenList相关变量默认值
openlist_url = ''   #OpenList服务器URL
openlist_username = ''   #OpenList用户名
openlist_password = ''   #OpenList密码
openlist_target_folder = '/'   #OpenList目标文件夹路径

def _openlist_auth_mode():   #当前登录方式："password"（账号+密码）或"token"（长效令牌）
    global _openlist_auth_mode_warned   #配置写错时只提示一次，避免每次上传都刷日志
    mode = str(config.get('openlist_auth_mode') or 'password').strip().lower()
    if mode not in ('password', 'token'):   #无法识别的取值按默认方式处理
        if not _openlist_auth_mode_warned:
            log_print('Unknown openlist_auth_mode ' + repr(mode) + ', falling back to password', source='openlist')
            _openlist_auth_mode_warned = True
        return 'password'
    return mode

if config.get('upload_to_openlist_enable'):   #只有启用上传功能时才进行相关初始化
    try:   #确认AList3SDK已安装
        import importlib   #用import_module探测，避免为“只检查是否存在”留下未使用的导入
        importlib.import_module('alist')   #真正的导入延迟到首次使用，未安装时在这里失败
    except ImportError:   #捕获导入异常
        log_print("alist3 not found, upload function disabled for this session")   #记录导入失败
        config['upload_to_openlist_enable'] = False   #当前会话禁用上传功能（不修改配置文件）

    # 从配置文件读取OpenList变量
    openlist_url = config.get('openlist_url')   #读取服务器URL
    if openlist_url:   #如果URL不为空
        openlist_url = openlist_url.rstrip('/')   #移除末尾斜杠
    openlist_username = config.get('openlist_username')   #读取用户名
    openlist_password = config.get('openlist_password')   #读取密码
    openlist_target_folder = config.get('openlist_target_folder')   #读取目标文件夹路径
    if openlist_target_folder:   #如果目标文件夹不为空
        openlist_target_folder = openlist_target_folder.rstrip('/')   #移除末尾斜杠
        if not openlist_target_folder.startswith('/'):   #检查是否以斜杠开头
            openlist_target_folder = '/' + openlist_target_folder   #添加开头斜杠
    if not openlist_target_folder or openlist_target_folder == '':   #如果目标文件夹为空
        openlist_target_folder = '/'   #默认为根目录



#OpenList_Chunk分块上传的块大小（字节），设置为90MB以绕过Cloudflare免费版100MB的上传大小限制
OPENLIST_CHUNK_SIZE = 90 * 1024 * 1024

async def chunked_stream_upload(client, target_file_path, local_file_path):   #使用Stream Chunking方式分块上传文件，绕过CDN上传大小限制（OpenList_Chunk后端通过Content-Range头实现零拷贝管道流式上传）
    from urllib.parse import quote   #导入URL编码函数
    import aiohttp   #导入aiohttp库用于异步HTTP请求

    file_size = os.path.getsize(local_file_path)   #获取本地文件大小
    if file_size == 0:   #如果是空文件
        client.headers['Overwrite'] = 'true'   #空文件同样显式覆盖，避免残留旧内容
        try:
            return await client.upload(target_file_path, local_file_path)   #空文件直接使用标准上传（无需分块）
        finally:
            client.headers.pop('Overwrite', None)   #不要把这个头带到后续请求

    encoded_path = quote(target_file_path)   #对目标文件路径进行URL编码
    base_headers = {   #构建基础请求头
        "Authorization": client.token,   #JWT认证令牌（登录后从client对象获取）
        "File-Path": encoded_path,   #目标文件路径（URL编码）
        "Overwrite": "true",   #覆盖已存在的远端文件
        "User-Agent": client.headers.get("User-Agent", ""),   #用户代理
    }

    upload_url = client.endpoint.rstrip('/') + '/api/fs/put'   #构建上传URL（与标准AList流式上传相同的端点）
    total_chunks = (file_size + OPENLIST_CHUNK_SIZE - 1) // OPENLIST_CHUNK_SIZE   #计算总块数（向上取整）

    if total_chunks > 1:   #如果需要分块上传（文件大于块大小）
        log_print('Chunked upload: ' + str(total_chunks) + ' chunks, chunk size: ' + str(round(OPENLIST_CHUNK_SIZE / 1024 / 1024, 2)) + ' MB', source='openlist')   #记录分块上传信息

    async with aiohttp.ClientSession() as session:   #创建异步HTTP会话
        with open(local_file_path, 'rb') as f:   #以二进制只读模式打开本地文件
            sent = 0   #已发送字节数
            chunk_index = 0   #当前块索引（从0开始）
            while sent < file_size:   #循环发送所有块直到文件结束
                chunk_data = f.read(OPENLIST_CHUNK_SIZE)   #从文件读取一块数据
                if not chunk_data:   #如果读取到空数据（文件已读完）
                    break   #退出循环
                chunk_len = len(chunk_data)   #当前块实际大小（字节）
                start = sent   #当前块在文件中的起始字节位置
                end = sent + chunk_len - 1   #当前块在文件中的结束字节位置
                content_range = "bytes " + str(start) + "-" + str(end) + "/" + str(file_size)   #构建Content-Range头（格式：bytes start-end/total）

                headers = base_headers.copy()   #复制基础请求头（避免修改原始头）
                headers["Content-Range"] = content_range   #设置Content-Range头（触发服务器分块上传逻辑）

                async with session.put(upload_url, data=chunk_data, headers=headers) as response:   #发送PUT请求上传当前块
                    result = await response.json()   #解析服务器响应JSON
                    if result.get("code") != 200:   #如果服务器返回非200状态码（上传失败）
                        raise Exception("Chunk " + str(chunk_index) + "/" + str(total_chunks) + " upload failed: " + str(result.get("message", "unknown error")))   #抛出异常，由外层错误处理捕获

                sent += chunk_len   #更新已发送字节数
                chunk_index += 1   #块索引加1

                if total_chunks > 1:   #如果分块上传（多块文件）
                    log_print('Chunk ' + str(chunk_index) + '/' + str(total_chunks) + ' uploaded (' + str(round(chunk_len / 1024 / 1024, 2)) + ' MB)', source='openlist')   #记录当前块上传进度

    return True   #返回上传成功



def _openlist_token_seconds():   #账号+密码登录得到的令牌有效期（秒）
    return _numeric_config('openlist_token_expire_hours', 48, 1) * 3600

def _openlist_token_expired():   #判断当前令牌是否需要重新获取
    if _openlist_auth_mode() == 'token':   #长效令牌不会过期，无需刷新
        return False
    if openlist_client is None:   #还没有登录过
        return True
    return time.time() - openlist_client_token_time >= max(_openlist_token_seconds() - 300, 60)   #提前5分钟刷新，避免上传途中过期

async def _ensure_openlist_client_async(force=False):   #创建或复用OpenList客户端，仅在需要时登录
    global openlist_client, openlist_client_token_time
    if openlist_client is not None and not force and not _openlist_token_expired():   #令牌仍有效，直接复用
        return openlist_client

    from alist import AListUser, AListAsync   #延迟导入，未安装alist3时由调用方捕获
    client = AListAsync(openlist_url)   #创建异步客户端

    if _openlist_auth_mode() == 'token':   #长效令牌方式：直接作为Authorization使用，不调用登录接口
        token = str(config.get('openlist_token') or '').strip()
        if not token:   #令牌为空属于配置错误
            raise ValueError('openlist_auth_mode is token but openlist_token is empty')
        client.token = token   #上传和列目录都从client.token读取
        client.headers['Authorization'] = token
        log_print('OpenList client initialized with long-term token', source='openlist')
    else:   #账号+密码方式：登录一次，之后复用返回的令牌
        if not openlist_username:   #用户名为空属于配置错误
            raise ValueError('openlist_auth_mode is password but openlist_username is empty')
        await client.login(AListUser(openlist_username, openlist_password))   #失败会抛出异常
        log_print('OpenList login successful, token will be refreshed every ' + str(config.get('openlist_token_expire_hours')) + ' hours', source='openlist')

    openlist_client = client   #缓存客户端供后续上传和刷新复用
    openlist_client_token_time = time.time()   #记录令牌获取时间
    return client

def _ensure_openlist_client(force=False):   #同步包装：上传线程、初始化线程、刷新线程都通过它取客户端
    if openlist_client is not None and not force and not _openlist_token_expired():   #快速路径：令牌有效时直接复用，不创建事件循环
        return openlist_client
    with openlist_client_lock:   #保证并发场景下只登录一次
        if openlist_client is not None and not force and not _openlist_token_expired():   #等锁期间可能已被其他线程登录
            return openlist_client
        return asyncio.run(_ensure_openlist_client_async(force))

def _invalidate_openlist_client():   #令牌被服务端判定失效时丢弃缓存，下一轮重新登录
    global openlist_client
    with openlist_client_lock:
        openlist_client = None

def _is_openlist_auth_error(message):   #判断错误是否由令牌失效引起
    text = str(message).lower()
    if re.search(r'(?<!\d)401(?!\d)', text):   #只匹配独立的401，避免文件大小、路径中的数字误判
        return True
    return any(key in text for key in ('unauthorized', 'invalid token', 'token is invalid', 'token expired', 'token is expired', 'token has expired', 'authentication failed', 'not logged in', '未授权', '登录已过期'))   #不使用裸 token，避免文件名含 token 时误判

async def _fetch_remote_files_async(client):   #拉取远端文件列表并整体替换缓存
    global openlist_remote_files, openlist_remote_files_updated_at, openlist_remote_files_last_attempt
    files_set = set()   #本次拉取结果
    page = 1   #初始化页码
    per_page = 100   #每页获取100个文件
    try:
        while True:   #循环获取所有分页
            try:
                data = json.dumps({   #构建请求体
                    "path": openlist_target_folder,   #目标文件夹路径
                    "password": "",   #文件夹密码（空）
                    "page": page,   #页码
                    "per_page": per_page,   #每页数量
                    "refresh": False   #是否刷新缓存
                })
                r = await client._request("POST", "/api/fs/list", data=data, headers=dict(client.headers))   #复制请求头，避免与上传线程的临时Overwrite头相互影响
                client._isBadRequest(r, "获取失败")   #检查请求是否成功（code != 200时抛出异常）
                content = r.get("data", {}).get("content")   #获取文件列表内容（空文件夹时AList API返回null）
                if content is None:   #如果内容为None（空文件夹）
                    break   #退出循环，无需记录错误
                items = content   #获取文件列表项
            except Exception as e:   #任意一页失败都放弃本次刷新，保留旧缓存避免把“未拉到”误判成“远端不存在”
                log_print('Failed to fetch remote file list (page ' + str(page) + '): ' + str(e), source='openlist')
                if _is_openlist_auth_error(e):   #令牌被服务端拒绝时丢弃缓存，下次重新登录
                    _invalidate_openlist_client()
                    log_print('Remote file list rejected the token, will acquire a new one on next attempt', source='openlist')
                return False

            if not items:   #如果当前页为空
                break   #退出循环

            for entry in items:   #遍历当前页项目
                if not entry.get("is_dir", False):   #检查是否为文件（非文件夹）
                    files_set.add(entry.get("name", ""))   #添加到文件集合

            if len(items) < per_page:   #检查是否为最后一页
                break   #退出循环
            page += 1   #页码加1

        openlist_remote_files = files_set   #整体替换缓存，避免残留已删除的文件名
        openlist_remote_files_updated_at = time.time()   #记录本次刷新时间
        log_print('Fetched ' + str(len(files_set)) + ' files from remote folder', source='openlist')   #记录获取文件数量
        return True
    finally:
        openlist_remote_files_last_attempt = time.time()   #无论成功失败都记录尝试时间，失败时按TTL退避

def _refresh_remote_files_thread():   #后台刷新远端文件列表
    try:
        client = _ensure_openlist_client()   #复用已登录的客户端
        asyncio.run(_fetch_remote_files_async(client))
    except Exception as e:   #刷新失败不影响主循环，下次TTL到期再试
        log_print('Failed to refresh remote file cache: ' + str(e), source='openlist')
        if _is_openlist_auth_error(e):   #登录阶段就被拒绝时同样丢弃缓存
            _invalidate_openlist_client()
            log_print('Remote cache refresh rejected the token, will acquire a new one on next attempt', source='openlist')

def _start_remote_cache_refresh():   #启动一次后台刷新（同一时间只允许一个）
    global openlist_cache_refresh_thread
    with openlist_cache_refresh_lock:
        if openlist_cache_refresh_thread is not None and openlist_cache_refresh_thread.is_alive():   #已有刷新在跑
            return
        openlist_cache_refresh_thread = threading.Thread(target=_refresh_remote_files_thread)
        openlist_cache_refresh_thread.daemon = True
        openlist_cache_refresh_thread.start()

def _openlist_cache_expired():   #远端文件缓存是否已过有效期
    if openlist_remote_files_updated_at <= 0:   #从未成功拉取过，交由初始化流程处理
        return False
    newest = max(openlist_remote_files_updated_at, openlist_remote_files_last_attempt)   #失败尝试也计入，避免每轮都重试
    return time.time() - newest >= _numeric_config('upload_cache_expire_seconds', 1800, 1)

def _maybe_start_openlist_init():   #未初始化且到达重试时间时启动初始化线程
    global openlist_init_started
    if openlist_ready or openlist_init_started:   #已就绪或正在初始化
        return
    if not upload_queue:   #没有待上传文件时保持延迟初始化，避免空跑连接
        return
    if not config.get('upload_to_openlist_enable'):   #上传功能未启用
        return
    if time.time() < openlist_init_retry_at:   #还没到下次重试时间
        return
    openlist_init_started = True   #标记初始化线程已启动
    log_print('OpenList initialization triggered', source='openlist')   #记录日志
    init_thread = threading.Thread(target=init_openlist_async)
    init_thread.daemon = True
    try:
        init_thread.start()
    except Exception as e:   #线程创建失败时复位，避免永远不再尝试
        openlist_init_started = False
        log_print('Failed to start OpenList initialization thread: ' + str(e), source='openlist')

def _get_openlist_upload_mode():   #上传模式白名单，未知取值回退标准上传
    mode = str(config.get('openlist_upload_mode') or 'standard').strip().lower()
    if mode not in ('standard', 'chunked'):   #拼写错误不能静默切到需要特殊后端的模式
        log_print('Unknown openlist_upload_mode ' + repr(mode) + ', falling back to standard', source='openlist')
        return 'standard'
    return mode

def _upload_to_openlist_thread():   #在单独线程中执行上传操作（主体）
    retry_count = 0   #初始化重试计数器
    max_retries = config.get('upload_max_retries')   #获取最大重试次数配置
    if max_retries is None or max_retries == "":   #如果未配置或为空
        max_retries = float('inf')  # 无限次重试
    else:   #否则转换为整数
        try:
            max_retries = int(max_retries)   #兼容整数和数字字符串
            if max_retries < 0:   #负数没有意义，按非法值处理
                raise ValueError
        except (TypeError, ValueError, OverflowError):   #非数字内容不能让线程直接崩溃
            log_print('Invalid upload_max_retries value ' + repr(max_retries) + ', fallback to unlimited retries', source='openlist')   #记录回退原因
            max_retries = float('inf')  #回退为无限重试

    upload_retry_wait = config.get('upload_retry_wait', 30)   #获取重试等待时间配置
    try:
        upload_retry_wait = float(upload_retry_wait)   #兼容整数、浮点数和数字字符串
        if not math.isfinite(upload_retry_wait) or upload_retry_wait < 1:   #0会在失败时形成紧凑重试循环
            raise ValueError
    except (TypeError, ValueError, OverflowError):   #非数字或过小
        log_print('Invalid upload_retry_wait value ' + repr(config.get('upload_retry_wait')) + ', fallback to 30 seconds', source='openlist')   #记录回退原因
        upload_retry_wait = 30   #回退默认30秒

    while True:   #上传主循环
        # 当队列中有文件且上传功能启用时执行上传
        if not upload_queue or not config.get('upload_to_openlist_enable'):   #检查队列是否为空或上传功能是否禁用
            log_print('Upload queue is empty or upload disabled, upload thread exit', source='openlist')   #记录日志
            break   #退出线程

        log_print('Upload thread started, processing ' + str(len(upload_queue)) + ' file(s)', source='openlist')   #记录处理文件数量

        # 复制队列以避免在迭代时修改
        current_queue = list(upload_queue)   #复制当前队列快照
        failed_in_this_round = False   #标记本轮是否有失败文件

        for (upload_file, upload_source_path) in current_queue:
            log_print('Start to upload ' + upload_file + ' to OpenList', source='openlist')   #打印上传开始信息
            upload_start_time=datetime.datetime.now()   #记录上传操作开始时间
            
            try:
                upload_mode = _get_openlist_upload_mode()   #白名单校验，未知值回退标准上传
                client = _ensure_openlist_client()   #复用已登录客户端；令牌即将过期时会自动重新登录

                # 定义异步上传函数
                async def async_upload():
                    upload_result = False   #初始化上传结果标志
                    if not os.path.exists(upload_source_path):   #备份文件已被清理或所在磁盘已断开
                        log_print('Local file no longer exists, skip upload: ' + upload_file, source='openlist')   #记录跳过原因
                        return None   #特殊返回值：外层据此移除队列项，避免无限重试

                    # 构造目标文件路径
                    if openlist_target_folder == '/':   #如果目标文件夹是根目录
                        target_file_path = '/' + upload_file   #直接拼接文件名
                    else:   #否则拼接目标文件夹路径
                        target_file_path = openlist_target_folder + '/' + upload_file
                    
                    # 检查目标文件夹是否有效（使用mkdir测试）
                    try:
                        await client.mkdir(openlist_target_folder)   #尝试创建目标文件夹（已存在则不报错）
                        log_print('Target folder validated: ' + openlist_target_folder, source='openlist')   #记录验证成功
                    except Exception as e:   #创建失败：可能是路径无效，也可能是令牌失效
                        error_str = 'Target folder invalid: ' + str(e)   #构建错误信息
                        log_print('Target folder invalid: ' + openlist_target_folder + ', error: ' + str(e), source='openlist')   #记录错误
                        if _is_openlist_auth_error(e):   #401/令牌失效不是路径问题，丢弃客户端后重试
                            _invalidate_openlist_client()   #下一轮重新登录
                            log_print('OpenList token rejected while validating target folder, will acquire a new one on next attempt', source='openlist')   #记录重登原因
                            return False   #不禁用上传，交给外层重试
                        log_print('Upload function disabled for this session, please check target folder path  is valid in the configuration file', source='openlist')   #提示用户检查配置
                        if config.get('log_abnormal_upload'):   #检查是否启用异常记录
                            with open('OBUabnormal.txt', 'a', encoding='utf-8') as f:   #打开异常日志文件
                                f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} - {upload_file} - {error_str}\n")   #写入异常信息
                        config['upload_to_openlist_enable'] = False   #当前会话禁用上传功能（不修改配置文件）
                        return False   #返回失败
                    
                    # 直接覆盖远端同名文件，不再预先删除：先删后传会在上传失败时同时丢掉新旧版本
                    # 上传文件
                    file_size = os.path.getsize(upload_source_path)   #获取本地文件大小
                    log_print('Uploading: ' + upload_file + ', file size: ' + str(round(file_size / 1024, 2)) + ' KB', source='openlist')   #记录上传信息
                    
                    # 根据配置的上传模式选择上传方法，添加错误处理
                    try:
                        if upload_mode == 'standard':   #标准上传模式（使用alist3库的原生upload方法）
                            client.headers['Overwrite'] = 'true'   #显式要求覆盖同名文件，避免服务端拒绝
                            try:
                                upload_result = await client.upload(target_file_path, upload_source_path)   #异步执行标准上传
                            finally:
                                client.headers.pop('Overwrite', None)   #不要把这个头带到后续请求
                        else:   #分块上传模式（默认，使用OpenList_Chunk的Stream Chunking绕过CDN上传大小限制）
                            upload_result = await chunked_stream_upload(client, target_file_path, upload_source_path)   #异步执行分块上传
                        if upload_result:   #上传成功
                            log_print('Upload to OpenList successfully: ' + upload_file, source='openlist')   #记录成功日志
                        else:   #上传返回False
                            error_str = 'Upload returned False'   #构建错误信息
                            log_print('Upload to OpenList failed: ' + error_str, source='openlist')   #记录失败日志
                            if config.get('log_abnormal_upload'):   #检查是否启用异常记录
                                with open('OBUabnormal.txt', 'a', encoding='utf-8') as f:   #打开异常日志文件
                                    f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} - {upload_file} - {error_str}\n")   #写入异常信息
                    except Exception as e:   #捕获上传异常
                        error_str = str(e)   #获取异常信息
                        log_print('Upload failed: ' + error_str, source='openlist')   #记录失败日志
                        if _is_openlist_auth_error(error_str):   #令牌被服务端判定失效
                            _invalidate_openlist_client()   #丢弃缓存，下一轮重新获取令牌
                            log_print('OpenList token rejected, will acquire a new one on next attempt', source='openlist')   #记录重登原因
                        if 'currently being uploaded' in error_str:   #检测并发上传冲突
                            log_print('File is being uploaded by another session, removing conflict...', source='openlist')   #记录冲突信息
                            try:
                                await client.remove(target_file_path)   #尝试删除冲突文件
                                log_print('Removed conflicting upload session', source='openlist')   #记录冲突解决
                            except:   #删除失败则忽略
                                pass
                        if config.get('log_abnormal_upload'):   #检查是否启用异常记录
                            with open('OBUabnormal.txt', 'a', encoding='utf-8') as f:   #打开异常日志文件
                                f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} - {upload_file} - {error_str}\n")   #写入异常信息
                    
                    return upload_result   #返回上传结果
                
                # 运行异步上传函数
                upload_result = asyncio.run(async_upload())   #运行异步上传函数并获取结果
                
                # 检查上传是否成功
                if upload_result is None:   #本地文件已不存在，移除队列项，等下一轮备份重新产生
                    with upload_thread_lock:   #获取上传线程锁
                        if (upload_file, upload_source_path) in upload_queue:   #检查文件是否仍在队列中
                            upload_queue.remove((upload_file, upload_source_path))   #从队列中移除失效条目
                        upload_queue_forced.discard(upload_file)   #清除强制标记
                    log_print('Removed missing local file from upload queue: ' + upload_file, source='openlist')   #记录移除原因
                elif upload_result:   #上传成功
                    # 上传成功，从队列中移除文件
                    upload_end_time=datetime.datetime.now()   #记录上传操作结束时间
                    upload_used_time=upload_end_time-upload_start_time   #计算上传所用时间
                    log_print('Upload to OpenList finished: ' + upload_file + ' in ' + str(upload_used_time) + ' s', source='openlist')   #记录上传完成信息
                    with upload_thread_lock:   #获取上传线程锁
                        if (upload_file, upload_source_path) in upload_queue:   #检查文件是否仍在队列中
                            upload_queue.remove((upload_file, upload_source_path))   #从队列中移除文件
                        upload_queue_forced.discard(upload_file)   #已按最新内容覆盖上传，清除强制标记
                    openlist_remote_files.add(upload_file)   #添加到远端文件缓存
                else:   #上传失败
                    # 上传失败，保留文件在队列中，等待下次上传
                    upload_end_time=datetime.datetime.now()   #记录上传操作结束时间
                    upload_used_time=upload_end_time-upload_start_time   #计算上传所用时间
                    log_print('Upload to OpenList failed: ' + upload_file + ' in ' + str(upload_used_time) + ' s, will retry in next upload', source='openlist')   #记录失败信息
                    failed_in_this_round = True   #标记本轮有失败文件
                
            except Exception as e:   #捕获上传过程中的异常
                error_str = str(e)   #获取异常信息
                log_print('Upload to OpenList failed: ' + error_str, source='openlist')   #记录失败日志
                log_print('Traceback: ' + traceback.format_exc(), source='openlist')   #记录完整堆栈信息
                # 记录异常文件到OBUabnormal.txt
                if config.get('log_abnormal_upload'):   #检查是否启用异常记录
                    with open('OBUabnormal.txt', 'a', encoding='utf-8') as f:   #打开异常日志文件
                        f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} - {upload_file} - {error_str}\n")   #写入异常信息
                # 发生错误时，保留文件在队列中，等待下次上传
                upload_end_time=datetime.datetime.now()   #记录上传操作结束时间
                upload_used_time=upload_end_time-upload_start_time   #计算上传所用时间
                log_print('Upload to OpenList failed: ' + upload_file + ' in ' + str(upload_used_time) + ' s, will retry in next upload', source='openlist')   #记录失败信息
                failed_in_this_round = True   #标记本轮有失败文件
        
        # 处理完当前队列后，检查队列是否为空（所有文件都处理完了）
        if not upload_queue:   #检查上传队列是否为空
            log_print('All files uploaded successfully, upload thread exit', source='openlist')   #记录全部上传成功
            break   #退出线程

        # 检查队列是否还有文件（上传失败的）
        if failed_in_this_round:   #如果本轮有失败文件
            retry_count += 1   #重试计数器加1
            if max_retries != float('inf') and retry_count >= max_retries:   #检查是否达到最大重试次数
                # 达到最大重试次数，放弃剩余文件
                log_print('Max retries reached, ' + str(len(upload_queue)) + ' file(s) failed to upload', source='openlist')   #记录放弃信息
                break   #退出线程
            if max_retries == float('inf'):   #无限重试模式
                log_print('Some files failed to upload, waiting ' + str(upload_retry_wait) + ' seconds before retry (retry ' + str(retry_count) + ')', source='openlist')   #记录重试等待信息
            else:   #有限重试模式
                log_print('Some files failed to upload, waiting ' + str(upload_retry_wait) + ' seconds before retry (' + str(retry_count) + '/' + str(int(max_retries)) + ')', source='openlist')   #记录重试进度
            time.sleep(upload_retry_wait)   #等待指定时间后重试
        else:   #队列非空但没有失败的文件（新添加的文件）
            # 队列非空但没有失败的文件（新添加的文件），继续处理
            log_print('New files detected in queue, continuing upload', source='openlist')   #记录检测到新文件

def upload_to_openlist_thread():   #上传线程入口：无论正常结束还是异常退出都复位运行标志
    global upload_thread_running   #声明全局变量
    try:
        _upload_to_openlist_thread()   #执行上传主循环
    except Exception as e:   #线程内未预料的异常不能把标志永久留在True
        log_print('Upload thread crashed: ' + type(e).__name__ + ': ' + str(e), source='openlist')   #记录崩溃原因
    finally:
        upload_thread_running = False   #标记上传线程已结束，允许下一轮重新拉起
        log_print('Upload thread finished', source='openlist')   #记录线程结束

def check_file_exists_on_openlist(file_name):   #检查文件在Openlist上是否存在（使用本地缓存）
    if not config.get('upload_to_openlist_enable'):   #检查上传功能是否启用
        return False   #未启用则返回False
    if _openlist_cache_expired():   #缓存超过有效期时在后台重新拉取，本次先用旧缓存判断
        _start_remote_cache_refresh()
    return file_name in openlist_remote_files   #存在则返回True

async def _test_openlist_async(client):   #使用已认证的客户端验证目标文件夹并拉取文件列表
    try:
        await client.mkdir(openlist_target_folder)   #尝试创建目标文件夹（验证路径有效性）
        log_print('OpenList target folder validated: ' + openlist_target_folder, source='openlist')   #记录验证成功
    except Exception as e:   #创建失败，路径无效
        log_print('OpenList target folder invalid: ' + openlist_target_folder + ', error: ' + str(e), source='openlist')   #记录路径无效
        if _is_openlist_auth_error(e):   #401/令牌失效不是路径问题，丢弃客户端以便重新登录
            _invalidate_openlist_client()
        return False   #返回失败
    return await _fetch_remote_files_async(client)   #获取远端文件列表并更新缓存

def test_openlist_connection():   #测试OpenList连接（认证+目标文件夹验证+拉取文件列表）
    if not config.get('upload_to_openlist_enable'):   #检查上传功能是否启用
        return True   #未启用则直接返回成功
    auth_mode = _openlist_auth_mode()   #当前登录方式
    has_credentials = openlist_username if auth_mode == 'password' else str(config.get('openlist_token') or '').strip()
    if not openlist_url or not has_credentials or not openlist_target_folder:   #检查配置是否完整（密码本身可以为空）
        log_print('OpenList configuration incomplete, upload function disabled for this session', source='openlist')   #记录配置不完整
        config['upload_to_openlist_enable'] = False   #配置问题重试也没有意义，直接禁用
        return False   #返回失败

    try:
        client = _ensure_openlist_client()   #首次调用会登录（或装载长效令牌），之后复用
    except Exception as e:   #认证失败（网络异常、账号密码错误、令牌为空等）
        log_print('OpenList authentication failed: ' + str(e), source='openlist')   #记录认证失败
        if _is_openlist_auth_error(e):   #服务端明确拒绝时清掉可能残留的客户端
            _invalidate_openlist_client()
        return False   #由初始化流程决定是否定时重试

    try:
        return asyncio.run(_test_openlist_async(client))   #运行连接测试
    except Exception as e:   #捕获其他异常
        log_print('OpenList connection test failed: ' + str(e), source='openlist')   #记录连接测试失败
        if _is_openlist_auth_error(e):   #令牌在测试过程中失效
            _invalidate_openlist_client()
        return False   #返回失败

def upload_to_openlist():   #启动上传线程
    global upload_thread_running   #声明全局变量
    
    if not config.get('upload_to_openlist_enable'):   #检查上传功能是否启用
        return   #如果未启用，直接返回
    
    if not openlist_ready:   # OpenList初始化未完成，不启动上传线程
        return   #未初始化则返回
    
    # 使用锁确保只有一个上传线程在运行
    with upload_thread_lock:   #获取上传线程锁
        if upload_queue and not upload_thread_running:   #检查队列非空且无上传线程运行
            # 创建并启动上传线程
            upload_thread = threading.Thread(target=upload_to_openlist_thread)   #创建上传线程
            log_print('Upload thread starting', source='openlist')   #记录线程启动
            upload_thread.daemon = True  # 设置为守护线程，随主程序终止而结束
            upload_thread_running = True   #标记上传线程正在运行
            try:
                upload_thread.start()   #启动上传线程
            except Exception as e:   #线程创建失败时及时复位，避免永远不再尝试
                upload_thread_running = False   #复位运行标志
                log_print('Failed to start upload thread: ' + str(e), source='openlist')   #记录失败原因

def init_openlist_async():   #后台初始化OpenList连接和文件列表
    global openlist_ready, openlist_init_started, openlist_init_retry_at   #声明全局变量

    try:
        if not config.get('upload_to_openlist_enable'):   #检查上传功能是否启用
            openlist_ready = True   #标记初始化完成
            return   #未启用则直接返回

        log_print('OpenList initialization started in background', source='openlist')   #记录初始化开始
        result = test_openlist_connection()   #测试连接

        if result:   #连接测试成功
            log_print('OpenList initialization completed', source='openlist')   #记录初始化完成
            # 清理上传队列中已存在于远端的文件，避免重复上传
            removed_count = 0   #初始化移除计数器
            with upload_thread_lock:   #获取上传线程锁
                new_queue = []   #初始化新队列
                for file_name, file_path in upload_queue:   #遍历上传队列
                    # 本地内容已变化的文件必须覆盖远端同名文件，不能当作“已上传”丢掉
                    if file_name in openlist_remote_files and file_name not in upload_queue_forced:
                        removed_count += 1   #移除计数加1
                        log_print('Skipped upload (already exists on remote): ' + file_name, source='openlist')   #记录跳过信息
                    else:   #文件不在远端，或本地内容已变化
                        new_queue.append((file_name, file_path))   #添加到新队列
                upload_queue[:] = new_queue   #替换原队列
            if removed_count > 0:   #如果有文件被移除
                log_print('Removed ' + str(removed_count) + ' existing files from upload queue', source='openlist')   #记录移除数量
            openlist_ready = True   #标记初始化完成
            if upload_queue and config.get('upload_to_openlist_enable'):   #检查队列非空且上传功能启用
                upload_to_openlist()   #启动上传线程
            return   #初始化成功，无需重试

        if not config.get('upload_to_openlist_enable'):   #测试过程中因配置不完整被禁用，重试没有意义
            openlist_ready = True   #标记初始化流程已结束
            log_print('OpenList upload disabled due to incomplete configuration, retry skipped', source='openlist')   #记录跳过重试
            return   #直接返回

        if config.get('openlist_init_retry_enable'):   #连接失败但允许重试（网络未就绪、OpenList容器尚未启动等）
            retry_interval = _numeric_config('openlist_init_retry_interval', 3600, 1)
            openlist_init_retry_at = time.time() + retry_interval   #固定间隔重试，不做退避
            openlist_ready = False   #保持未就绪，上传线程不会启动，队列继续累积
            log_print('OpenList initialization failed, retry in ' + str(retry_interval) + ' seconds', source='openlist')   #记录重试计划
        else:   #重试已关闭，沿用原行为：仅当前会话禁用上传
            config['upload_to_openlist_enable'] = False   #当前会话禁用，不写回配置文件
            openlist_ready = True   #标记初始化流程已结束
            log_print('OpenList initialization failed and retry is disabled, upload function disabled for this session', source='openlist')   #记录禁用信息
    except Exception as e:   #未预料的异常不能把 openlist_init_started 永久留在 True
        log_print('OpenList initialization crashed: ' + type(e).__name__ + ': ' + str(e), source='openlist')
        if not openlist_ready:   #还没就绪时按失败处理，避免永久卡在“初始化中”
            if config.get('openlist_init_retry_enable'):
                retry_interval = _numeric_config('openlist_init_retry_interval', 3600, 1)
                openlist_init_retry_at = time.time() + retry_interval
                log_print('OpenList initialization will retry in ' + str(retry_interval) + ' seconds', source='openlist')
            else:
                config['upload_to_openlist_enable'] = False
                openlist_ready = True
                log_print('OpenList initialization crashed and retry is disabled, upload function disabled for this session', source='openlist')
    finally:
        openlist_init_started = False   #无论成功、失败还是异常，都允许下一轮重新触发


if config.get('upload_to_openlist_enable'):   #检查上传功能是否启用
    _auth_mode = _openlist_auth_mode()   #按登录方式检查必填项
    _has_credentials = openlist_username if _auth_mode == 'password' else str(config.get('openlist_token') or '').strip()
    if not openlist_url or not _has_credentials or not openlist_target_folder:   #检查OpenList配置是否完整（密码本身可以为空）
        log_print('OpenList URL, username/token or target folder is empty, force disabled upload function, please provide valid credentials in the configuration file')   #记录配置不完整
        config['upload_to_openlist_enable'] = False   #强制禁用上传功能
    del _auth_mode, _has_credentials   #清理临时变量

if config.get('accurate_backup_enable'):  # 检查精确备份功能是否启用
    source_path = config.get('accurate_backup_source_path')   #获取源文件夹路径
    target_path = config.get('accurate_backup_target_path')   #获取目标文件夹路径
    if not source_path or not target_path:   #如果精确备份功能开启但源路径为空或目标路径为空，则当前会话禁用精确备份功能
        log_print("Accurate backup disabled for this session, source path or target path for accurate backup is empty, please provide valid paths in the configuration file")
        config['accurate_backup_enable'] = False   #当前会话禁用（不修改配置文件）

if config.get('custom_backup_enable'):   #检查自定义ProgID备份是否启用
    if not (config.get('custom_progid') or '').strip() or not (config.get('custom_backup_path') or '').strip():   #ProgID或备份路径为空
        log_print('Custom ProgID backup disabled for this session, custom_progid or custom_backup_path is empty, please provide valid values in the configuration file')
        config['custom_backup_enable'] = False   #仅当前会话禁用，不写回配置文件



# 超时装饰器函数 - 主线程执行函数，子线程计时
def timeout(seconds, config_key=None):   #定义超时装饰器，seconds为默认超时时间，config_key为配置键名
    def decorator(func):   #装饰器函数
        def wrapper(*args, **kwargs):   #包装函数
            timeout_value = seconds   #初始化超时时间为默认值
            if config_key:   #如果指定了配置键
                timeout_value = _numeric_config(config_key, seconds, 1)   #非法值、0或负数回退默认值，避免立即触发重启
            
            finished = [False]   #函数是否已结束（正常返回或抛出异常）
            state_lock = threading.Lock()   #保护finished，避免函数返回与计时器到期同时判断
            
            # 超时回调：由threading.Timer在到期时执行
            def timer_fired():
                with state_lock:   #与wrapper的finally互斥
                    if finished[0]:   #函数已在计时器到期前结束，无需重启
                        return
                    finished[0] = True   #标记超时发生

                # 先打印超时信息（此时日志文件还未关闭）
                log_print(f"Function {func.__name__} exceeded timeout of {timeout_value} seconds, restarting program")   #记录超时信息
                # 先同步移除托盘图标，再重启，避免旧图标残留在通知区域
                stop_tray_icon(3.0)   #直接删除图标并等待图标线程退出
                # 关闭日志文件，解除占用
                config['save_log'] = False   #先禁用后续日志写入，避免其他线程向已关闭的文件写入
                if 'log_file' in globals():   #检查日志文件是否存在
                    try:
                        log_file.flush()   #刷新缓冲区
                        log_file.close()   #关闭日志文件
                        # 注意：关闭后不要再调用 log_print
                    except:   #关闭失败则忽略
                        pass
                # 启动新实例
                try:
                    # 获取当前运行的可执行文件路径
                    # sys.argv[0] 在打包为exe后指向实际的exe文件
                    current_exe = sys.argv[0]   #获取当前执行文件路径
                    if not os.path.isabs(current_exe):   #检查是否为绝对路径
                        current_exe = os.path.abspath(current_exe)   #转换为绝对路径

                    # 启动新实例
                    subprocess.Popen([current_exe, '--restarted'])   #启动新进程并告知它等待旧实例释放互斥体
                    time.sleep(1)  # 给新进程启动时间
                except Exception as e:   #启动失败
                    # 此时日志文件已关闭（save_log 已置 False），只能写控制台；无控制台时忽略写入失败
                    try:
                        print('Failed to start a new instance: ' + str(e))   #记录首选的启动方式失败原因
                    except Exception:   #控制台不可用（如 pythonw、无控制台的打包模式）
                        pass
                    # 如果sys.argv[0]失败，尝试其他方法
                    try:
                        # 尝试使用__file__（适用于未打包的情况）
                        script_path = os.path.abspath(__file__)   #获取脚本路径
                        subprocess.Popen([sys.executable, script_path, '--restarted'])   #使用Python解释器启动并传入重启标记
                        time.sleep(1)   #给新进程启动时间
                    except:   #再次失败则忽略
                        pass
                # 强制退出
                os._exit(1)   #强制退出当前进程
            
            # 启动一次性计时器：函数返回时cancel，不再为每轮留下睡满超时时间的线程
            timer = threading.Timer(timeout_value, timer_fired)
            timer.daemon = True  # 守护线程，主线程退出时自动退出
            timer.start()   #启动计时器
            
            try:
                # 执行实际函数
                return func(*args, **kwargs)   #返回函数执行结果
            except Exception as e:   #捕获函数执行异常
                log_print(f"Error in {func.__name__}: {str(e)}")   #记录异常信息
                return None   #返回None
            finally:
                with state_lock:   #标记函数已结束，计时器到期后直接返回
                    finished[0] = True
                timer.cancel()   #取消尚未到期的计时器并唤醒其内部等待
        return wrapper   #返回包装函数
    return decorator   #返回装饰器

# 计算文件MD5值的函数
def calculate_md5(file_path):  # 计算文件的MD5值
    hash_md5 = hashlib.md5()   #创建MD5哈希对象
    try:
        # 使用更大的块大小以提高性能
        with open(file_path, "rb") as f:   #以二进制只读模式打开文件
            for chunk in iter(lambda: f.read(1024 * 1024), b""):  # 使用1MB的块大小读取文件
                hash_md5.update(chunk)   #更新MD5哈希值
        return hash_md5.hexdigest()   #返回十六进制MD5值
    except Exception as e:   #捕获异常
        log_print('Error calculating MD5 for ' + file_path + ': ' + str(e))   #记录错误信息
        return None   #返回None

# 辅助函数：检查并移除文件只读属性
def remove_readonly(file_path):   #移除文件只读属性
    try:
        if os.path.exists(file_path):   #检查文件是否存在
            # 检查文件是否只读
            attrs = os.stat(file_path).st_mode   #获取文件权限属性
            # 移除只读属性
            if not (attrs & 0o200):  # 如果是只读的（无写入权限）
                os.chmod(file_path, attrs | 0o200)  # 添加写入权限
                log_print(f"Removed readonly attribute from {file_path}")   #记录移除只读属性
    except Exception as e:   #捕获异常
        log_print(f"Error removing readonly from {file_path}: {e}")   #记录错误信息

def _detect_collection_attr(app):   #自动探测应用暴露的文档集合属性，返回(属性名, 集合对象)
    for attr in ('Presentations', 'Documents'):   #PPT/WPS演示用Presentations，Word/WPS文字用Documents
        try:
            collection = getattr(app, attr)   #尝试获取集合对象
            _ = collection.Count   #访问Count以确认集合真实可用（属性不存在时会在此抛出异常）
            return attr, collection   #探测成功
        except Exception:   #该属性不存在或不可用，尝试下一个
            continue
    return None, None   #两种常见集合都不存在

def _backup_open_files(save_folder, app_progid, use_get_object, collection_attr, file_type_label):   #通用备份函数，参数化不同Office应用的差异
    file_collection = None   #提前占位：makedirs或COM连接失败时，异常处理分支不能再引用未定义变量
    try:   #开始异常捕获
        if not os.path.exists(save_folder):   #检查备份目录是否存在
            os.makedirs(save_folder)   #若不存在则创建备份目录（包括所有必要的父目录）
            log_print('Target backup folder not found, created: ' + save_folder + ' successfully')   #打印成功创建备份目录的信息
        
        if use_get_object is None:   #自动模式（自定义ProgID）：先尝试连接已运行实例，失败再启动
            try:
                app = win32.GetObject(Class=app_progid)   #尝试连接已运行的应用
            except Exception:   #应用未运行时退回Dispatch
                app = win32.Dispatch(app_progid)   #由COM启动应用
        elif use_get_object:   #判断是否使用GetObject方式获取COM对象（WPS用）
            app = win32.GetObject(Class=app_progid)   #使用GetObject获取已运行的Office应用实例
        else:   #使用Dispatch方式（PPT/Word用）
            app = win32.Dispatch(app_progid)   #启动或连接到Office应用实例

        if collection_attr is None:   #未指定集合属性时自动探测
            collection_attr, file_collection = _detect_collection_attr(app)   #尝试Presentations、Documents
            if file_collection is None:   #两种集合都不存在
                log_print('No supported document collection found for ' + app_progid + ' (tried Presentations, Documents), skipped')
                return   #跳过本次，等待下一轮
        else:
            try:
                file_collection = getattr(app, collection_attr)   #获取应用中所有打开的文档集合
            except AttributeError:   #手动填写的集合属性在该应用上不存在
                log_print('Collection "' + str(collection_attr) + '" not found on ' + app_progid + ', check custom_collection_attr in the configuration file')
                return   #跳过本次，等待下一轮

        any_backup_performed = False   #标记本轮是否有任何备份操作
        
        for target_file in file_collection:   #遍历所有打开的文档
            target_file_path = target_file.FullName   #获取文件的完整路径
            target_file_name = os.path.basename(target_file_path)   #提取文件名
            backup_file_path = os.path.join(save_folder, target_file_name)   #生成备份文件路径

            if os.path.exists(backup_file_path):   #检查备份文件是否已存在
                if SaveAs_method_activated[target_file_name] == True:   #如果SaveAs方法已被激活
                    if os.path.exists(target_file_path):   #源文件重新可读（U盘插回、共享恢复）
                        SaveAs_method_activated[target_file_name] = False   #解除标记，恢复常规MD5比对
                        log_print(target_file_name + ' is accessible again, SaveAs method flag cleared')   #记录标记复位
                    else:   #源文件仍不可读，继续用SaveAs备份
                        log_print(target_file_name + ' has already existed in ' + save_folder + ', skipped backup (SaveAs method activated)')   #打印跳过信息
                        continue   #跳过此次备份
                
                original_md5 = calculate_md5(target_file_path)   #计算源文件的MD5值
                backup_md5 = calculate_md5(backup_file_path)   #计算备份文件的MD5值
                
                if original_md5 and backup_md5 and original_md5 == backup_md5:   #两个MD5都成功计算且相同
                    if not Existed_in_this_session[target_file_name]:   #本次会话中首次出现该文件
                        Existed_in_this_session[target_file_name] = True   #标记为已出现过
                        current_time = time.time()   #获取当前时间
                        os.utime(backup_file_path, (os.path.getatime(backup_file_path), current_time))   #更新修改时间为当前时间
                        log_print(target_file_name + ' first appeared in this session, updated modification time')   #打印时间更新日志
                    
                    if config.get('upload_to_openlist_enable'):   #检查是否启用了OpenList上传
                        log_print(target_file_name + ' has already existed in ' + save_folder + ', checking OpenList')   #打印检查OpenList信息
                        if not check_file_exists_on_openlist(target_file_name):   #检查文件是否存在于远端
                            if add_to_upload_queue(target_file_name, backup_file_path):   #原子性添加到上传队列
                                log_print(target_file_name + ' not found on OpenList, adding to upload queue')   #打印添加上传队列日志
                            else:   #文件已在队列中
                                log_print(target_file_name + ' already in upload queue, skipped')   #打印重复入队日志
                        else:   #文件已在远端
                            log_print(target_file_name + ' already exists on OpenList, skipped upload')   #打印跳过上传日志
                    else:   #未启用OpenList上传
                        log_print(target_file_name + ' has already existed in ' + save_folder + ', skipped backup (MD5 match)')   #打印MD5相同跳过信息
                    continue   #跳过此次备份
                elif original_md5 is None:   #源文件MD5计算失败（可能文件找不到）
                    log_print(target_file_name + ' source file not found, skipping this backup')   #打印跳过信息
                    continue   #跳过此次备份
                else:   #MD5值不同，文件已修改
                    log_print(target_file_name + ' has changed, backup will begin soon (MD5 mismatch)')   #打印文件变更信息
            
            Existed_in_this_session[target_file_name] = True   #标记该文件在本次会话中出现过
            log_print('Start to backup ' + target_file_name + ' to ' + save_folder)   #打印备份开始信息
            remove_readonly(backup_file_path)   #如果目标文件存在，先移除只读属性
            copy_start_time = datetime.datetime.now()   #记录复制操作开始时间
            partial_backup_path = backup_file_path + '.part'   #先写临时文件，复制成功后再替换终态文件
            try:
                shutil.copy2(target_file_path, partial_backup_path)   #复制到.part，避免中断时留下半截备份
                os.replace(partial_backup_path, backup_file_path)   #原子替换：旧备份要么完整保留，要么被完整覆盖
            except Exception:   #复制或替换失败（设备断开、磁盘满、目标被占用）
                try:
                    if os.path.exists(partial_backup_path):   #清理未完成的临时文件
                        os.remove(partial_backup_path)
                except Exception:   #清理失败不影响异常继续向上传递
                    pass
                raise   #交给外层异常处理，保留原有分支（FileNotFoundError走SaveAs）
            copy_end_time = datetime.datetime.now()   #记录复制操作结束时间
            copy_used_time = copy_end_time - copy_start_time   #计算复制所用时间

            current_time = time.time()   #获取当前时间
            os.utime(backup_file_path, (os.path.getatime(backup_file_path), current_time))   #设置修改时间为备份发生的时间

            any_backup_performed = True   #标记本轮有备份操作
            log_print('Successfully backuped ' + target_file_name + ' to ' + save_folder + ' in ' + str(copy_used_time) + ' s')   #打印备份成功信息

            if config.get('upload_to_openlist_enable'):   #检查是否启用了OpenList上传
                # 走到这里说明是首次备份或源文件已变化：远端同名文件必须被覆盖，标记为强制上传
                if add_to_upload_queue(target_file_name, backup_file_path, force=True):   #原子性添加到上传队列
                    log_print(target_file_name + ' queued for upload (new or changed)')   #打印添加上传队列日志
                else:   #文件已在队列中
                    log_print(target_file_name + ' already in upload queue, skipped')   #打印重复入队日志
        upload_to_openlist()   #启动上传线程

        if not any_backup_performed and len(file_collection) == 0:   #没有可备份文件
            log_print('No ' + file_type_label + ' available now (Normal request)')   #打印无文件信息

    except FileNotFoundError:   #捕获移动存储介质移除导致的文件未找到异常，使用SaveAs方法备份
        if file_collection is None:   #异常发生在读取文档集合之前（例如备份盘不存在）
            log_print('Backup folder or application became unavailable before reading documents, skipped')   #记录跳过原因
            return   #没有可遍历的文档集合，直接结束本轮
        if not os.path.exists(save_folder):   #检查备份目录是否存在
            os.makedirs(save_folder)   #若不存在则创建备份目录
            log_print('Target backup folder not found, created: ' + save_folder + ' successfully')   #打印创建成功信息

        for idx in range(1, file_collection.Count + 1):   #遍历文档集合（使用索引方式）
            target_file = file_collection.Item(idx)   #获取当前文档对象
            target_file_path = target_file.FullName   #获取文件完整路径
            target_file_name = os.path.basename(target_file_path)   #提取文件名
            backup_file_path = os.path.join(save_folder, target_file_name)   #生成备份路径
            log_print('Start to backup ' + target_file_name + ' to ' + save_folder + ' using SaveAs method')   #打印SaveAs备份开始信息
            remove_readonly(backup_file_path)   #移除目标文件只读属性
            save_start_time = datetime.datetime.now()   #记录保存操作开始时间
            target_file.SaveAs(backup_file_path)   #使用SaveAs方法保存文档到指定路径
            save_end_time = datetime.datetime.now()   #记录保存操作结束时间
            save_used_time = save_end_time - save_start_time   #计算保存所用时间
            SaveAs_method_activated[target_file_name] = True   #标记该文件已激活SaveAs方法
            log_print('Detected access control, activated SaveAs method, successfully backuped ' + target_file_name + ' to ' + save_folder + ' in ' + str(save_used_time) + ' s')   #打印SaveAs备份成功信息

            if config.get('upload_to_openlist_enable'):   #检查是否启用了OpenList上传
                if add_to_upload_queue(target_file_name, backup_file_path, force=True):   #SaveAs快照同样需要覆盖远端同名文件
                    log_print(target_file_name + ' queued for upload (SaveAs snapshot)', source='openlist')   #打印入队日志
        if config.get('upload_to_openlist_enable'):   #检查是否启用了OpenList上传
            upload_to_openlist()   #循环结束后统一启动一次上传线程
    except Exception as e:   #捕获其他所有异常
        if type(e).__name__ == 'com_error':   #如果是COM错误（无打开的应用实例）
            log_print('No ' + file_type_label + ' available now (' + app_progid.split('.')[0] + ' application not detected)')   #打印应用未检测到信息
        else:   #其他类型的错误
            log_print('Exception: ' + type(e).__name__ + ', request continue')   #打印异常信息并继续


@timeout(seconds=600, config_key='backup_timeout')  #添加10分钟超时机制
def save_open_ppt_files(ppt_save_folder):   #定义ppt保存函数，参数ppt_save_folder是备份文件的存储路径
    _backup_open_files(
        save_folder=ppt_save_folder,   #备份保存路径
        app_progid='PowerPoint.Application',   #PowerPoint应用程序ID
        use_get_object=False,   #使用Dispatch方式获取COM对象
        collection_attr='Presentations',   #演示文稿集合属性名
        file_type_label='ppt'   #文件类型标签
    )



@timeout(seconds=600, config_key='backup_timeout')   #添加10分钟超时机制
def save_open_word_files(word_save_folder):   #定义word保存函数，参数word_save_folder是备份文件的存储路径
    _backup_open_files(
        save_folder=word_save_folder,   #备份保存路径
        app_progid='Word.Application',   #Word应用程序ID
        use_get_object=False,   #使用Dispatch方式获取COM对象
        collection_attr='Documents',   #文档集合属性名
        file_type_label='doc'   #文件类型标签
    )



@timeout(seconds=600, config_key='backup_timeout')  #添加10分钟超时机制
def save_open_WPS_files(ppt_save_folder):   #定义WPS保存函数，参数ppt_save_folder是备份文件的存储路径
    _backup_open_files(
        save_folder=ppt_save_folder,   #备份保存路径
        app_progid='KWPP.Application',   #WPS演示应用程序ID
        use_get_object=True,   #使用GetObject方式获取COM对象
        collection_attr='Presentations',   #演示文稿集合属性名
        file_type_label='WPS ppt'   #文件类型标签
    )



@timeout(seconds=600, config_key='backup_timeout')  #与其他备份入口一致的超时保护
def save_open_custom_files():   #备份自定义ProgID应用中打开的文档
    progid = str(config.get('custom_progid') or '').strip()   #读取ProgID并去除首尾空白
    save_folder = str(config.get('custom_backup_path') or '').strip()   #读取自定义备份目录
    if not progid or not save_folder:   #两者缺一不可
        log_print('Custom ProgID or backup path is empty, skipped')   #记录跳过原因
        return   #直接返回

    access_mode = str(config.get('custom_com_access_mode') or 'auto').strip().lower()   #读取获取方式
    if access_mode == 'getobject':   #仅连接已运行的实例
        use_get_object = True
    elif access_mode == 'dispatch':   #由COM启动应用或连接现有实例
        use_get_object = False
    else:   #auto或无法识别的值
        if access_mode not in ('', 'auto'):   #拼写错误时提示并回退
            log_print('Unknown custom_com_access_mode "' + access_mode + '", falling back to auto')
        use_get_object = None   #自动：先GetObject，失败再Dispatch

    collection_name = str(config.get('custom_collection_attr') or 'auto').strip()   #读取集合属性名
    collection_attr = None if collection_name.lower() in ('', 'auto') else collection_name   #auto或留空表示自动探测

    _backup_open_files(
        save_folder=save_folder,   #备份保存路径
        app_progid=progid,   #用户自定义的ProgID
        use_get_object=use_get_object,   #获取方式
        collection_attr=collection_attr,   #集合属性，None表示自动探测
        file_type_label='custom application (' + progid + ')'   #文件类型标签
    )



def _persist_accurate_backup_disabled(reason=''):   #把精确备份开关永久置为False：运行期唯一的写盘例外
    global _accurate_backup_disabled_persisted   #声明全局标志
    config['accurate_backup_enable'] = False   #内存中立即生效，本轮结束后不再发起新的备份
    if _accurate_backup_disabled_persisted:   #本次会话已经写过盘
        return   #直接返回
    _accurate_backup_disabled_persisted = True   #标记为已写盘，失败时再复位
    base = None   #磁盘配置基底
    try:
        with open(CONFIG_PATH, 'r', encoding='utf-8-sig') as f:   #以磁盘现值为基底，保留运行期被ConfigEditor改过的其它设置
            disk_config = json.load(f)   #读取磁盘配置
        if isinstance(disk_config, dict):   #顶层必须是对象
            base = disk_config   #采用磁盘内容
    except Exception:   #文件被删、被独占占用或已损坏
        base = None   #退回启动快照
    if base is None:   #读不出磁盘配置
        base = dict(_config_snapshot)   #使用启动时的快照，避免把上传临时禁用等运行期改动写进文件
        log_print('Configuration file is unreadable, falling back to the startup snapshot to persist the change')
    base['accurate_backup_enable'] = False   #只改这一个键，其余键保持原样
    try:
        _write_config_atomic(base)   #原子写回，断电不会留下半截JSON
        _config_snapshot['accurate_backup_enable'] = False   #同步快照，后续兜底写盘不会又写回True
        log_print('Accurate backup disabled permanently in ' + CONFIG_PATH + (' (' + reason + ')' if reason else ''))
    except Exception as e:   #写盘失败（只读目录、磁盘满、文件被占用）
        _accurate_backup_disabled_persisted = False   #复位标志，允许下次再尝试
        log_print('Failed to write accurate_backup_enable=false to ' + CONFIG_PATH + ': ' + str(e) + ', disabled for this session only')

def _is_same_or_subpath(child_path, parent_path):   #判断child是否等于parent或位于parent内部
    try:
        child = os.path.normcase(os.path.realpath(child_path))   #解析相对路径、..和符号链接
        parent = os.path.normcase(os.path.realpath(parent_path))   #Windows下统一大小写
        return os.path.commonpath([child, parent]) == parent   #共同前缀等于parent说明存在包含关系
    except (ValueError, OSError):   #不同盘符、无效路径等无法比较
        return False

def accurate_backup():   #定义精确备份函数
    global accurate_backup_running   #声明全局变量
    accurate_backup_running = True   #标记精确备份正在运行
    try:
        source_path = config.get('accurate_backup_source_path')   #获取源文件夹路径
        target_path = config.get('accurate_backup_target_path')   #获取目标文件夹路径
        if not source_path or not target_path:   #检查路径是否为空
            log_print('Accurate backup source or target path is empty, skipped')   #记录路径为空
            return   #返回
        if _is_same_or_subpath(target_path, source_path):   #目标等于源或位于源内部
            log_print('Accurate backup refused: target folder is the same as or inside the source folder, disable for this session')   #提示路径配置错误
            config['accurate_backup_enable'] = False   #仅当前会话禁用，改好配置后重启即可
            return   #直接返回，避免copytree把正在写入的目标再次当作源复制
        if os.path.exists(source_path):   #检查源文件夹是否存在
            log_print('Start accurate backup from ' + source_path + ' to ' + target_path)   #打印精确备份开始信息
            copy_start_time=datetime.datetime.now()   #记录复制操作开始时间
            shutil.copytree(source_path, target_path, dirs_exist_ok=True)  # 复制源文件夹及其内容到目标文件夹
            copy_end_time=datetime.datetime.now()   #记录复制操作结束时间
            copy_used_time=copy_end_time-copy_start_time  #计算复制所用时间
            log_print(f'Accurate backup completed successfully from {source_path} to {target_path} in {copy_used_time} s')  # 打印精确备份完成信息
            
            _persist_accurate_backup_disabled('one-shot backup finished, target folder is no longer empty')   #永久关闭，避免对同一目录重复覆盖
        else:   #源文件夹不存在
            log_print('Source path for accurate backup does not exist: ' + source_path + ', wait for the next request')  # 打印源文件夹不存在信息，等待下次请求
    except Exception as e:   #捕获异常
        log_print('Accurate backup failed: ' + str(e))  # 打印精确备份失败信息
        _persist_accurate_backup_disabled('previous run may have left partial data in the target folder')   #目标可能已被写入半截，同样永久关闭
    finally:   #无论成功或失败都执行
        accurate_backup_running = False   #标记精确备份已结束
    


def toggle_console():   #切换控制台窗口的显示/隐藏状态
    global console_visible   #声明全局变量console_visible，以便在函数内修改其值
    console_window = ctypes.windll.kernel32.GetConsoleWindow()   #获取控制台窗口句柄
    if console_visible:   #隐藏控制台窗口
        ctypes.windll.user32.ShowWindow(console_window, 0)   #隐藏控制台窗口（SW_HIDE）
        console_visible = False   #标记控制台已隐藏
    else:   #显示控制台窗口
        ctypes.windll.user32.ShowWindow(console_window, 1)  # SW_SHOWNORMAL，显示控制台窗口
        console_visible = True   #标记控制台已显示

def stop_tray_icon(wait_timeout=3.0):   #同步移除托盘图标并等待图标线程退出，避免通知区域留下“幽灵图标”
    if icon is None:   #托盘图标对象尚未创建（例如程序初始化早期）
        return   #无需处理
    try:
        if icon.visible:   #图标当前显示在通知区域
            icon.visible = False   #直接调用Shell_NotifyIcon(NIM_DELETE)同步删除图标，不依赖消息循环
    except Exception as e:   #删除失败不影响后续退出流程
        log_print('Failed to hide tray icon: ' + str(e))   #记录错误
    try:
        icon.stop()   #向图标窗口投递WM_STOP，请求消息循环退出（图标线程的finally中会再次删除图标）
    except Exception as e:   #停止失败不影响后续退出流程
        log_print('Failed to stop tray icon loop: ' + str(e))   #记录错误
    if icon_task is not None and icon_task.is_alive() and icon_task is not threading.current_thread():   #图标线程仍在运行且不是当前线程
        icon_task.join(wait_timeout)   #等待图标线程处理完WM_STOP并完成窗口销毁
        if icon_task.is_alive():   #等待超时
            log_print('Tray icon thread did not exit within ' + str(wait_timeout) + ' s')   #记录警告
            try:
                if icon.visible:   #等待期间图标可能刚被显示出来（启动瞬间退出时会出现）
                    icon.visible = False   #再同步删除一次，确保不留残影
            except Exception:   #忽略兜底删除异常
                pass

def _finalize_process_exit(exit_code):   #关闭日志并结束进程
    try:
        config['save_log'] = False   #先禁用后续日志写入，避免其他线程向已关闭的文件写入
        if 'log_file' in globals():   #日志文件已打开
            log_file.flush()   #刷新缓冲区
            log_file.close()   #关闭日志文件
    except Exception:   #忽略清理过程中的异常
        pass
    os._exit(exit_code)   #强制结束进程（此时托盘图标已删除）

def _exit_after_tray_stopped(exit_code):   #等待图标线程退出后再结束进程（用于托盘菜单回调场景）
    try:
        if icon_task is not None and icon_task.is_alive():   #图标线程仍在运行
            icon_task.join(3.0)   #等待其处理WM_STOP并完成NIM_DELETE
    except Exception:   #忽略等待异常
        pass
    _finalize_process_exit(exit_code)   #结束进程

def request_shutdown(exit_code=0):   #请求退出程序（幂等，可从任意线程调用）
    global shutdown_started   #声明全局变量shutdown_started，以便在函数内修改其值
    with shutdown_lock:   #加锁，保证退出流程只执行一次
        if shutdown_started:   #退出流程已开始
            return   #直接返回
        shutdown_started = True   #标记退出流程已开始
    log_print('Shutdown requested, removing tray icon')   #记录退出请求
    stop_tray_icon()   #先移除托盘图标，确保进程退出后通知区域立即刷新
    if icon_task is not None and icon_task is threading.current_thread():   #当前就在图标线程中（右键菜单回调运行在图标线程）
        threading.Thread(target=_exit_after_tray_stopped, args=(exit_code,), daemon=True).start()   #交给后台线程等待图标线程退出，不能join自己
        return   #此处不能直接os._exit，否则WM_STOP来不及处理，图标会残留
    _finalize_process_exit(exit_code)   #其他线程直接走正常退出流程

def exit_program(icon=None):   #退出程序（托盘菜单回调）
    request_shutdown(0)   #执行统一退出流程，确保托盘图标被正确移除
'''
def on_clicked(icon):   #左键单击事件处理（无法生效）
    global behavior   #声明全局变量behavior，以便在函数内修改其值
    if behavior == 'open_console':   #切换控制台窗口显示/隐藏状态
        toggle_console()
    elif behavior == 'exit_program':   #退出程序
        exit_program(icon)
'''

# Base64编码的图标数据
ICON_BASE64 = '''
AAABAAEAgIAAAAEAIAAoCAEAFgAAACgAAACAAAAAAAEAAAEAIAAAAAAAAAABAMMOAADDDgAAAAAAAAAAAAD///////////////////////////////////////////////////////////////////////////////////////////////////////////7+/v/9/f7/+/z9//j6+//1+Pn/8/b3//D19v/v9PX/7vP1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/7/T1//D19v/z9vf/9fj5//j6+//7/P3//f3+//7+/v///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////v////3+/v/7/Pz/9/n6//P2+P/w9Pb/7/T1/+/z9f/u8/X/7vP0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP0/+7z9f/v8/X/7/T1//D09v/z9vj/9/n6//v8/P/9/v7//v///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////v////39/v/5+/v/9Pf4//D09v/u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/8PT2//T3+P/5+/v//f3+//7///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////3+/v/5+/v/8/b4/+/09f/u8/T/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP0/+/09f/z9vj/+fv7//39/v////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////7+/v/7/Pz/9fj5//D09v/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7y9P/v9PX/9Pf4//r8/P/+/v7////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////9/v7/+Pr6//H19//u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/8fX3//j6+v/9/v7//////////////////////////////////////////////////////////////////////////////////////////////////////////////////P39//b4+f/v9PX/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/T1//b4+f/8/f3///////////////////////////////////////////////////////////////////////////////////////////////////////v8/P/09/j/7/P1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/P1//T3+P/7/Pz////////////////////////////////////////////////////////////////////////////////////////////7/Pz/8/b3/+7z9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP1//P29//7/Pz/////////////////////////////////////////////////////////////////////////////////+/z8//P29//u8/T/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP0//P29//7/Pz///////////////////////////////////////////////////////////////////////z9/f/09/j/7vP1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP1//T3+P/8/f3////////////////////////////////////////////////////////////9/v7/9fj5/+7z9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/P1//b4+f/9/v7//////////////////////////////////////////////////v7+//j6+v/v9PX/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vL0/+7y9P/v8vT/7/L0/+/y9P/w8/T/8PP0//Dz9P/w8/T/8PP0//Dz9P/w8/T/8PP0//Dz9P/v8/T/7/L0/+/y9P/v8vT/7vL0/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/T1//j6+v/+/v7////////////////////////////////////////////6/Pz/8fX3/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vL0/+/y9P/v8vT/7/L0/+ry9P/l8PT/4e/1/97v9f/a7vX/1+31/9Xt9v/U7fb/0+32/9Ls9v/R7Pb/0uz2/9Ps9v/U7fb/1e32/9ft9f/a7vX/3e71/+Dv9f/l8PX/6vH0/+7y9P/v8/T/7/L0/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/8fX3//v8/P///////////////////////////////////////f3+//T3+f/u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/L0/+7y9P/o8fT/4PD1/9ju9f/O7Pb/vOj3/6fk+P+X4fn/i976/37b+/9y2fz/a9f8/2jW/f9j1f3/YNT9/1zU/f9f1P3/YtT9/2bV/f9p1vz/cdj8/3za+/+G3Pv/k976/6Ti+P+45/f/yuv2/9bt9f/e7/X/5vD0/+3y9P/v8vT/7vL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/9fj5//3+/v////////////////////////////7////4+/v/7/T2/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8vT/7vL0/+rx9P/f7/X/0Oz2/7Xn+P+U4fr/dtv8/2HX/f9W1P7/UdP+/0zS/v9J0f7/RdD//0LP//8/z///Ps7//z3O//88zf//O83//zvN//87zf//PMz//z3M//8/zf//Qc3//0TN/v9Hzv7/S8/+/1DP/v9Y0f3/bdX8/4rc+v+q4/j/yer2/9zu9f/o8fT/7vL0/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/w9Pb/+fv7//7//////////////////////////P3+//P2+P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vL0/+ry9P/b7/X/v+n3/5Lh+v9q2fz/V9b+/03U/v9F0v//P9D//z7Q//8+0P//PtD//z7Q//8+z///Ps///z7P//8+zv//Ps7//z3O//89zv//Pc3//zzN//88zf//O8z//zvM//86zP//Osz//znL//84y///N8r//zfK//88y///Q8z+/0zO/v9d0vz/g9r6/7Hk+P/V7fX/6PH0/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/z9vj//f3+//////////////////7////5+/v/7/T1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vL0/+3y9P/h8PX/wOr3/4ng+v9f2P3/TdT+/0PS//9A0v//QNH//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//8/z///P8///z7P//8+zv//Ps7//z3O//89zv//Pc3//zzN//88zf//PMz//zvM//87zP//O8z//zrL//86y///Osv//znK//84yv//N8r//zjK//9Ay/7/UM7+/3fX+/+y5ff/3O71/+3y9P/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+/09f/5+/v//v///////////////f7+//T3+P/u8/T/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/s8vT/1+71/6Dk+f9m2v3/TNX+/0LT//9C0v//QtL//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//8/z///P8///z7P//8+zv//Ps7//z3O//89zv//Pc3//zzN//88zf//PMz//zvM//87zP//O8z//zrL//86y///Osv//znK//85yv//Ocr//zfJ//83yf//Pcr//1XQ/f+Q3fr/0ev2/+zy9P/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP0//T3+P/9/v7////////////7/Pz/8PT2/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7PL0/9Ht9v+N4fr/WNf+/0TU//9D1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//8/z///P8///z7P//8+zv//Ps7//z3O//89zv//Pc3//zzN//88zf//PMz//zvM//87zP//O8z//zrL//86y///Ocv//znK//85yv//Ocr//zjK//83yf//N8n//0jN/v+A2fv/z+v2/+zy9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/8PT2//v8/P///////v7+//f5+v/u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/W7vX/jeH6/1PX/v9E1P//RNT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//8/z///P8///z7P//8+zv//Ps7//z3O//89zv//Pc3//zzN//88zf//PMz//zvM//87zP//Ocv//zvM//8/zP//Pcv//zjK//84yv//Ocr//zjK//84yf//N8n//0fM/v+J2/r/2e31/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/9/n6//7+/v/9/f7/8/b4/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8vT/4fD1/6Dl+f9Y2P7/RNX//0XV//9F1P//RdT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//8/z///P8///z7P//8+zv//Ps7//z3O//89zv//Pc3//zzN//88zf//O8z//z7M//9O0P7/ZdX9/3XY+/9u1vz/VdH9/0HM//85yv//Ocr//zjJ//84yf//N8n//1LP/f+v5Pj/5/H0/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/z9vj//f3+//v8/f/w9Pb/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+vy9P/F6/f/adz9/0bW//9F1f//RdX//0XV//9F1P//RNT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//8/z///P8///z7P//8+zv//Ps7//z3O//89zv//Pc3//zzN//8/zf//YdT9/6Ti+f/P7Pb/2e71/9Xt9f+75/f/e9n7/0bN/v85yv//Ocr//zjJ//83yf//Psv//33Z+//a7vX/7/L0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0//D09v/7/P3/+Pr7/+/09f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8vT/4fD1/5jk+v9S2P7/Rdb//0bW//9G1f//RdX//0XV//9F1P//RNT//0TU//9E1P//Q9P//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//8/z///P8///z7P//8+zv//Ps7//z3O//89zf//PM3//1bT/f+t5fj/4vD1/+/y9P/w8/T/7/P0/+vy9P/K6vb/dNf7/z/M//84yv//Ocr//zjJ//83yf//WtH9/8zq9v/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/T1//j6+//1+Pn/7/P1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+/y9P/W7vb/dN78/0nX//9G1v//Rtb//0bW//9G1f//RdX//0XV//9F1P//RNT//0TU//9E1P//Q9P//0PT//9D0///QtL//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/P//8/z///P8///z7P//8+zv//Ps7//zzO//9Ez///f9v7/9ju9f/v8vT/7fL0/+3y9P/t8vT/7vL0/+jx9P+u5Pj/Ts/+/zfK//85yv//Ocr//zXJ//9Rz/7/v+j3/+zy9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/v8/X/9fj5//P29//u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vL0/83t9v9j2/3/Rdb//0fW//9H1v//Rtb//0bW//9G1f//RdX//0XV//9F1P//RNT//0TU//9E1P//Q9P//0PT//9D0///QtL//0LS//9C0v//QdH//0HR//9B0f//QdH//0DQ//9A0P//QND//z/P//8/z///P8///z7P//8+zv//PM7//0zR/v+b4fn/4vD1/+7y9P/t8vT/7fL0/+3y9P/t8vT/7/L0/83r9v9Z0v3/OMr//znK//85yv//Nsn//1DP/v+85/f/6/L0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9f/z9vf/8PX2/+7z9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/s8vT/xez2/1/b/f9F1///R9f//0fW//9H1v//Rtb//0bW//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9D0///QtL//0LS//9C0v//QdH//0HR//9B0f//QNH//0DQ//9A0P//QND//z/P//8/z///P8///z7P//88zv//TNH+/53h+f/j8PX/7vL0/+3y9P/t8vT/7fL0/+3y9P/v8/T/zuz2/1nS/f84y///Osv//znK//82yf//Uc/+/73n9//r8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP0//D19v/v9PX/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+zy9P/E7Pb/X9v9/0bX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9D0///QtL//0LS//9C0v//QdH//0HR//9B0f//QNH//0DQ//9A0P//P9D//z/P//8/z///P8///z3P//9G0P7/g9z7/9ru9f/v8vT/7fL0/+3y9P/t8vT/7vL0/+rx9P+z5vj/UND+/zjL//86y///Osv//zfK//9Rz/7/vuj3/+vy9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/T1/+7z9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7PL0/8Xs9v9g3P3/Rtf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9D0///QtL//0LS//9C0v//QdH//0HR//9B0f//QNH//0DQ//9A0P//P9D//z/P//8/z///Ps///z7P//9b1P3/tOb4/+Xw9P/v8vT/7/L0/+/y9P/t8vT/z+z2/3za+/9Czf//Osv//zrL//86y///N8r//1HQ/v++6Pf/6/L0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/s8vT/xez2/2Dc/f9G1///SNf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9D0///QtL//0LS//9C0v//QdH//0HR//9B0f//QNH//0DQ//9A0P//P9D//z/P//8/z///Ps///0LQ//9p1/z/r+X4/9Tt9v/c7/X/2u71/8Tp9/+G3Pv/S8/+/zvM//87zP//O8v//zrL//83yv//UtD+/77o9//r8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+zy9P/F7Pb/YNz9/0fY//9J2P//SNf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9D0///QtL//0LS//9C0v//QdH//0HR//9B0f//QNH//0DQ//9A0P//P9D//z/P//8/z///Ps///0LP//9V0/7/cdj8/4Pc+/972vv/X9T9/0fP/v88zf//O8z//zvM//87zP//O8v//zjK//9S0P7/v+j3/+vy9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7PL0/8Xs9v9g3P3/R9j//0nY//9J2P//SNf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9D0///QtL//0LS//9C0v//QdH//0HR//9B0f//QNH//0DQ//9A0P//P9D//z/P//8/z///Ps///z3P//9Bz///RdD//0PP//89zf//O83//zzN//88zf//O8z//zvM//87zP//OMv//1LQ/v+/6Pf/7PL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/s8vT/xez2/2Hc/f9H2P//Sdj//0nY//9J2P//SNf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9D0///QtL//0LS//9C0v//QdH//0HR//9B0f//QNH//0DQ//9A0P//P9D//z/P//8/z///Ps///z3P//89zv//PM7//z3O//89zf//PM3//zzN//88zP//O8z//zvM//84y///U9H+/7/o9//s8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+zy9P/F7Pb/Yd39/0jZ//9K2f//Sdj//0nY//9J2P//SNf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9D0///QtL//0LS//9C0v//QdH//0HR//9B0f//QNH//0DQ//9A0P//P9D//z/P//8/z///Ps///z7O//8+zv//Pc7//z3O//89zf//PM3//zzN//88zP//O8z//zjL//9T0f7/v+j3/+zy9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7PL0/8Xt9v9h3f3/SNn//0rZ//9K2f//Sdj//0nY//9J2P//SNf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9B0///QdL//0DS//9A0f//QNH//z/R//8/0f//P9D//z7Q//8+0P//Ps///z3P//89z///Pc7//zzO//88zv//PM7//zvN//87zf//O83//zrM//86zP//N8v//1LR/v/A6Pf/7PL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/s8vT/xe32/2Hd/f9I2f//Stn//0rZ//9J2f//Sdj//0nY//9J2P//SNf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XU//9F1P//RNT//0TU//9E0///RtP//07V/v9Q1f7/T9T+/0/U/v9P1P7/T9T+/07U/v9O0/7/TtP+/03T/v9N0/7/TdL+/0zS/v9M0v7/TNL+/0zR/v9L0f7/S9H+/0vR/v9K0P7/StD+/0rQ/v9Hz/7/X9T9/8Tp9v/s8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+zy9P/F7fb/Yt79/0jZ//9K2f//Stn//0rZ//9J2f//Sdj//0nY//9I2P//SNf//0jX//9I1///R9b//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XU//9F1P//RNT//0TU//9Y1/3/j+D6/53j+f+b4/n/m+P5/5vj+f+b4/n/muP5/5rj+f+a4vn/muL5/5ri+f+a4vn/meL5/5ni+f+Z4vn/meH5/5nh+f+Z4fn/mOH5/5jh+f+Y4fn/mOH5/5fg+f+k4vj/2O71/+zy9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8/X/7vP2/+709v/u9Pf/7vT3/+709//u9Pf/7vT3/+709//u9Pf/7vT2/+7z9v/t8vT/7PL0/8Xt9v9i3v3/Sdr//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I2P//SNf//0jX//9H1///R9b//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XU//9F1P//RNT//2ja/f/L7Pb/5PD1/+Lw9f/i8PX/4vD1/+Lw9f/i8PX/4vD1/+Lw9f/i8PX/4vD1/+Lw9f/i8PX/4vD1/+Lw9f/i8PX/4vD1/+Lw9f/i8PX/4vD1/+Lw9f/i8PX/4fD1/+Pw9f/q8fT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9f/u8/b/7fL0/+nr6//m5uL/5OLe/+Pi3P/j4tz/4+Lc/+Pi3P/j4dz/4+Hc/+Ph3P/j4t3/5+jm/+zw8v/s8vT/xu32/2Le/f9J2v//S9r//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I2P//SNf//0jX//9H1///R9b//0fW//9G1v//Rtb//0bV//9G1f//RdX//0XU//9F1P//atv9/9Xu9v/w8/T/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+zy9P/s8vT/7PL0/+zy9P/s8vT/7PL0/+zy9P/s8vT/7PL0/+zy9P/s8vT/7fL0/+/y9P/v8/T/7vL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8/X/7PDx/+bm4v/c1cv/zbyl/8Cmhf+4mXT/tpZv/7WWb/+1lm//tZZv/7WVb/+1lW//tJRu/7eZdf/LuqX/6Onn/+3z9f/G7fb/Yt79/0na//9L2v//S9r//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I2P//SNf//0jX//9H1///R9b//0fW//9G1v//Rtb//0bV//9F1f//RdX//0XU//9h2f3/sOf4/8Tr9v/C6vb/wur2/8Lq9v/C6vb/wur2/8Lq9v/C6vb/wur2/8Lq9v/C6vb/wur2/8Lq9v/B6vb/wer2/8Hq9v/B6vb/wer2/8Hp9v/B6fb/wOn2/8Dp9v/A6fb/wOn2/8Dp9v/A6fb/wOn2/8Do9v/A6Pb/wOj2/8Do9v/A6Pb/wOj3/8Do9//G6fb/z+v2/9ft9f/h7/X/6/L0/+7y9P/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+jq6P/Z0cP/waeH/6+JW/+nfEn/pHZA/6FzPP+gcjv/oHE7/6BxO/+fcTv/n3E7/55xOv+ecDn/onZC/76lhf/m5eL/7fP2/8bt9v9i3v3/Str//0za//9L2v//S9r//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I2P//SNf//0jX//9H1///R9b//0fW//9G1v//Rtb//0bV//9F1f//RdX//0rV//9Y2P7/W9j9/1vY/f9b2P3/Wtf9/1rX/f9a1/3/Wtb9/1nW/f9Z1v3/Wdb9/1nW/f9Y1f3/WNX9/1jV/f9X1f3/V9X9/1fU/f9X1P3/VtT9/1bT/f9W0/3/VdP9/1XT/f9V0v3/VNL9/1TS/f9U0f3/VNH9/1PR/f9T0f3/U9D9/1PQ/f9S0P3/UtD+/1PQ/f9b0v3/ctb7/5be+f++6Pf/2u71/+rx9P/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/l5eH/zryk/7KNX/+ld0H/oXA2/59vNf+gbzb/n3A2/59vNv+fbzb/n282/55vNv+ebzb/nW42/5xtNf+gdD//vaOD/+bl4v/t8/b/xu32/2Pe/f9K2///TNv//0za//9L2v//S9r//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I2P//SNf//0jX//9H1///R9b//0fW//9G1v//Rtb//0bV//9F1f//RNX//0PU//9C1P//QtT//0HT//9B0///QNP//0DS//9A0v//QNL//z/R//8/0f//P9H//z7R//8+0P//PtD//z3P//89z///Pc///zzP//88zv//PM7//zvO//87zf//O83//zrN//86zP//Osz//znM//85zP//Ocv//zjL//84y///OMr//zfK//83yv//Nsr//zjK//89y///Rsz+/1fQ/f+D2vr/vuj3/+Lw9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/5OPf/8m0mf+tg1L/onE3/6FwNv+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/n283/55vN/+ebzf/nW42/6F0QP++o4T/5uXi/+3z9v/G7fb/Y9/9/0rb//9M2///TNv//0za//9L2v//S9r//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I2P//SNf//0jX//9H1///R9b//0fW//9G1v//Rtb//0bV//9F1f//RdX//0XU//9E1P//RNT//0TU//9D0///Q9P//0PT//9C0v//QtL//0LS//9C0v//QdH//0HR//9B0f//QND//0DQ//9A0P//P8///z/P//8/z///Ps///z7O//8+zv//Pc7//z3N//89zf//PM3//zzN//88zP//O8z//zvM//87y///Osv//zrL//86y///Ocr//zjK//83yf//N8n//0HL//9e0f3/oOH5/9nt9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+bm4//KtZr/rIJP/6NxN/+icTb/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/n283/55vN/+dbjb/oXVA/76jhP/m5eL/7fP2/8bt9v9j3/3/S9v//03b//9M2///TNv//0za//9L2v//S9r//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I2P//SNf//0jX//9H1///R9b//0fW//9G1v//Rtb//0bV//9F1f//RdX//0XU//9E1P//RNT//0TU//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9B0f//QND//0DQ//9A0P//P8///z/P//8/z///Ps///z7O//8+zv//Pc7//z3N//89zf//PM3//zzN//88zP//O8z//zvM//87y///Osv//zrL//86y///Ocr//znK//85yv//N8n//zjJ//9Qzv7/kN36/9bt9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3z9f/q7ez/0sSv/6+HVf+jcjf/o3I2/6NyN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/n283/55uNv+idUD/vqSE/+bl4v/t8/b/xu32/2Tf/f9L3P//Tdz//03b//9M2///TNv//0za//9L2v//S9r//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I2P//SNf//0jX//9H1///R9b//0fW//9G1v//Rtb//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0f//QND//0DQ//9A0P//P8///z/P//8/z///Ps///z7O//8+zv//Pc7//z3N//89zf//PM3//zzN//88zP//O8z//zvM//87y///Osv//zrL//86y///Ocr//znK//85yv//OMn//zfJ//9Nzv7/k976/9ru9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fLz/9/az/+4lmv/pXQ6/6NxNv+jcjf/o3I3/6NyN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm42/6J1QP++pIT/5uXi/+3z9v/G7fb/ZN/9/0vc//9N3P//Tdz//03b//9M2///TNv//0za//9L2v//S9r//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I2P//SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0f//QND//0DQ//8/0P//P8///z/P//8/z///Ps///z7O//8+zv//Pc7//z3N//89zf//PM3//zzN//88zP//O8z//zvM//87y///Osv//zrL//86y///Ocr//znK//85yv//OMn//zfJ//9Rz/7/pOH5/+Pw9f/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9v/n6OX/yLGU/6p9Rf+kcjb/pHI3/6RyN/+jcjf/o3I3/6NyN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbjb/o3VA/7+khP/m5eL/7fP2/8bt9v9k4P3/TNz//07c//9N3P//Tdz//03b//9M2///TNv//0za//9L2v//S9r//0va//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I1///SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0f//QND//0DQ//8/0P//P8///z/P//8+z///Ps///z7O//8+zv//Pc7//z3N//89zf//PM3//zzN//88zP//O8z//zvM//87y///Osv//zrL//86y///Ocr//znK//85yv//OMn//znJ//9j0vz/wej3/+vx9P/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fHz/93Wy/+0jV7/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NyN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59vNv+jdUD/v6SE/+bl4v/t8/b/x+32/2Xg/f9M3P//Ttz//07c//9N3P//Tdz//03b//9M2///TNv//0za//9L2v//S9r//0vZ//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I1///SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0f//QND//0DQ//8/0P//P8///z/P//8+z///Ps///z7O//89zv//Pc7//z3N//89zf//PM3//zzN//88zP//O8z//zvM//87y///Osv//zrL//86y///Ocr//znK//85yv//N8n//0PL/v+H2/r/2+71/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9v/o6uj/y7aa/6t9Rv+lcjX/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NyN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n282/6N2QP+/pIT/5uXi/+3z9v/H7fb/ZeD9/0zd//9O3f//Ttz//07c//9N3P//Tdv//03b//9M2///TNv//0za//9L2v//S9r//0vZ//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I1///SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0f//QND//0DQ//8/0P//P8///z/P//8+z///Ps///z7O//89zv//Pc7//z3N//88zf//PM3//zzN//88zP//O8z//zvM//87y///Osv//zrL//86y///Ocr//znK//85yv//OMn//1bQ/f+55vf/6vH0/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP2/+Lf2P+6lmr/p3U5/6ZzNv+mczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NyN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gbzb/pHZA/7+lhP/m5eL/7vP2/8nt9v9m4P3/TN3//07d//9O3f//Ttz//07c//9N3P//Tdv//03b//9M2///TNv//0za//9L2v//S9r//0vZ//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I1///SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0f//QND//0DQ//8/0P//P8///z/P//8+z///Ps///z7O//89zv//Pc7//z3N//88zf//PM3//zzN//87zP//O8z//zvM//87y///Osv//zrL//86yv//Ocr//znK//83yf//Qsz+/4jb+v/d7vX/7/L0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9f/s7/D/2My8/7CFUP+mczX/pnQ3/6ZzN/+mczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NyN/+icTf/onE3/6FxN/+hcTf/oXA3/6BvNv+kdkD/v6SD/+bl4v/v9Pb/z+/2/2jh/f9N3f//T93//07d//9O3f//Ttz//03c//9N3P//Tdv//03b//9M2///TNv//0za//9L2v//S9r//0vZ//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I1///SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0f//QND//0DQ//8/0P//P8///z/P//8+z///Ps///z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//O8z//zvM//86y///Osv//zrL//86yv//Ocr//znK//85yv//X9L8/8rq9v/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP2/+jp5//Ks5b/rH1E/6ZzNf+ndDf/pnQ3/6ZzN/+mczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/onE3/6FxN/+hcTf/oHA2/6N1P/+9on//5eXh//D09v/V7/b/b+L9/07e//9P3f//T93//07d//9O3f//Ttz//03c//9N3P//Tdv//0zb//9M2///TNv//0za//9L2v//S9r//0vZ//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I1///SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0f//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//O8z//zvM//86y///Osv//zrL//85yv//Ocr//zfK//9Mzv7/p+L4/+Xw9P/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u9Pb/5ePd/76cc/+pdzz/p3Q2/6d0N/+ndDf/pnQ3/6ZzN/+mczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/onE3/6FxN/+hcDb/o3Q8/7qcd//k497/8PT2/9rv9f+B5Pz/U97//0/e//9P3f//T93//07d//9O3f//Ttz//03c//9N3P//Tdv//0zb//9M2///TNv//0va//9L2v//S9r//0vZ//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I1///SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PT//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//O8z//zvM//86y///Osv//zrL//85yv//OMr//0LM/v+D2/v/3O71/+/y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9v/g29L/tYxb/6h0Nv+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/onE3/6FxN/+icjn/tZNp/+Pg2v/v9Pf/4fD1/5vo+v9a3/7/Tt7//0/e//9P3f//T93//07d//9O3f//Ttz//03c//9N3P//Tdv//0zb//9M2///TNv//0va//9L2v//S9r//0rZ//9K2f//Stn//0rZ//9J2P//Sdj//0nY//9I1///SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdX//0XU//9E1P//RNT//0TT//9D0///Q9P//0PS//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//O8z//zvM//86y///Osv//zrL//85yv//Osr//2fU/P/T7Pb/7/P0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vX/7PDx/9nNvf+xhU//p3M0/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/onE3/6BwNf+uh1f/3tnO/+7z9f/p8vT/vez3/2bh/f9P3v//UN7//0/e//9P3f//T93//07d//9O3f//Ttz//03c//9N3P//Tdv//0zb//9M2///TNv//0va//9L2v//S9r//0rZ//9K2f//Stn//0nZ//9J2P//Sdj//0nY//9I1///SNf//0jX//9H1///R9b//0fW//9G1v//RtX//0bV//9F1f//RdT//0XU//9E1P//RNT//0TT//9D0///Q9P//0PS//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//O8z//zvM//86y///Osv//zrL//83yv//VND9/8Ho9//s8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3z9f/q7Ov/0b6l/6+BSf+odDX/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/oW81/6qATP/TxrP/6+7u/+/z9f/Y7/X/heX8/1Tf//9P3v//UN7//0/e//9P3f//T93//07d//9O3f//Ttz//03c//9N3P//Tdv//0zb//9M2///TNv//0va//9L2v//S9r//0rZ//9K2f//Stn//0nZ//9J2P//Sdj//0jY//9I1///SNf//0jX//9H1v//R9b//0fW//9G1v//RtX//0bV//9F1f//RdT//0XU//9E1P//RNT//0TT//9D0///Q9P//0PS//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//O8z//zvM//86y///Osv//zjK//9Mzv7/qeP4/+bw9P/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP2/+jp5v/Ls5T/rn5E/6l0Nf+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icDb/pnhB/8Kpif/m5uP/7/P2/+jx9P+47Pj/auL9/1Df//9Q3v//UN7//0/e//9P3f//T93//07d//9O3f//Ttz//03c//9N3P//Tdv//0zb//9M2///TNr//0va//9L2v//S9r//0rZ//9K2f//Stn//0nY//9J2P//Sdj//0jY//9I1///SNf//0fX//9H1v//R9b//0fW//9G1v//RtX//0bV//9F1f//RdT//0XU//9E1P//RNT//0TT//9D0///Q9P//0PS//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//O8z//zvM//86y///OMv//0jO/v+X3/n/4e/1/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/b/5+bi/8aphv+tfED/qXU2/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/soxf/97Yz//t8vT/7vL0/9/w9f+f6fr/YuH+/0/f//9Q3v//UN7//0/e//9P3f//T93//07d//9O3P//Ttz//03c//9N3P//Tdv//0zb//9M2///TNr//0va//9L2v//S9r//0rZ//9K2f//Stn//0nY//9J2P//Sdj//0jY//9I1///SNf//0fX//9H1v//R9b//0bW//9G1v//RtX//0bV//9F1f//RdT//0XU//9E1P//RNT//0TT//9D0///Q9P//0PS//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//O8z//zvM//85y///RM3+/4jc+v/d7/X/7/L0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+709v/l5N7/waB3/6x6Pf+qdTb/qnY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JwNf+pfEj/zLmg/+nr6f/u8/X/7fL0/9jw9v+Z6Pr/Y+H+/1De//9P3v//UN7//0/e//9P3f//T93//07d//9O3P//Ttz//03c//9N3P//Tdv//0zb//9M2///TNr//0va//9L2v//S9r//0rZ//9K2f//Stn//0nY//9J2P//Sdj//0jY//9I1///SNf//0fX//9H1v//R9b//0bW//9G1v//RtX//0XV//9F1f//RdT//0XU//9E1P//RNT//0TT//9D0///Q9P//0PS//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//O8z//zrM//9AzP//edj7/9nu9f/v8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vT3/+Ti2/+9mGv/rHg5/6p2N/+qdjf/qnY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3E2/6RzOf+0kWX/3NXJ/+3y8//u8/X/7fL0/9nw9f+l6fn/b+P9/1jf//9P3v//Tt7//0/e//9P3f//T93//07d//9O3P//Ttz//03c//9N3P//Tdv//0zb//9M2///TNr//0va//9L2v//S9r//0rZ//9K2f//Stn//0nY//9J2P//Sdj//0jY//9I1///SNf//0fX//9H1v//R9b//0bW//9G1v//RtX//0XV//9F1f//RdT//0TU//9E1P//RNT//0TT//9D0///Q9P//0PS//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc7//z3N//88zf//PM3//zzM//87zP//Osz//z3M//9t1vz/1u31//Dz9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u9Pf/5OHa/7uUZf+rdzj/q3Y3/6p2N/+qdjf/qnY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3E2/6d5Qv/BpoT/4uDZ/+3z9f/u8vX/7fL0/+Hx9f/C7ff/kub6/23i/f9e4P7/Vd///0/e//9N3f//Td3//0zc//9M3P//TNz//0vc//9L2///S9v//0rb//9K2v//Str//0na//9J2v//Sdn//0jZ//9I2f//SNj//0fY//9H2P//R9j//0bX//9G1///Rtf//0XW//9F1v//Rdb//0TW//9E1f//RNX//0TV//9E1f//RdT//0TU//9E1P//RNT//0PT//9D0///Q9P//0PS//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/0P//P8///z/P//8+z///Ps7//z7O//89zv//Pc3//z3N//88zf//PM3//zzM//87zP//PMz//2fV/P/U7fb/8PP0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+709//k4Nj/upFg/6t2Nv+rdjf/q3Y3/6p2N/+qdjf/qnY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6p+Sv/Gr5H/4+Da/+3y8//u8/X/7vL0/+ry9P/e8PX/ye73/6jp+f+H5fv/ceL9/2bh/f9j4P7/Yd/+/2Df/v9g3/7/YN7+/1/e/v9f3v7/X97+/1/d/v9e3f7/Xt3+/17d/v9d3f7/Xdz+/13c/v9d3P7/XNz+/1zb/v9c2/7/W9v+/1vb/v9b2v7/Wtr+/1ra/v9a2f7/Wdn+/1fZ/v9U2P7/UNf+/0rW//9E1f//Q9T//0TU//9E1P//RNT//0PT//9D0///Q9P//0LS//9C0v//QtL//0LS//9B0f//QdH//0HR//9A0P//QND//0DQ//8/z///P8///z/P//8+z///Ps7//z7O//89zv//Pc3//z3N//88zf//PM3//zzM//87zP//YtT9/9Pt9v/w8/T/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vT3/+Pf1/+5jlv/q3Y1/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qnY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6p+Sv/Cp4f/3djN/+rt7P/u8/X/7vP2/+/z9f/s8vT/5PH1/9zw9f/U7/b/yO32/77s9/+46/j/t+r4/7fq+P+36vj/t+r4/7fq+P+36vj/t+r4/7bp+P+26fj/tun4/7bp+P+26fj/tun4/7bp+P+26fj/ten4/7Xp+P+16fj/ten4/7Xp+P+16Pj/tOj4/7To+P+y6Pj/rOf4/6Pl+f+T4vr/fN77/2Ta/f9U1/7/SNX//0PU//9E1P//RNP//0PT//9D0///Q9P//0LS//9C0v//QtL//0HR//9B0f//QdH//0HR//9A0P//QND//0DQ//8/z///P8///z/P//8+z///Ps7//z7O//89zv//Pc3//z3N//88zf//PM3//zrM//9d0/3/0uz2//Dz9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u9Pf/49/W/7iMWP+rdTT/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6h6RP+3lWz/0MCq/+He1v/o6ef/6+/v/+7z9f/v9Pf/8PT3//D09v/t9Pb/6/P3/+nz9//p8/f/6fP3/+nz9//p8/f/6fP3/+nz9//p8/f/6fP3/+nz9//p8/f/6fP3/+nz9//p8/f/6fP3/+nz9//p8/f/6fP3/+nz9//p8/f/6fP3/+nz9//p8/f/6fL2/+jy9v/m8fX/4/D1/9/w9f/Z7/X/yez3/6Tm+f923fz/Vdf+/0XU//9D1P//RNP//0PT//9D0///Q9P//0LS//9C0v//QtL//0HR//9B0f//QdH//0DR//9A0P//QND//z/Q//8/z///P8///z/P//8+z///Ps7//z7O//89zv//Pc3//z3N//88zf//Osz//1vT/f/R7Pb/8PP0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+709//j39f/uI1Z/6x1Nf+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3E2/6R0O/+rf0z/t5Rr/8exlf/Vybj/3tnP/+Lf2f/j4dz/5OPd/+Tj3v/l497/5ePe/+Xj3v/l497/5ePe/+Xj3v/l497/5ePe/+Tj3v/k497/5OPe/+Tj3v/k497/5OPe/+Tj3v/k497/5OPe/+Tj3v/k497/5OPe/+Tj3v/k497/5OPf/+Xk4P/m5uT/6evp/+zw8P/v8/b/7/T2/+/z9P/t8vT/5PH1/9Ht9v+g5fn/ZNr9/0fV//9E1P//RNP//0PT//9D0///Q9P//0LS//9C0v//QtL//0HR//9B0f//QdH//0DR//9A0P//QND//z/Q//8/z///P8///z7P//8+z///Ps7//z7O//89zv//Pc3//z3N//86zf//XNT9/9Hs9v/w8/T/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vT3/+Pg2P+6kF7/rHY2/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3E2/6JwNf+jczr/p3pE/6qATv+uh1f/s49k/7aVbf+5mnP/upx3/7qdd/+6nHf/uZx3/7mcd/+5nHf/uJx3/7icd/+4nHf/uJx3/7ecd/+3m3f/t5t3/7ebd/+2m3f/tpt3/7aad/+2mnf/tZp3/7Wad/+1mXf/tZl3/7WZd/+1mnj/t55+/72ni//HtqH/08q8/9/d1v/m6Ob/7PDx/+7z9f/u8/T/7vL0/+Hw9f+16Pj/bdv8/0jV//9D1P//RNP//0PT//9D0///Q9P//0LS//9C0v//QtL//0HR//9B0f//QdH//0DR//9A0P//QND//z/Q//8/z///P8///z7P//8+z///Ps7//z3O//89zv//Pc3//zzN//9h1f3/0+z2//Dz9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u9Pf/5OHZ/72UY/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxNv+icDX/oW81/6BwNf+hcTj/onI6/6JzPP+idD3/onQ9/6J0Pf+hcz3/oXM9/6BzPf+gcz3/oHI9/59yPf+fcjz/n3I8/55yPP+ecTz/nnE8/51xPP+dcTz/nHE8/5xwPP+ccDz/m3A8/5twPP+bbzz/mm88/5pvPP+bcD7/nHNB/552R/+ifFD/rI1n/8Ctk//Vz8L/5ebi/+zx8//u8/X/7vL0/+bx9P+46ff/adr9/0bU//9D1P//RNP//0PT//9D0///Q9P//0LS//9C0v//QtL//0HR//9B0f//QdH//0DR//9A0P//QND//z/Q//8/z///P8///z7P//8+z///Ps7//z3O//89zv//Pc3//2XW/P/U7fb/8PP0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+709//k4tr/vpho/655Of+tdzf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/onE3/6FxN/+hcDb/oHA2/6BvNv+gbzb/n282/59vNv+ebzb/nm42/55uNv+dbjb/nW42/51tNv+cbTX/nG01/5xtNf+bbTX/m2w1/5psNf+abDX/mmw1/5lsNf+ZazX/mWs1/5hrNf+YazX/mGo1/5dqNf+XajX/lmk0/5VpNP+Xazj/nHND/6WDWP+9qY7/3NjO/+vu7//t8vT/7vL0/+Pw9f+p5vn/Wdj+/0TU//9E1P//RNP//0PT//9D0///Q9P//0LS//9C0v//QtL//0HR//9B0f//QdH//0DR//9A0P//QND//z/Q//8/z///P8///z7P//8+z///Ps7//z3O//8+zv//atf8/9Xt9f/w8/T/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vT3/+Xj3f/BnXD/r3o7/654Nv+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uN/+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5hrNv+Xazb/l2s2/5ZqNv+VaTT/lmo2/5t0Q/+vk2//1Mu+/+rt7f/t8vT/7vL0/9fu9v+F4Pv/TNX//0PU//9E1P//RNP//0PT//9D0///Q9P//0LS//9C0v//QtL//0HR//9B0f//QdH//0DR//9A0P//QND//z/Q//8/z///P8///z7P//8+z///Pc7//0HP//9y2fz/1+71/+/y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/b/5+bg/8anf/+xfT//rnc2/654N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uN/+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5drNv+Xazb/l2s2/5ZqNv+Wajb/lWk1/5huO/+sjWf/1cy//+vv7//u8/X/6fH0/7jp9/9c2f7/Q9T//0TU//9E1P//RNP//0PT//9D0///Q9P//0LS//9C0v//QtL//0HR//9B0f//QdH//0DR//9A0P//QND//z/Q//8/z///P8///z7P//89zv//Rc///3/c+//b7vX/7/L0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9v/o6OX/zLKQ/7OBQ/+udzb/rng3/654N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6NxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5drNv+Xazb/l2s2/5ZqNv+Wajb/lWk1/5huPP+xlXL/3dnS/+3x8//v8vT/1u72/3je/P9J1f//RNT//0TU//9E1P//RNP//0PT//9D0///Q9P//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//8/z///P8///z3O//9I0P7/jt76/97v9f/v8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fP1/+rr6v/SvaL/tIRI/654Nf+ueDf/rng3/654N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5drNv+Xazb/l2s2/5ZqNv+Wajb/lWk1/511Rv/CsJf/5+jm/+/z9f/j8PX/n+X5/1PX/v9D1P//RdT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//8/z///Pc///0zS/v+c4vn/4vD1/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vX/6+/v/9nKt/+3h07/rnc1/695N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5drNv+Xazb/l2s2/5ZqNv+Wajb/lmo2/6iIX//b187/7fL0/+vy9P+/6vf/XNn+/0PU//9F1P//RdT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z/Q//89z///UtP+/6/m+P/n8fT/7vL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8/X/4drP/7uPWv+veDb/r3k3/695N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5drNv+Xazb/l2s2/5ZqNv+VaTT/nndI/8m7pv/p7Ov/7/P1/9Lt9v9p2/3/RdX//0XV//9F1P//RdT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QND//z3P//9a1f3/xer3/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+709v/m493/w59z/7F8PP+veTf/r3k3/695N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5drNv+Xazb/l2s2/5ZpNf+acD//uaCC/+Tl4f/w9Pb/2O71/3je/P9J1v//RdX//0XV//9F1P//RdT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//0DQ//9A0P//QdD//2vY/P/U7fb/7/L0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP2/+np5v/OtpX/tIJF/694Nv+veTj/r3k3/695N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5drNv+Xazb/l2o2/5drOP+tjWf/4eDa//D09//b7/X/guD7/0zX//9F1f//RtX//0XV//9F1P//RdT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//QdH//z/Q//9I0v7/ht77/9zv9f/v8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vX/7PDx/9zQvv+5i1P/r3g2/7B5OP+veTj/r3k3/695N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5drNv+Xazb/lmk0/6aCV//e29T/8PT3/93v9f+J4fv/Ttf//0XW//9G1f//RdX//0XV//9F1P//RdT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9B0f//P9D//1HU/v+o5Pj/5fD1/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/b/5eLa/8Ofcf+yfDz/sHk3/7B5OP+veTj/r3k3/695N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5drNv+WaTP/pH9S/9vXzf/v8/X/3e/1/4rh+/9P1/7/Rdb//0bW//9G1f//RdX//0XV//9F1P//RNT//0TU//9E1P//RNP//0PT//9D0///Q9L//0LS//9C0v//QtL//0HR//9A0f//Ydf9/8jr9//t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3z9f/q7Or/076i/7eGSv+weTf/sHk4/7B5OP+veTj/r3k3/695N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+cbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/mGs2/5ZpM/+jflH/2dPH/+/y8//d7/X/i+H7/0/X/v9G1v//Rtb//0bW//9G1f//RdX//0XV//9F1P//RNT//0TU//9E1P//Q9P//0PT//9D0///Q9L//0LS//9C0v//QdL//0jT//+D3vv/2+/1/+/y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/i3NP/wZts/7J8O/+weTf/sHk4/7B5OP+veTj/r3k3/695N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+Yazb/lmkz/6N+UP/Y0cb/7vLz/93v9f+L4fv/T9j+/0bW//9H1v//Rtb//0bW//9G1f//RdX//0XV//9F1P//RNT//0TU//9E1P//Q9P//0PT//9D0///QtL//0LS//9B0v//WNb+/7Ln+P/o8fT/7vL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fP1/+rs6//VwKb/uIhO/7B5N/+wejj/sHk4/7B5OP+veTj/r3k3/695N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+ndDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5lsNv+XaTP/pH5Q/9jRxv/u8vP/3fD1/4vi+/9Q2P7/Rtf//0fW//9H1v//Rtb//0bW//9G1f//RdX//0XV//9F1P//RNT//0TU//9E1P//Q9P//0PT//9D0///QdL//0bT//963Pz/1e72/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+Xi2//JqYH/tIBB/7B5N/+wejj/sHk4/7B5OP+veTj/r3k3/694N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXY3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mWw2/5dqM/+kflD/2NHG/+7y8//d8PX/i+L7/1DY/v9H1///R9f//0fW//9H1v//Rtb//0bW//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///Q9P//0PT//9C0///W9f9/7Ln+P/n8fT/7vL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vX/7PDy/9/WyP/Bm2v/sn08/7B5N/+wejj/sHk4/7B5OP+veTj/r3k3/694N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/m202/5ttNv+abTb/mm02/5psNv+ZbDb/mGoz/6R/UP/Y0sb/7vLz/93w9f+M4vv/UNn+/0fX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0TU//9E0///QtP//07V/v+M4Pr/2u71/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vX/6+7u/9zPvf/AmWj/s309/7B5N/+wejj/sHk4/7B5OP+veTj/r3k3/694N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kczf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/m202/5ttNv+abTb/mm02/5psNv+YajP/pX9Q/9nSxv/u8vP/3fD1/4zi+/9R2f7/R9f//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9F1P//RNT//0PU//9J1P//dt38/8rs9v/s8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vX/6+3t/9zPvf/DnnD/tYJF/7F6N/+weTf/sHk4/7B5OP+veTj/r3k3/694N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/q3Y3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/m202/5ttNv+abTb/mm02/5hqM/+lf1D/2dLG/+7y8//d8PX/jOL7/1HZ/v9I2P//SNf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9G1f//RdX//0XV//9E1P//SdX//3Hc/P++6vf/6fH0/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/6+/v/+Hazv/MsIz/u41X/7R/Qf+weTf/r3g2/694Nv+veDf/r3g2/654Nv+udzb/rXc2/613Nv+tdzb/rHc2/6x2Nv+sdjb/q3Y2/6t2Nv+rdjb/qnU2/6p1Nv+pdTb/qXU2/6l0Nv+odDb/qHQ2/6h0Nv+ndDb/p3M2/6ZzNv+mczb/pnM2/6VzNv+lcjb/pXI2/6RyNv+kcjb/pHE2/6NxNv+jcTb/onE2/6JxNv+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59wN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/m202/5ttNv+abTb/mWsz/6V/UP/Z0sb/7vLz/93w9f+M4/v/Udn+/0jY//9J2P//SNf//0jX//9I1///R9f//0fW//9H1v//Rtb//0bV//9E1f//RdX//1DX/v933vz/vur3/+fx9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vX/7fHz/+fm4f/bzbv/yquG/7ySXf+3iE7/tYJG/7N/Qv+yfkD/sn4//7F9P/+xfT//sH0//7B9P/+wfT//r3w//698P/+vfD//r3w//658P/+uez//rns//617P/+tez//rHs//6x6P/+sej//q3o//6t6P/+rej//qnk//6p5P/+peT//qXk//6l5P/+oeD//qHg//6h4P/+neD//p3c//6d3P/+meD//pXY+/6NyOf+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59vN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/m202/5ttNv+ZazP/pn9Q/9nSxv/u8vP/3fD1/4vj+/9Q2v//Rtj//0fY//9H1///Rtf//0bX//9G1///Rdb//0XW//9F1v//R9b//1DX/v9i2v3/keL6/8vs9v/p8fT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fP1/+vv8P/n5uL/4tvR/9nKtv/PuJn/yq2I/8epgf/HqID/x6iA/8eogP/Gp4D/xqeA/8angP/Gp4D/xaeA/8WngP/Fp4D/xaeA/8WmgP/FpoD/xKaA/8SmgP/EpoD/xKaA/8SmgP/DpoD/w6aA/8OlgP/CpYD/wqWA/8KlgP/CpYD/wqWA/8GlgP/BpYD/waWA/8GkgP/ApID/wKSA/8Clgf+8nXb/qX1H/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59vN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/m202/5prM/+mgFD/2dLG/+7y8//f8PX/luX6/2Ld/f9Z2/7/Wtv+/1rb/v9Z2v7/Wdr+/1na/v9Z2v7/Wdr+/17a/f9v3fz/k+P6/73q9//c7/X/7PL0/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL1/+7z9v/t8/X/6+/v/+nq5//n5+P/5+bh/+fm4f/n5uH/5+bh/+fm4f/n5uH/5ubh/+bm4f/m5uH/5ubh/+bl4f/m5eH/5uXh/+bl4f/m5eH/5uXh/+bl4f/m5eH/5uXh/+bl4f/m5eH/5uXh/+bl4f/m5eH/5uXh/+bl4f/m5eH/5uXh/+bl4f/m5eH/5uXh/+bl4f/l5eH/5+fj/9zUyP+yjF3/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/oHA3/59vN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+bbTb/mmsz/6aAUP/Z0sb/7fLz/+fx9f/I7Pb/sej4/67o+f+u6Pj/rej4/63o+P+t6Pj/rej4/63o+P+x6Pj/wOr3/9Lu9v/f8PX/6vH0/+7y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vX/7fP2/+7z9v/u8/b/7vP2/+7z9v/u8/b/7vP2/+7z9v/u8/b/7vP2/+7z9v/u8/b/7vT3/+/1+f/v9fn/7/X5/+/1+f/v9fn/7/X5/+/1+f/v9fn/7/X5/+/1+f/v9fn/7/X5/+/1+f/v9fn/7/X5/+/1+f/v9fn/7/X5/+/1+f/v9fn/7/X5/+/1+f/w+Pz/5OPd/7WQY/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5xuNv+aazP/poBQ/9nSxv/t8fP/7fL0/+nx9P/n8fT/5vH1/+bx9f/m8fX/5vH1/+bx9f/m8fX/5vH0/+fx9P/r8vT/7/L0/+/y9P/u8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/r7e3/5eLc/+Pf1//j4Nj/4+DY/+Pg2P/j4Nj/49/Y/+Pf2P/j39j/49/Y/+Pf2P/j39j/49/Y/+Pf2P/j39j/49/Y/+Pf2P/j39j/4t/Y/+Lf2P/i39j/4t/Y/+Ph2v/Zz8H/sopb/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/nG42/5tsM/+ngFD/2dLG/+3x8//t8vT/7vL0/+7y9P/u8vT/7vL0/+7y9P/u8vT/7vL0/+7y9P/u8vT/7vL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fHz/+Dazv/BnnL/uY9b/7qQXv+6kF7/upBe/7mQXv+5kF7/uI9e/7iPXv+4j17/uI9e/7ePXv+3j17/t49e/7eOXv+2jl7/to5e/7aOXv+1jl7/tY5e/7WNXv+0jV7/tI1e/7KJWP+oeED/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+dbjb/m2wz/6eAUP/Z0sb/7fHz/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8fP/3dPE/7aIUP+sdTP/rXc2/6x2Nv+sdjb/rHY2/6t2Nv+rdjb/qnU2/6p1Nv+pdTb/qXU2/6l0Nv+odDb/qHQ2/6h0Nv+nczb/p3M2/6ZzNv+mczb/pnM2/6VyNv+lcjb/pXI2/6VzN/+kcjf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+fbzf/nm83/55vN/+ebzf/nW43/51uNv+cbDP/qIBQ/9nSxv/t8fP/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3x8//d08T/tolR/6x2NP+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+fbzf/nm83/55vN/+ebzf/nW43/5xsM/+ogFD/2dLG/+3x8//t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fHz/93TxP+3iVH/rXY0/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+fbzf/nm83/55vN/+ebzf/nGw0/6iAUf/Z0sb/7fHz/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/s8fL/3dPD/7eJUf+tdjT/rng3/614N/+teDf/rXc3/6x3N/+sdzf/q3Y2/6p1Nf+qdDT/qnU1/6p1Nv+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+fbzf/nm83/55vN/+dbTT/qIFR/9nSxv/t8fP/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+zx8v/d0sP/t4lR/652NP+ueDf/rng3/614N/+teDf/rXc2/6x4OP+wf0P/s4ZN/7SHUP+xgkn/rXo9/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+fbzf/nm83/51tNP+pgVH/2dLG/+3x8//t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7PHy/93Sw/+3iVH/rnc0/694N/+ueDf/rng3/614N/+uejv/uI1Z/8qwj//Yyrf/29C//9PBqP/Bn3X/sIFH/6p2OP+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6RyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+fbzf/nW00/6mBUf/Z0sb/7fHz/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/s8fL/3dLD/7iJUf+udzX/r3k3/694N/+ueDf/rnk5/7qQXP/XyLP/5+fj/+vv8P/s8PH/6u3s/+Ld1P/IrYv/r39G/6p1Nv+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/59vN/+ebTT/qYFR/9rSxv/t8fP/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+zx8v/d0sP/uIlR/693Nf+veTj/r3k3/653Nf+zgkb/0Lmc/+jp5v/u8/b/7fP1/+3y9f/t8/X/7fP1/+Da0P+8l2n/q3g6/6p2Nv+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/n3A3/55tNP+qgVH/2dLG/+3x8//t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP1/+/09f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7PHy/93Swv+4ilH/r3g1/7B5OP+veTj/rnc1/7iLVP/f18r/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/b/6Onm/8uykf+vfkP/qnU2/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+gcDf/nm40/6qBUf/Z0sX/7fHz/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/v9PX/8PX2/+7z9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/s8fL/3dLC/7mKUf+veDX/sHk4/7B5OP+veDb/uo9a/+Pf1v/u9Pf/7fL0/+3y9P/t8vT/7fL0/+3z9f/p6+n/0Lyh/7GCSP+qdTX/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BwN/+fbjT/q4NT/9zVyv/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP0//D19v/z9vf/7vP1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+zx8v/d0sL/uYpR/7B4Nf+wejj/sHk4/693Nv+4i1T/3tbI/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP2/+jp5v/LsZD/sH9D/6t2Nv+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcTf/oXA3/6BvNv+wil7/4NzV/+7z9v/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/8/b3//X4+f/v8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/9/WyP+6jFT/sHg1/7F6OP+wejj/r3g2/7WDR//PuJr/6Ojl/+7z9v/t8/X/7fL1/+7z9v/t8vX/4NnO/72WaP+teTr/rHc2/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FxN/+hcDb/pHU+/72hfv/l5OD/7vP2/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+/z9f/1+Pn/+Pr7/+/09f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/b/5ODX/8CZaP+yezr/sXo4/7F6OP+wejj/sHo6/7uPW//Wxq//5+Xh/+vu7v/s7/D/6uzr/+Hb0f/IrIf/sYBE/6x2Nv+sdzf/rHc3/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NyN/+jcjf/o3I3/6JxN/+icTf/onE3/6FwNv+qgE7/0cGt/+rt7P/t8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/T1//j6+//7/P3/8PT2/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9v/p6eb/z7aW/7aDRv+xeTb/sXo4/7F6OP+weTj/sXs7/7qNV//KrYr/18aw/9nMuP/SvaL/wZ1x/7KBRv+teDj/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NyN/+jcjf/o3I3/6JxN/+icDb/pHU9/7ydeP/j39n/7fL1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/w9Pb/+/z9//39/v/z9vj/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+zx8v/g2Mv/wZlo/7J8Ov+xeTf/sXo4/7F6OP+weTf/sHo4/7OAQ/+2hkz/todO/7SDSP+wezz/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NyN/+jcjf/onE2/6NyOf+zjWH/2M2//+zv8P/t8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0//P2+P/9/f7//v7+//f5+v/u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fP1/+rt7P/YyLL/vpJd/7J7Ov+xeTf/sXo4/7F6OP+wejj/sHg3/694Nv+udzX/rng1/654Nv+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+odDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6VzN/+kcjf/pHI3/6NxNv+kdDr/soxe/9LEsf/p6+r/7fL1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/9/n6//7+/v//////+/z8//D09v/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+nq6P/Yx7D/wJZj/7R/P/+xeTf/sXk3/7F6OP+wejj/sHk4/7B5OP+veTj/r3k3/654N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+ndDf/p3Q3/6d0N/+mdDf/pnQ3/6ZzN/+lczf/pXM3/6RyNv+kcjb/qHpD/7eVa//VyLb/6erp/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0//D09v/7/Pz////////////9/v7/9Pf4/+7z9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+rs6v/d0sH/yKd+/7mJUP+zfT3/sHk2/7B5Nv+weTj/sHk4/7B5OP+veTj/r3k3/654N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6h1N/+ndDf/p3Q3/6d0N/+mdDf/pnM2/6VyNf+lczb/qHk//7CHVf/Eqor/3NbK/+rt7f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/T/9Pf4//3+/v////////////7////5+/v/7/T1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL1/+zw8f/l49z/18au/8Wid/+6i1P/tYJE/7F8Ov+weDb/r3g2/694N/+veDf/r3k3/654N/+ueDf/rng3/614N/+teDf/rXc3/6x3N/+sdzf/rHc3/6t3N/+rdjf/qnY3/6p2N/+qdjf/qXU3/6l1N/+pdTf/qHU3/6d0Nv+nczX/pnM1/6ZzNf+odzz/rH5G/7OKWP/CpoP/18u6/+Xl4f/s8fL/7fP1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+/09f/5+/v//v////////////////////z9/v/z9vj/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL1/+3z9f/r7u3/5ePc/9vPvf/OtJP/wZtr/7qMVP+2hUr/tIBD/7J9Pv+veTj/rnc1/612NP+tdjT/rXc1/613Nf+sdzX/rHY1/6x2Nf+rdjX/q3Y1/6t2Nf+qdTX/qnU1/6l1Nf+pdDT/qHM0/6hzNP+pdjj/q3k+/6x9RP+vgUv/s4pX/72cc//Lt5v/3NPG/+bl4P/r7+//7fP1/+3y9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/8/b3//39/f///////////////////////v////j7+//v9Pb/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3z9f/t8/b/7PDw/+np5v/l4dr/3tXG/9XCqf/MsI7/xaN4/76WZP+5jVb/t4lR/7aHTv+1hUv/tINI/7ODSP+ygkb/soFG/7GBRv+xgUb/sYFG/7GCSP+xgkj/sYNL/7KFTv+zh1H/tIpW/7qUZf/Bonv/yrKT/9PErv/e1sv/5OLd/+jq6P/s8fL/7vP2/+3z9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+/09v/4+/v//v///////////////////////////////f3+//T3+f/u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vX/7vP2/+7z9v/t8fP/6u3r/+jo5P/m5N//5OHZ/+Hb0P/d1MT/2cy5/9bFrf/Tv6T/0b2h/8+5nP/OuJr/zria/864mv/PuZ3/0Lyh/9G+pP/Uw63/2Mu5/93Uxv/h29L/4+DZ/+bl4P/o6eb/6u3t/+3y9P/u8/b/7vP1/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/9Pj5//3+/v//////////////////////////////////////+vz8//H19//t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8/X/7vP2/+709v/u9Pf/7vP2/+3x8//s7/D/6+3t/+rs6v/q6+n/6ero/+nq6P/p6uj/6ero/+nq6P/p6+n/6uzq/+rt7f/r7/D/7fHz/+7z9v/u9Pf/7vT2/+7z9v/t8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0//H19//6/Pz////////////////////////////////////////////+/v7/+Pr6/+/09f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9f/t8/X/7fP1/+3z9f/t8/X/7vP1/+7z9f/u8/X/7fP1/+3z9f/t8/X/7fP1/+3y9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/v9PX/+Pn6//7+/v/////////////////////////////////////////////////9/v7/9fj5/+7z9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/P1//b4+f/9/f7////////////////////////////////////////////////////////////8/f3/9Pf4/+7z9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9f/09/j//P39///////////////////////////////////////////////////////////////////////7/Pz/8/b3/+7z9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8vT/8/b3//v8/P/////////////////////////////////////////////////////////////////////////////////7/Pz/8/b3/+7z9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7vP1//P29//6/Pz////////////////////////////////////////////////////////////////////////////////////////////7/Pz/9Pf4/+7z9f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9f/09/j/+/z8///////////////////////////////////////////////////////////////////////////////////////////////////////8/f3/9fj5/+/09f/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/v9PX/9fj5//z9/f/////////////////////////////////////////////////////////////////////////////////////////////////////////////////9/v7/+Pr6//H19//u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/8fX3//j6+v/9/v7////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////+/v7/+/z8//X4+f/w9Pb/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7/T1//T3+P/6/Pz//v7+/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////f7+//n7+//z9vf/7/T1/+7z9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/T/7/T1//P2+P/4+/v//f3+/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////v////z9/f/5+/v/9Pf4//D09v/u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/u8/X/8PT2//T3+P/5+/v//P3+//7///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////7////9/v7/+/z8//f5+v/z9vj/8PT2/+/09f/v8/X/7vP1/+7z9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9P/u8/X/7/P1/+/09f/w9Pb/8/b4//f5+v/7/Pz//f7+//7//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////v7+//39/v/7/P3/+Pr7//X4+f/z9vf/8PX2/+/09f/u8/X/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+3y9P/t8vT/7fL0/+7z9f/v9PX/8PX2//P29//1+Pn/+Pr7//v8/f/9/f7//v7+////////////////////////////////////////////////////////////////////////////////////////////////////////////AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA=
'''

try:   ##尝试使用base64编码的图标
        import base64
        import io   #导入io模块
        # 解码base64数据
        icon_data = base64.b64decode(ICON_BASE64.strip())   #解码Base64图标数据
        # 使用io.BytesIO创建一个内存文件对象
        icon_file = io.BytesIO(icon_data)   #创建内存文件对象
        # 使用PIL打开图标
        image = Image.open(icon_file)   #使用PIL打开图标
except Exception as e:   #捕获加载图标异常
    log_print(f'Error loading icon: {str(e)}, using default icon')   #记录图标加载失败
    image = Image.new('RGB', (64, 64), color=(255, 255, 255))   #创建一个简单的白色方块作为默认图标

menu = (item('Show/Hide console window', toggle_console), item('Exit program', exit_program))   #创建右键菜单

icon = pystray.Icon("office_backup_utilities", image, "Office Backup Utilities", menu)   #创建托盘图标对象
'''icon.on_left_click = on_clicked   #绑定左键单击事件处理函数（无法生效）'''

# 根据配置决定是否启动托盘图标
if not config.get('hide_tray_icon'):   #检查是否隐藏托盘图标
    icon_task = threading.Thread(target=icon.run)   #创建托盘图标线程
    icon_task.daemon = True   #设置为守护线程（随主程序终止而自动结束）
    icon_task.start()   #启动托盘图标线程

def _console_ctrl_handler(ctrl_type):   #控制台关闭/注销/关机事件处理（由系统在独立线程中调用）
    if ctrl_type in (2, 5, 6):   #CTRL_CLOSE_EVENT=2 / CTRL_LOGOFF_EVENT=5 / CTRL_SHUTDOWN_EVENT=6
        stop_tray_icon(3.0)   #用户点控制台右上角关闭时，先移除托盘图标，避免通知区域残留
        try:
            if config.get('save_log') and 'log_file' in globals():   #日志仍可写入
                log_file.write(time.strftime('[%H:%M:%S]') + ' Console close event, tray icon removed\n')   #记录事件
                log_file.flush()   #刷新缓冲区
        except Exception:   #忽略日志异常
            pass
        return True   #事件已处理
    return False   #Ctrl+C等其他事件交给默认处理

if os.name == 'nt':   #仅在Windows下注册（本程序本身也只在Windows运行）
    _console_ctrl_callback = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_uint)(_console_ctrl_handler)   #包装为Win32回调并保持全局引用，防止被垃圾回收
    ctypes.windll.kernel32.SetConsoleCtrlHandler(_console_ctrl_callback, True)   #注册控制台事件处理器

# 全局异常处理函数
def global_exception_handler(exctype, value, tb):   #处理全局未捕获异常
    # 构建完整的错误信息，包括 Traceback (most recent call last):
    error_msg = "".join(traceback.format_exception(exctype, value, tb))   #格式化异常信息
    
    # 打印到控制台
    try:
        print(f"[ERROR] {error_msg}")   #输出到控制台
    except Exception:   #无控制台时忽略，不能影响后续托盘清理
        pass
    
    # 写入日志文件
    if config.get('save_log'):   #检查是否保存日志
        log_msg = time.strftime('[%H:%M:%S]') + ' [ERROR] ' + error_msg   #构建日志消息
        try:
            log_file.write(log_msg + '\n')   #写入日志文件
            log_file.flush()   #刷新文件缓冲区
        except Exception:   #日志已关闭或无权限时不能影响后续托盘清理
            pass

    # 进程即将退出，先移除托盘图标，避免通知区域残留
    try:
        stop_tray_icon(2.0)   #同步删除图标并等待图标线程退出
    except Exception:   #忽略清理异常（不能影响原始异常的输出）
        pass

# 设置全局异常处理器
sys.excepthook = global_exception_handler   #注册全局异常处理器


try:
    print('Program initialization completed, entering main loop\n')   #打印初始化完成信息
except Exception:   #无控制台时忽略
    pass
if config.get('save_log'):   #检查是否保存日志
    try:
        log_file.write('Program initialization completed, entering main loop\n\n')   #写入日志文件
        log_file.flush()   #刷新文件缓冲区，确保日志消息立即写入文件
    except Exception:   #日志写入失败不能阻止主循环启动
        config['save_log'] = False

while True:   #主线程无限循环，防止程序退出
    _maybe_start_openlist_init()   #初始化失败且到达重试时间时，重新尝试连接OpenList
    if config.get('ppt_backup_enable'):   #检查PPT备份功能是否启用
        save_open_ppt_files(ppt_save_folder)   #执行PPT备份
    if config.get('word_backup_enable'):   #检查Word备份功能是否启用
        save_open_word_files(word_save_folder)   #执行Word备份
    if config.get('wps_backup_enable'):   #检查WPS备份功能是否启用
        save_open_WPS_files(ppt_save_folder)   #执行WPS备份
    if config.get('custom_backup_enable'):   #检查自定义ProgID备份功能是否启用
        save_open_custom_files()   #执行自定义应用备份
    if config.get('accurate_backup_enable') and not accurate_backup_running:  # 检查精确备份功能是否启用且未在运行
        backup_thread = threading.Thread(target=accurate_backup)   #创建精确备份线程
        backup_thread.daemon = True   #设置为守护线程
        backup_thread.start()   #启动精确备份线程
    time.sleep(sleeptime)   #等待指定时间后继续轮询

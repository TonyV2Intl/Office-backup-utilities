import win32com.client as win32   #导入win32com.client库，用于通过COM接口与Microsoft Office应用程序交互

import os   #导入os模块，用于处理文件和目录路径操作
import shutil   #导入shutil模块，用于复制文件并保留元数据
import time   #导入time模块，用于时间相关操作
import datetime   #导入datetime库，用于计算备份所用时间
from collections import defaultdict  #导入collections库的defaultdict方法，用于跟踪单个文件的跳过次数
import hashlib   #导入hashlib库，用于计算文件MD5值
import json  #导入json库，用于处理配置文件的读写
import math  #导入math库，用于检查数值是否有限
import ctypes   #导入ctypes库，用于调用Windows API函数
import subprocess  #导入subprocess模块，用于启动新进程
import sys  #导入sys模块，用于处理系统相关操作
import threading  #导入threading模块，用于多线程操作



#单实例互斥：避免Core版被重复启动后，两个进程同时轮转日志、对同一备份目录双写
#互斥体名称与标准版不同：两个版本各有独立配置和备份路径，允许同时运行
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
            handle = kernel32.CreateMutexW(None, False, 'Local\\OfficeBackupUtilitiesCore')   #创建或打开同名互斥体
            if not handle:   #创建失败（权限异常等）时放行，避免程序完全无法启动
                return True
            if ctypes.get_last_error() != 183:   #ERROR_ALREADY_EXISTS说明已有实例在运行
                _single_instance_mutex = handle   #持有句柄直到进程结束
                return True
            kernel32.CloseHandle(handle)   #本进程不需要这个句柄
            if time.time() >= deadline:   #等待超时，旧实例仍未退出
                ctypes.windll.user32.MessageBoxW(None, 'Office Backup Utilities 6.5 Core 已在运行，请勿重复启动。\n\nOffice Backup Utilities 6.5 Core is already running.', 'Office Backup Utilities', 0x40)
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
    #指定轮询间隔
    "interval": 60,   #指定执行完一轮操作后等待的时间间隔，单位为秒（默认60秒）
    #功能开启或禁用
    "ppt_backup_enable": True,   #PPT备份功能
    "word_backup_enable": True,   #Word备份功能
    "wps_backup_enable": True,   #WPS备份功能
    #文件夹精确备份功能
    "accurate_backup_enable": False,
    "accurate_backup_source_path": "",
    "accurate_backup_target_path": "",
    #控制台行为与日志保存设置
    "show_console_window_at_startup": True,   #程序启动时显示控制台窗口，True为显示（默认），False为隐藏
    "save_log": True,   #是否保存日志到OBUlatest.log文件，True为保存（默认），False为不保存
    "archive_previous_log": True,   #是否在程序启动时归档之前的日志（重命名为OBUprevious.log），True为归档（默认），False为直接覆盖
    #超时设置
    "backup_timeout": 600,   #备份操作超时时间，单位为秒（默认10分钟）
}

CONFIG_PATH = 'OBU6.5Core.json'   #配置文件路径（与程序同目录）

def _write_config_atomic(data, path=CONFIG_PATH):   #原子写入配置文件，避免断电或崩溃留下半截JSON
    tmp_path = path + '.tmp'   #先写入临时文件
    try:
        with open(tmp_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=4, ensure_ascii=False)
            f.flush()   #刷新Python缓冲区
            os.fsync(f.fileno())   #落盘
        os.replace(tmp_path, path)   #同目录原子替换
    except Exception:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass
        raise

def _backup_broken_config(path=CONFIG_PATH):   #解析失败的配置先备份，保留现场供用户手工恢复
    backup_path = path + '.bak-' + time.strftime('%Y%m%d-%H%M%S')
    shutil.copy2(path, backup_path)   #复制而不是改名，原文件在重建成功前保持不动
    return backup_path

try:   #读取配置文件
    with open(CONFIG_PATH, 'r', encoding='utf-8-sig') as f:   #utf-8-sig 兼容记事本写入的BOM
        config = json.load(f)
    if not isinstance(config, dict):   #顶层必须是对象，数组或字符串同样视为损坏
        raise ValueError('Configuration root must be a JSON object')
except FileNotFoundError:   #配置文件不存在（首次运行）
    config = dict(default_config)   #使用默认配置的副本，避免运行期修改污染 default_config
    _write_config_atomic(config)
except (json.JSONDecodeError, UnicodeDecodeError, ValueError) as e:   #配置文件无法解析
    try:
        print('Failed to parse ' + CONFIG_PATH + ': ' + str(e))
    except Exception:   #无控制台时忽略
        pass
    try:
        backup_path = _backup_broken_config()   #先备份损坏的原文件
        try:
            print('Original file has been backed up to ' + backup_path + ', rebuilding with default configuration')
        except Exception:   #无控制台时忽略
            pass
    except Exception as backup_error:   #备份失败不能阻止程序用默认配置启动
        try:
            print('Failed to back up broken configuration: ' + str(backup_error) + ', rebuilding with default configuration')
        except Exception:   #无控制台时忽略
            pass
    config = dict(default_config)
    _write_config_atomic(config)
else:   #解析成功，按默认配置补全缺失键
    config_changed = False
    for key, value in default_config.items():   #如果现有配置文件有缺漏，根据默认配置项自动补全
        if key not in config:
            config[key] = value
            config_changed = True
    if config_changed:   #如果配置文件有新增项，原子写回
        _write_config_atomic(config)

_accurate_backup_disabled_persisted = False   #精确备份的关闭是否已写入磁盘，避免重复写盘



_save_log_configured = bool(config.get('save_log'))   #记录配置文件中的原始值，供兜底快照还原

if config.get('save_log'):   #检查是否启用日志保存功能
    try:
        if os.path.exists('OBUlatest.log'):   #如果日志文件存在
            if config.get('archive_previous_log'):   #如果启用归档功能
                # 将旧日志重命名为OBUprevious.log
                if os.path.exists('OBUprevious.log'):
                    os.remove('OBUprevious.log')
                os.rename('OBUlatest.log', 'OBUprevious.log')
            else:   #如果禁用归档功能，直接删除旧日志
                os.remove('OBUlatest.log')
        log_file = open('OBUlatest.log', 'a', encoding='utf-8')   #以追加模式打开日志文件
        # 写入版权信息和开始运行时间戳到控制台和日志文件
        header = 'Office Backup Utilities 6.5 Core\nCopyright (C) 2024-2026 TonyV2Intl\nSession starts at: ' + time.strftime('%Y-%m-%d %H:%M:%S')
        try:
            print(header + '\n')
        except Exception:   #无控制台时忽略
            pass
        log_file.write(header + '\n\n')
        log_file.flush()   #刷新文件缓冲区，确保日志消息立即写入文件
    except Exception as e:   #日志被占用、目录只读或磁盘满时不能阻止程序启动
        config['save_log'] = False
        try:
            print('Failed to initialize log file: ' + str(e) + ', logging disabled for this session')
        except Exception:   #无控制台时忽略
            pass

runid = 0   #日志序号必须在任何一次 log_print 之前初始化

def log_print(msg):   #定义日志打印函数
    global runid    #声明全局变量runid，以便在函数内修改其值
    runid+=1   #运行计数器累加
    log_msg= time.strftime('[%H:%M:%S-#') + str(runid) + '] ' + msg   # 打印带时间戳的日志消息到控制台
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
    value = config.get(key, default)
    try:
        if isinstance(value, bool):   #True/False不是有效数值
            raise ValueError
        number = float(value)   #兼容JSON里的整数、浮点数和数字字符串
    except (TypeError, ValueError, OverflowError):
        log_print('Invalid ' + key + ' value ' + repr(value) + ', using default ' + str(default))
        return default
    if not math.isfinite(number) or number < minimum:   #NaN、无穷大、0或负数都不能用于sleep/计时
        log_print('Invalid ' + key + ' value ' + repr(value) + ' (minimum ' + str(minimum) + '), using default ' + str(default))
        return default
    return int(number) if number.is_integer() else number

#数值配置兜底：0或非数字会让主循环忙轮询、超时线程立即重启（只改内存，不写盘）
for _key, _default, _minimum in (
    ('interval', 60, 1),
    ('backup_timeout', 600, 1),
):
    config[_key] = _numeric_config(_key, _default, _minimum)
_config_snapshot = dict(config)   #启动时的配置快照，供精确备份自动关闭时作兜底基底
_config_snapshot['save_log'] = bool(config.get('save_log')) or _save_log_configured   #日志初始化失败只影响本次会话，不能永久写回false
del _key, _default, _minimum



# 根据配置显示或隐藏控制台窗口
console_visible = config.get('show_console_window_at_startup')   #获取控制台窗口初始状态参数
console_window = ctypes.windll.kernel32.GetConsoleWindow()   #获取控制台窗口句柄
if not console_visible:
    ctypes.windll.user32.ShowWindow(console_window, 0)   #隐藏控制台窗口



#初始化变量
SaveAs_method_activated = defaultdict(bool)  # 使用字典记录每个文件是否已激活SaveAs方法
Existed_in_this_session = defaultdict(bool)  # 使用字典记录每个文件是否在本次运行中出现过，让之前会话中已经备份过的文件在程序重启后正常进行第一次备份
accurate_backup_running = False  # 精确备份线程运行标志
#从配置文件读取变量
sleeptime=config.get('interval')   #轮询间隔（默认为60秒）
ppt_save_folder=config.get('ppt_backup_path')   #ppt备份路径
word_save_folder=config.get('word_backup_path')   #word备份路径



if config.get('accurate_backup_enable'):  # 检查精确备份功能是否启用
    source_path = config.get('accurate_backup_source_path')   #获取源文件夹路径
    target_path = config.get('accurate_backup_target_path')   #获取目标文件夹路径
    if not source_path or not target_path:   #如果精确备份功能开启但源路径为空或目标路径为空，则当前会话禁用精确备份功能
        log_print("Accurate backup disabled for this session, source path or target path for accurate backup is empty, please provide valid paths in the configuration file")
        config['accurate_backup_enable'] = False   #当前会话禁用（不修改配置文件）



# 超时装饰器函数 - 主线程执行函数，子线程计时
def timeout(seconds, config_key=None):
    def decorator(func):
        def wrapper(*args, **kwargs):
            timeout_value = seconds
            if config_key:
                timeout_value = _numeric_config(config_key, seconds, 1)   #非法值、0或负数回退默认值
            
            finished = [False]   #函数是否已结束（正常返回或抛出异常）
            state_lock = threading.Lock()   #保护finished，避免函数返回与计时器到期同时判断

            def timer_fired():
                with state_lock:   #与wrapper的finally互斥
                    if finished[0]:   #函数已在计时器到期前结束，无需重启
                        return
                    finished[0] = True   #标记超时发生
                # 先打印超时信息（此时日志文件还未关闭）
                log_print(f"Function {func.__name__} exceeded timeout of {timeout_value} seconds, restarting program")
                # 关闭日志文件，解除占用
                config['save_log'] = False   #先停写，避免其他线程向已关闭的文件写入
                if 'log_file' in globals():
                    try:
                        log_file.flush()
                        log_file.close()
                        # 注意：关闭后不要再调用 log_print
                    except:
                        pass
                # 启动新实例
                try:
                    # 获取当前运行的可执行文件路径
                    # sys.argv[0] 在打包为exe后指向实际的exe文件
                    current_exe = sys.argv[0]
                    if not os.path.isabs(current_exe):
                        current_exe = os.path.abspath(current_exe)

                    # 启动新实例
                    subprocess.Popen([current_exe, '--restarted'])   #告知新进程等待旧实例释放互斥体
                    time.sleep(1)  # 给新进程启动时间
                except Exception:   #启动失败，回退到用当前解释器执行脚本
                    try:
                        # 尝试使用__file__（适用于未打包的情况）
                        script_path = os.path.abspath(__file__)
                        subprocess.Popen([sys.executable, script_path, '--restarted'])
                        time.sleep(1)
                    except:
                        pass
                # 强制退出
                os._exit(1)
            
            # 启动一次性计时器：函数返回时cancel，避免每轮留下睡满超时时间的线程
            timer = threading.Timer(timeout_value, timer_fired)
            timer.daemon = True  # 守护线程，主线程退出时自动退出
            timer.start()
            
            try:
                # 执行实际函数
                return func(*args, **kwargs)
            except Exception as e:
                log_print(f"Error in {func.__name__}: {str(e)}")
                return None
            finally:
                with state_lock:   #标记函数已结束，计时器到期后直接返回
                    finished[0] = True
                timer.cancel()   #取消尚未到期的计时器并唤醒其内部等待
        return wrapper
    return decorator

# 计算文件MD5值的函数
def calculate_md5(file_path):  # 计算文件的MD5值
    hash_md5 = hashlib.md5()
    try:
        # 使用更大的块大小以提高性能
        with open(file_path, "rb") as f:
            for chunk in iter(lambda: f.read(1024 * 1024), b""):  # 使用1MB的块大小
                hash_md5.update(chunk)
        return hash_md5.hexdigest()
    except Exception as e:
        log_print('Error calculating MD5 for ' + file_path + ': ' + str(e))
        return None

# 辅助函数：检查并移除文件只读属性
def remove_readonly(file_path):
    try:
        if os.path.exists(file_path):
            # 检查文件是否只读
            attrs = os.stat(file_path).st_mode
            # 移除只读属性
            if not (attrs & 0o200):  # 如果是只读的
                os.chmod(file_path, attrs | 0o200)  # 添加写入权限
                log_print('Removed readonly attribute from ' + file_path)
    except Exception as e:
        log_print('Error removing readonly from ' + file_path + ': ' + str(e))

def _backup_open_files(save_folder, app_progid, use_get_object, collection_attr, file_type_label):   #通用备份函数，参数化不同Office应用的差异
    file_collection = None   #提前占位：makedirs或COM连接失败时，异常处理分支不能再引用未定义变量
    try:   #开始异常捕获
        if not os.path.exists(save_folder):   #检查备份目录是否存在
            os.makedirs(save_folder)   #若不存在则创建备份目录（包括所有必要的父目录）
            log_print('Target backup folder not found, created: ' + save_folder + ' successfully')   #打印成功创建备份目录的信息
        
        if use_get_object:   #判断是否使用GetObject方式获取COM对象（WPS用）
            app = win32.GetObject(Class=app_progid)   #使用GetObject获取已运行的Office应用实例
        else:   #使用Dispatch方式（PPT/Word用）
            app = win32.Dispatch(app_progid)   #启动或连接到Office应用实例
        file_collection = getattr(app, collection_attr)   #获取应用中所有打开的文档集合

        any_backup_performed = False   #标记本轮是否有任何备份操作
        
        for target_file in file_collection:   #遍历所有打开的文档
            target_file_path = target_file.FullName   #获取文件的完整路径
            target_file_name = os.path.basename(target_file_path)   #提取文件名
            backup_file_path = os.path.join(save_folder, target_file_name)   #生成备份文件路径

            if os.path.exists(backup_file_path):   #检查备份文件是否已存在
                if SaveAs_method_activated[target_file_name] == True:   #如果SaveAs方法已被激活
                    if os.path.exists(target_file_path):   #源文件重新可读（U盘插回、共享恢复）
                        SaveAs_method_activated[target_file_name] = False   #解除标记，恢复常规MD5比对
                        log_print(target_file_name + ' is accessible again, SaveAs method flag cleared')
                    else:   #源文件仍不可读，继续用SaveAs备份
                        log_print(target_file_name + ' has already existed in ' + save_folder + ', skipped backup (SaveAs method activated)')
                        continue   #跳过此次备份
                
                original_md5 = calculate_md5(target_file_path)   #计算源文件的MD5值
                backup_md5 = calculate_md5(backup_file_path)   #计算备份文件的MD5值
                
                if original_md5 and backup_md5 and original_md5 == backup_md5:   #两个MD5都成功计算且相同
                    log_print(target_file_name + ' has already existed in ' + save_folder + ', skipped backup (MD5 match)')   #打印跳过信息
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

        if not any_backup_performed and len(file_collection) == 0:   #没有可备份文件
            log_print('No ' + file_type_label + ' available now (Normal request)')   #打印无文件信息

    except FileNotFoundError:   #捕获移动存储介质移除导致的文件未找到异常，使用SaveAs方法备份
        if file_collection is None:   #异常发生在读取文档集合之前（例如备份盘不存在）
            log_print('Backup folder or application became unavailable before reading documents, skipped')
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
                
    except Exception as e:   #捕获其他所有异常
        if type(e).__name__ == 'com_error':   #如果是COM错误（无打开的应用实例）
            log_print('No ' + file_type_label + ' available now (' + app_progid.split('.')[0] + ' application not detected)')   #打印应用未检测到信息
        else:   #其他类型的错误
            log_print('Exception: ' + type(e).__name__ + ', request continue')   #打印异常信息并继续


@timeout(seconds=600, config_key='backup_timeout')  # 添加10分钟超时机制
def save_open_ppt_files(ppt_save_folder):   #定义ppt保存函数，参数ppt_save_folder是备份文件的存储路径
    _backup_open_files(
        save_folder=ppt_save_folder,
        app_progid='PowerPoint.Application',
        use_get_object=False,
        collection_attr='Presentations',
        file_type_label='ppt'
    )




@timeout(seconds=600, config_key='backup_timeout')  # 添加10分钟超时机制
def save_open_word_files(word_save_folder):   #定义word保存函数，参数word_save_folder是备份文件的存储路径
    _backup_open_files(
        save_folder=word_save_folder,
        app_progid='Word.Application',
        use_get_object=False,
        collection_attr='Documents',
        file_type_label='doc'
    )




@timeout(seconds=600, config_key='backup_timeout')  # 添加10分钟超时机制
def save_open_WPS_files(ppt_save_folder):   #定义WPS保存函数，参数ppt_save_folder是备份文件的存储路径
    _backup_open_files(
        save_folder=ppt_save_folder,
        app_progid='KWPP.Application',
        use_get_object=True,
        collection_attr='Presentations',
        file_type_label='WPS ppt'
    )




def _is_same_or_subpath(child_path, parent_path):   #判断child是否等于parent或位于parent内部
    try:
        child = os.path.normcase(os.path.realpath(child_path))   #解析相对路径、..和符号链接
        parent = os.path.normcase(os.path.realpath(parent_path))   #Windows下统一大小写
        return os.path.commonpath([child, parent]) == parent   #共同前缀等于parent说明存在包含关系
    except (ValueError, OSError):   #不同盘符、无效路径等无法比较
        return False

def _persist_accurate_backup_disabled(reason=''):   #把精确备份开关永久置为False：运行期唯一的写盘例外
    global _accurate_backup_disabled_persisted
    config['accurate_backup_enable'] = False   #内存中立即生效
    if _accurate_backup_disabled_persisted:   #本次会话已经写过盘
        return
    _accurate_backup_disabled_persisted = True   #标记为已写盘，失败时再复位
    base = None
    try:
        with open(CONFIG_PATH, 'r', encoding='utf-8-sig') as f:   #以磁盘现值为基底，保留用户其它设置
            disk_config = json.load(f)
        if isinstance(disk_config, dict):
            base = disk_config
    except Exception:   #文件被删、被独占占用或已损坏
        base = None
    if base is None:   #读不出磁盘配置
        base = dict(_config_snapshot)   #使用启动时的快照，避免把运行期临时改动写进文件
        log_print('Configuration file is unreadable, falling back to the startup snapshot to persist the change')
    base['accurate_backup_enable'] = False   #只改这一个键，其余键保持原样
    try:
        _write_config_atomic(base)   #原子写回
        _config_snapshot['accurate_backup_enable'] = False
        log_print('Accurate backup disabled permanently in ' + CONFIG_PATH + (' (' + reason + ')' if reason else ''))
    except Exception as e:   #写盘失败（只读目录、磁盘满、文件被占用）
        _accurate_backup_disabled_persisted = False   #复位标志，允许下次再尝试
        log_print('Failed to write accurate_backup_enable=false to ' + CONFIG_PATH + ': ' + str(e) + ', disabled for this session only')

def accurate_backup():   #定义精确备份函数
    global accurate_backup_running
    accurate_backup_running = True
    try:
        source_path = config.get('accurate_backup_source_path')
        target_path = config.get('accurate_backup_target_path')
        if not source_path or not target_path:
            log_print('Accurate backup source or target path is empty, skipped')
            return
        if _is_same_or_subpath(target_path, source_path):   #目标等于源或位于源内部
            log_print('Accurate backup refused: target folder is the same as or inside the source folder, disable for this session')
            config['accurate_backup_enable'] = False   #仅当前会话禁用，避免copytree把正在写入的目标再次当作源复制
            return
        if os.path.exists(source_path):   #检查源文件夹是否存在
            log_print('Start accurate backup from ' + source_path + ' to ' + target_path)   #打印精确备份开始信息
            copy_start_time=datetime.datetime.now()   #记录复制操作开始时间
            shutil.copytree(source_path, target_path, dirs_exist_ok=True)  # 复制源文件夹及其内容到目标文件夹
            copy_end_time=datetime.datetime.now()   #记录复制操作结束时间
            copy_used_time=copy_end_time-copy_start_time  #计算复制所用时间
            log_print(f'Accurate backup completed successfully from {source_path} to {target_path} in {copy_used_time} s')  # 打印精确备份完成信息
            _persist_accurate_backup_disabled('one-shot backup finished, target folder is no longer empty')   #永久关闭，避免对同一目录重复覆盖
        else:
            log_print('Source path for accurate backup does not exist: ' + source_path + ', wait for the next request')  # 打印源文件夹不存在信息，等待下次请求
    except Exception as e:
        log_print('Accurate backup failed: ' + str(e))  # 打印精确备份失败信息
        _persist_accurate_backup_disabled('previous run may have left partial data in the target folder')   #目标可能已被写入半截，同样永久关闭
    finally:
        accurate_backup_running = False





try:
    print('Program initialization completed, entering main loop\n')
except Exception:   #无控制台时忽略
    pass
if config.get('save_log'):
    try:
        log_file.write('Program initialization completed, entering main loop\n\n')
        log_file.flush()   #刷新文件缓冲区，确保日志消息立即写入文件
    except Exception:   #日志写入失败不能阻止主循环启动
        config['save_log'] = False

while True:   #主线程无限循环，防止程序退出
    if config.get('ppt_backup_enable'):   #检查PPT备份功能是否启用
        save_open_ppt_files(ppt_save_folder)   #启动线程
    if config.get('word_backup_enable'):   #检查Word备份功能是否启用
        save_open_word_files(word_save_folder)   #启动线程
    if config.get('wps_backup_enable'):   #检查WPS备份功能是否启用
        save_open_WPS_files(ppt_save_folder)   #启动线程
    if config.get('accurate_backup_enable') and not accurate_backup_running:  # 检查精确备份功能是否启用且未在运行
        backup_thread = threading.Thread(target=accurate_backup)
        backup_thread.daemon = True
        backup_thread.start()
    time.sleep(sleeptime)   #等待指定时间后继续轮询

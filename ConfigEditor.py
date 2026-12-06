import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import os
import copy

class ConfigEditor:
    #数值字段的安全范围：最小值, 最大值, 非法时回退值
    INT_FIELD_LIMITS = {
        "interval": (1, 86400, 60),
        "backup_timeout": (10, 86400, 600),
        "upload_retry_wait": (1, 86400, 30),
        "openlist_init_retry_interval": (1, 86400, 3600),
        "openlist_token_expire_hours": (1, 8760, 48),
        "upload_cache_expire_seconds": (1, 604800, 1800),
    }

    @staticmethod
    def _parse_uint_text(text):   #仅接受ASCII十进制数字：'²'.isdigit()为True但int('²')会抛异常
        if not text or not text.isascii() or not text.isdigit():
            return None
        try:
            return int(text)
        except (TypeError, ValueError):
            return None

    def __init__(self, root):
        self.root = root
        self.root.title("Office Backup Utility Config Editor")
        self.root.geometry("800x400")
        self.root.resizable(True, True)
        # 设置窗口最小尺寸
        self.root.minsize(800, 400)
        
        # 使用系统默认字体
        self.font = None
        
        # 版本配置信息
        self.version_configs = {
            "5.0": {
                "config_file": "OfficebackupSingleConfig.json",
                "cloud_section": "123云盘参数",
                "cloud_params": ["client_id", "client_secret", "access_token", "folder_id"]
            },
            "6.5": {
                "config_file": "OBU6.5.json",
                "cloud_section": "OpenList参数",
                "cloud_params": ["openlist_url", "openlist_auth_mode", "openlist_username", "openlist_password", "openlist_token", "openlist_token_expire_hours", "openlist_target_folder", "openlist_upload_mode"]
            },
            "6.5Core": {
                "config_file": "OBU6.5Core.json",
                "cloud_section": None,
                "cloud_params": []
            }
        }
        
        # 配置数据
        self.config_data = {}
        self.original_config = {}
        self.history = []  # 用于撤销/恢复操作
        self.history_index = -1
        self.runid = 0
        
        # 键名显示模式
        self.key_name_mode = "simple"  # 默认显示简明键名
        self.key_name_button = None
        
        # 创建界面
        self.create_widgets()
        self.create_status_bar()
        
        # 自定义样式
        self.setup_styles()
        
        # 初始隐藏配置界面
        self.status_var.set("请选择版本")
    
    def create_widgets(self):
        # 主框架
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 选项卡控件（放在最顶部）
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        
        # 配置编辑选项卡
        self.config_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.config_frame, text="配置编辑")
        
        # 连通性测试选项卡
        self.test_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.test_frame, text="连通性测试")
        
        # 顶部框架（版本选择和按钮）
        top_frame = ttk.Frame(self.config_frame, padding="10")
        top_frame.pack(fill=tk.X)
        
        # 左侧版本选择区域
        version_frame = ttk.Frame(top_frame)
        version_frame.pack(side=tk.LEFT, padx=5, pady=5, fill=tk.Y)
        
        # 版本选择
        ttk.Label(version_frame, text="版本选择:", font=self.font).pack(side=tk.LEFT, padx=5, fill=tk.Y)
        
        self.version_var = tk.StringVar(value="")
        version_combobox = ttk.Combobox(
            version_frame, 
            textvariable=self.version_var, 
            values=["5.0", "6.5", "6.5Core"],
            state="readonly",
            width=10,
            takefocus=False
        )
        version_combobox.pack(side=tk.LEFT, padx=5, fill=tk.Y)
        version_combobox.bind("<<ComboboxSelected>>", lambda e: self.on_version_change())
        
        # 右侧按钮区域
        button_frame = ttk.Frame(top_frame)
        button_frame.pack(side=tk.RIGHT, padx=5, pady=5, fill=tk.Y)
        
        # 其他按钮
        ttk.Button(button_frame, text="一键启动", command=self.start_program, takefocus=False, width=10).pack(side=tk.RIGHT, padx=5, fill=tk.Y)
        # 键名显示模式切换按钮
        initial_text = "切换到原始键名" if self.key_name_mode == "simple" else "切换到简明键名"
        self.key_name_button = ttk.Button(button_frame, text=initial_text, command=self.toggle_key_name_mode, takefocus=False)
        self.key_name_button.pack(side=tk.RIGHT, padx=5, fill=tk.Y)
        ttk.Button(button_frame, text="重做(下一步)", command=self.redo, takefocus=False).pack(side=tk.RIGHT, padx=5, fill=tk.Y)
        ttk.Button(button_frame, text="撤销(上一步)", command=self.undo, takefocus=False).pack(side=tk.RIGHT, padx=5, fill=tk.Y)
        ttk.Button(button_frame, text="恢复默认配置", command=self.reset_to_default_config, takefocus=False).pack(side=tk.RIGHT, padx=5, fill=tk.Y)
        ttk.Button(button_frame, text="刷新", command=self.refresh_config, takefocus=False).pack(side=tk.RIGHT, padx=5, fill=tk.Y)
        
        # 创建连通性测试界面
        self.create_test_widgets()
        
        # 配置编辑区域
        
        # 创建滚动条
        scrollbar = ttk.Scrollbar(self.config_frame, takefocus=False)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 创建画布用于滚动
        self.canvas = tk.Canvas(self.config_frame, yscrollcommand=scrollbar.set, takefocus=0, highlightthickness=0)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        # 为滚动条设置命令
        scrollbar.config(command=self.canvas.yview)
        
        # 创建配置项容器
        self.config_content = ttk.Frame(self.canvas)
        # 使用fill=tk.X确保配置内容框架宽度随画布自动调整
        self.config_content.pack(fill=tk.BOTH, expand=True)
        
        # 将配置内容框架添加到画布
        self.canvas.create_window((0, 0), window=self.config_content, anchor=tk.NW, tags="content")
        
        # 配置滚动区域和画布宽度调整
        def update_scrollregion(event):
            # 更新滚动区域
            self.canvas.configure(scrollregion=self.canvas.bbox("all"))
            # 更新画布内框架的宽度，使其与画布宽度一致
            self.canvas.itemconfig("content", width=self.canvas.winfo_width())
        
        self.config_content.bind("<Configure>", update_scrollregion)
        # 监听画布大小变化
        self.canvas.bind("<Configure>", update_scrollregion)
        
        # 为画布添加鼠标滚轮事件，实现滚动功能
        def on_mouse_wheel(event):
            # 根据鼠标滚轮的方向调整滚动位置
            # 使用不同的滚动单位，使滚动更流畅
            scroll_amount = int(-event.delta / 120)
            self.canvas.yview_scroll(scroll_amount, "units")
            # 打印调试信息
            #print(f"Mouse wheel delta: {event.delta}, scroll amount: {scroll_amount}")
            # 防止事件冒泡，确保事件只被处理一次
            return "break"
        
        # 绑定鼠标滚轮事件到画布
        self.canvas.bind("<MouseWheel>", on_mouse_wheel)
        
        # 为配置内容框架添加鼠标滚轮事件，确保在框架上滚动也能生效
        self.config_content.bind("<MouseWheel>", on_mouse_wheel)
        
        # 为所有分组框架也添加鼠标滚轮事件
        def bind_wheel_events():
            # 延迟绑定，确保所有控件都已创建
            def bind_recursive(widget):
                for child in widget.winfo_children():
                    if isinstance(child, (ttk.Frame, ttk.LabelFrame)):
                        # 为框架绑定鼠标滚轮事件
                        child.bind("<MouseWheel>", on_mouse_wheel)
                        # 递归处理子控件
                        bind_recursive(child)
            
            self.root.after(100, lambda: bind_recursive(self.config_content))
        
        # 绑定滚轮事件
        self.bind_wheel_events = bind_wheel_events
        
        # 为所有框架添加点击事件，当点击空白处时移除焦点
        def on_frame_click(event):
            # 检查点击的是否是框架本身（即空白处）
            if isinstance(event.widget, (ttk.Frame, ttk.LabelFrame)):
                # 直接使用root窗口获取焦点，这样可以移除所有控件的焦点
                self.root.focus_set()
                # 打印调试信息
                #print(f"Clicked on {event.widget}, removing focus")
        
        # 为所有框架绑定点击事件
        def bind_frame_click_events():
            # 延迟绑定，确保所有控件都已创建
            def bind_recursive(widget):
                for child in widget.winfo_children():
                    if isinstance(child, (ttk.Frame, ttk.LabelFrame)):
                        # 为框架绑定点击事件
                        child.bind("<Button-1>", on_frame_click)
                        # 递归处理子控件
                        bind_recursive(child)
            
            self.root.after(100, lambda: bind_recursive(self.config_content))
        
        # 绑定框架点击事件
        self.bind_frame_click_events = bind_frame_click_events
        
        # 为所有输入控件绑定焦点事件，确保焦点停留在输入控件上
        def bind_focus_events():
            # 延迟绑定，确保所有控件都已创建
            self.root.after(100, lambda: self._bind_focus_events_recursive(self.config_content))
        
        self.bind_focus_events = bind_focus_events
    
    def create_test_widgets(self):
        """创建连通性测试界面"""
        # 主测试框架
        test_main_frame = ttk.Frame(self.test_frame, padding="10")
        test_main_frame.pack(fill=tk.BOTH, expand=True)
        
        # COM 接口测试板块
        com_test_frame = ttk.LabelFrame(test_main_frame, text="COM 接口测试", padding="10")
        com_test_frame.pack(fill=tk.X, padx=5, pady=5)
        
        # COM 测试按钮
        ttk.Button(com_test_frame, text="测试 COM 接口", command=self.test_com_interfaces, takefocus=False).pack(side=tk.LEFT, padx=5, pady=5)
        
        # COM 测试结果显示区域
        self.com_test_results_frame = ttk.Frame(com_test_frame)
        self.com_test_results_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 初始显示等待测试状态
        self.ppt_label = ttk.Label(self.com_test_results_frame, text="PowerPoint: 等待测试")
        self.ppt_label.pack(anchor=tk.W, padx=5, pady=2)
        
        self.word_label = ttk.Label(self.com_test_results_frame, text="Word: 等待测试")
        self.word_label.pack(anchor=tk.W, padx=5, pady=2)
        
        self.wps_label = ttk.Label(self.com_test_results_frame, text="WPS: 等待测试")
        self.wps_label.pack(anchor=tk.W, padx=5, pady=2)
        
        # 连通性测试板块
        conn_test_frame = ttk.LabelFrame(test_main_frame, text="网络存储连通性测试", padding="10")
        conn_test_frame.pack(fill=tk.X, padx=5, pady=5)
        
        # 左侧控件容器
        left_frame = ttk.Frame(conn_test_frame)
        left_frame.pack(side=tk.LEFT, padx=5, pady=5, fill=tk.Y)
        
        # 版本选择
        version_frame = ttk.Frame(left_frame)
        version_frame.pack(pady=2, fill=tk.X)
        ttk.Label(version_frame, text="版本选择:", font=self.font).pack(side=tk.LEFT, padx=5, fill=tk.Y)
        
        self.test_version_var = tk.StringVar(value="")
        test_version_combobox = ttk.Combobox(
            version_frame, 
            textvariable=self.test_version_var, 
            values=["5.0", "6.5"],
            state="readonly",
            width=10,
            takefocus=False
        )
        test_version_combobox.pack(side=tk.LEFT, padx=5, fill=tk.Y)
        
        # 连通性测试按钮
        ttk.Button(left_frame, text="测试云盘连通性", command=self.test_cloud_connection, takefocus=False).pack(pady=5, fill=tk.X)
        
        # 连通性测试结果显示区域
        self.conn_test_results_frame = ttk.Frame(conn_test_frame)
        self.conn_test_results_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
    
    def test_com_interfaces(self):
        """测试 COM 接口"""
        # 记录开始时间
        import time
        start_time = time.time()
        
        # 清空结果显示
        for widget in self.com_test_results_frame.winfo_children():
            widget.destroy()
        
        # 测试 PowerPoint
        try:
            import win32com.client
            powerpoint = win32com.client.Dispatch("PowerPoint.Application")
            if powerpoint.Visible:
                presentations = powerpoint.Presentations
                if presentations.Count > 0:
                    # 找到文件，显示绿色
                    ppt_frame = ttk.LabelFrame(self.com_test_results_frame, text="PowerPoint: 已打开")
                    ppt_frame.pack(fill=tk.X, padx=5, pady=2)
                    for i in range(1, presentations.Count + 1):
                        presentation = presentations(i)
                        ttk.Label(ppt_frame, text=f"  - {presentation.Name}", foreground="green").pack(anchor=tk.W, padx=10, pady=1)
                else:
                    # 已打开但无文件，显示绿色
                    ttk.Label(self.com_test_results_frame, text="PowerPoint: 已打开，但无文件", foreground="green").pack(anchor=tk.W, padx=5, pady=2)
            else:
                # 未打开，显示红色
                ttk.Label(self.com_test_results_frame, text="PowerPoint: 未打开", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
        except Exception as e:
            # 错误，显示红色
            ttk.Label(self.com_test_results_frame, text=f"PowerPoint: 错误 - {str(e)}", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
        
        # 测试 Word
        try:
            import win32com.client
            word = win32com.client.Dispatch("Word.Application")
            if word.Visible:
                documents = word.Documents
                if documents.Count > 0:
                    # 找到文件，显示绿色
                    word_frame = ttk.LabelFrame(self.com_test_results_frame, text="Word: 已打开")
                    word_frame.pack(fill=tk.X, padx=5, pady=2)
                    for i in range(1, documents.Count + 1):
                        document = documents(i)
                        ttk.Label(word_frame, text=f"  - {document.Name}", foreground="green").pack(anchor=tk.W, padx=10, pady=1)
                else:
                    # 已打开但无文件，显示绿色
                    ttk.Label(self.com_test_results_frame, text="Word: 已打开，但无文件", foreground="green").pack(anchor=tk.W, padx=5, pady=2)
            else:
                # 未打开，显示红色
                ttk.Label(self.com_test_results_frame, text="Word: 未打开", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
        except Exception as e:
            # 错误，显示红色
            ttk.Label(self.com_test_results_frame, text=f"Word: 错误 - {str(e)}", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
        
        # 测试 WPS
        try:
            import win32com.client
            wps = win32com.client.GetObject(Class="KWPP.Application")
            presentations = wps.Presentations
            if presentations.Count > 0:
                # 找到文件，显示绿色
                wps_frame = ttk.LabelFrame(self.com_test_results_frame, text="WPS: 已打开")
                wps_frame.pack(fill=tk.X, padx=5, pady=2)
                for i in range(1, presentations.Count + 1):
                    presentation = presentations(i)
                    ttk.Label(wps_frame, text=f"  - {presentation.Name}", foreground="green").pack(anchor=tk.W, padx=10, pady=1)
            else:
                # 已打开但无文件，显示绿色
                ttk.Label(self.com_test_results_frame, text="WPS: 已打开，但无文件", foreground="green").pack(anchor=tk.W, padx=5, pady=2)
        except Exception as e:
            # 未打开或错误，显示红色
            ttk.Label(self.com_test_results_frame, text=f"WPS: 未打开或错误 - {str(e)}", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
        
        # 测试当前配置中的自定义 ProgID
        self.test_custom_progid()

        # 计算测试用时
        end_time = time.time()
        elapsed_time = end_time - start_time
        # 显示测试用时
        ttk.Label(self.com_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
    
    def test_custom_progid(self):
        """按当前版本配置测试自定义 ProgID 的连接与文档集合"""
        if "custom_progid" not in self.config_data:   #5.0等旧版本没有自定义ProgID配置
            ttk.Label(self.com_test_results_frame, text=f"自定义 ProgID: 当前版本（{getattr(self, 'current_version', '未选择')}）不支持", foreground="gray").pack(anchor=tk.W, padx=5, pady=2)
            return

        progid = str(self.config_data.get("custom_progid") or "").strip()   #读取ProgID并去除首尾空白
        if not progid:   #未填写时无需连接
            ttk.Label(self.com_test_results_frame, text="自定义 ProgID: 未配置（custom_progid 为空）", foreground="gray").pack(anchor=tk.W, padx=5, pady=2)
            return

        try:
            import win32com.client   #COM仅在Windows下可用
        except ImportError:
            ttk.Label(self.com_test_results_frame, text="自定义 ProgID: 当前系统不支持 COM（仅 Windows 可用）", foreground="gray").pack(anchor=tk.W, padx=5, pady=2)
            return

        mode = str(self.config_data.get("custom_com_access_mode") or "auto").strip().lower()   #获取方式
        if mode == "getobject":   #仅连接已运行的实例
            use_get_object = True
        elif mode == "dispatch":   #由COM启动应用或连接现有实例
            use_get_object = False
        else:   #auto或无法识别的值，与主程序保持一致
            use_get_object = None

        collection_name = str(self.config_data.get("custom_collection_attr") or "auto").strip()   #集合属性名
        collection_attr = None if collection_name.lower() in ("", "auto") else collection_name   #None表示自动探测

        # 获取COM对象
        try:
            if use_get_object is None:   #auto：先连已运行实例，失败再启动
                try:
                    app = win32com.client.GetObject(Class=progid)
                    access_note = "auto → GetObject"
                except Exception:
                    app = win32com.client.Dispatch(progid)
                    access_note = "auto → Dispatch"
            elif use_get_object:   #仅GetObject
                app = win32com.client.GetObject(Class=progid)
                access_note = "GetObject"
            else:   #仅Dispatch
                app = win32com.client.Dispatch(progid)
                access_note = "Dispatch"
        except Exception as e:
            hint = ""
            if use_get_object:   #GetObject失败通常是应用未运行
                hint = "；若应用尚未打开，请把获取方式改为 auto 或 dispatch"
            ttk.Label(self.com_test_results_frame, text=f"自定义 ProgID: 连接失败 - {str(e)}{hint}", foreground="red", wraplength=720, justify=tk.LEFT).pack(anchor=tk.W, padx=5, pady=2)
            return

        # 获取文档集合
        try:
            if collection_attr is None:   #自动探测Presentations / Documents
                detected_attr = None
                detected_collection = None
                for attr in ("Presentations", "Documents"):
                    try:
                        candidate = getattr(app, attr)
                        _ = candidate.Count   #访问Count确认集合真实可用
                        detected_attr = attr
                        detected_collection = candidate
                        break
                    except Exception:
                        continue
                if detected_attr is None:
                    ttk.Label(self.com_test_results_frame, text=f"自定义 ProgID: 已连接（{progid}，{access_note}），但未找到 Presentations / Documents 集合，请手动填写 custom_collection_attr", foreground="orange", wraplength=720, justify=tk.LEFT).pack(anchor=tk.W, padx=5, pady=2)
                    return
                collection_attr = detected_attr
                file_collection = detected_collection
            else:   #使用手动填写的集合属性
                file_collection = getattr(app, collection_attr)
                _ = file_collection.Count
        except Exception as e:
            ttk.Label(self.com_test_results_frame, text=f"自定义 ProgID: 已连接（{progid}，{access_note}），但集合 {collection_attr} 不可用 - {str(e)}，请检查 custom_collection_attr", foreground="red", wraplength=720, justify=tk.LEFT).pack(anchor=tk.W, padx=5, pady=2)
            return

        # 显示连接结果与打开的文档
        try:
            file_count = file_collection.Count
        except Exception:
            file_count = 0
        status_suffix = "" if self.config_data.get("custom_backup_enable") else "（该功能当前未启用）"
        title = f"自定义 ProgID: 已连接（{progid}，{access_note}，集合 {collection_attr}）{status_suffix}"
        if file_count > 0:
            custom_frame = ttk.LabelFrame(self.com_test_results_frame, text=title)
            custom_frame.pack(fill=tk.X, padx=5, pady=2)
            for i in range(1, file_count + 1):
                try:
                    file_name = file_collection(i).Name
                except Exception as e:
                    file_name = f"<读取失败: {e}>"
                ttk.Label(custom_frame, text=f"  - {file_name}", foreground="green").pack(anchor=tk.W, padx=10, pady=1)
        else:
            ttk.Label(self.com_test_results_frame, text=title + "，但无打开的文档", foreground="green").pack(anchor=tk.W, padx=5, pady=2)

    def test_cloud_connection(self):
        """测试云盘连通性"""
        import threading
        import time
        start_time = time.time()
        
        # 清空结果显示
        for widget in self.conn_test_results_frame.winfo_children():
            widget.destroy()
        
        # 先显示正在测试的提示
        ttk.Label(self.conn_test_results_frame, text="正在测试连通性...", foreground="blue").pack(anchor=tk.W, padx=5, pady=2)
        
        # 获取当前选择的版本
        version = self.test_version_var.get()
        if not version:
            def show_no_version():
                for widget in self.conn_test_results_frame.winfo_children():
                    widget.destroy()
                ttk.Label(self.conn_test_results_frame, text="请先选择版本", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
                elapsed_time = time.time() - start_time
                ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
            self.root.after(0, show_no_version)
            return
        
        # 加载配置文件
        try:
            config_file = self.version_configs[version]["config_file"]
            if os.path.exists(config_file):
                with open(config_file, 'r', encoding='utf-8-sig') as f:   #兼容记事本写入的BOM
                    config = json.load(f)
                if not isinstance(config, dict):   #顶层必须是对象
                    raise ValueError('配置文件根节点必须是JSON对象')
            else:
                def show_no_config():
                    for widget in self.conn_test_results_frame.winfo_children():
                        widget.destroy()
                    ttk.Label(self.conn_test_results_frame, text=f"配置文件 {config_file} 不存在", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
                    elapsed_time = time.time() - start_time
                    ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                self.root.after(0, show_no_config)
                return
        except Exception as e:
            error_detail = str(e)   #在except块内先取出异常文本，闭包延迟到主线程执行时e已被Python删除
            def show_load_error():
                for widget in self.conn_test_results_frame.winfo_children():
                    widget.destroy()
                ttk.Label(self.conn_test_results_frame, text=f"加载配置文件失败: {error_detail}", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
                elapsed_time = time.time() - start_time
                ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
            self.root.after(0, show_load_error)
            return
        
        # 在后台线程中执行测试
        def run_test_in_thread():
            
            # 测试 123 云盘 (版本 5.0)
            if version == "5.0":
                client_id = config.get("client_id")
                client_secret = config.get("client_secret")
                access_token = config.get("access_token")
                
                if not client_id or not client_secret or not access_token:
                    def show_incomplete_params():
                        for widget in self.conn_test_results_frame.winfo_children():
                            widget.destroy()
                        ttk.Label(self.conn_test_results_frame, text="123云盘参数不完整", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
                        elapsed_time = time.time() - start_time
                        ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                    self.root.after(0, show_incomplete_params)
                else:
                    # 测试 123 云盘连通性
                    try:
                        import requests
                        url = "https://open.123pan.com/api/v1/file/list"
                        headers = {"Authorization": f"Bearer {access_token}"}
                        response = requests.get(url, headers=headers, timeout=10)
                        
                        def show_success():
                            for widget in self.conn_test_results_frame.winfo_children():
                                widget.destroy()
                            result_frame = ttk.LabelFrame(self.conn_test_results_frame, text="123云盘: 连通性测试成功")
                            result_frame.pack(fill=tk.X, padx=5, pady=2)
                            ttk.Label(result_frame, text=f"  Client ID: {client_id}").pack(anchor=tk.W, padx=10, pady=1)
                            ttk.Label(result_frame, text="  测试状态: 成功").pack(anchor=tk.W, padx=10, pady=1)
                            ttk.Label(result_frame, text=f"  响应状态码: {response.status_code}").pack(anchor=tk.W, padx=10, pady=1)
                            elapsed_time = time.time() - start_time
                            ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                        
                        def show_failure():
                            for widget in self.conn_test_results_frame.winfo_children():
                                widget.destroy()
                            ttk.Label(self.conn_test_results_frame, text=f"123云盘: 连通性测试失败 - {response.status_code}", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
                            elapsed_time = time.time() - start_time
                            ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                        
                        self.root.after(0, show_success if response.status_code == 200 else show_failure)
                    except Exception as e:
                        error_detail = str(e)   #同上：先固化异常文本，供主线程回调使用
                        def show_error():
                            for widget in self.conn_test_results_frame.winfo_children():
                                widget.destroy()
                            ttk.Label(self.conn_test_results_frame, text=f"123云盘: 连通性测试错误 - {error_detail}", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
                            elapsed_time = time.time() - start_time
                            ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                        self.root.after(0, show_error)
            
            # 测试 OpenList (版本 6.5)
            elif version == "6.5":
                openlist_url = config.get("openlist_url")
                if openlist_url:
                    openlist_url = openlist_url.rstrip('/')
                openlist_auth_mode = str(config.get("openlist_auth_mode") or "password").strip().lower()
                if openlist_auth_mode not in ("password", "token"):
                    openlist_auth_mode = "password"
                openlist_username = config.get("openlist_username")
                openlist_password = config.get("openlist_password")
                openlist_token = str(config.get("openlist_token") or "").strip()
                openlist_target_folder = config.get("openlist_target_folder", "/")
                if openlist_target_folder:
                    openlist_target_folder = openlist_target_folder.rstrip('/')
                    if not openlist_target_folder.startswith('/'):
                        openlist_target_folder = '/' + openlist_target_folder
                if not openlist_target_folder or openlist_target_folder == '':
                    openlist_target_folder = '/'
                
                # 按登录方式检查必填项：令牌方式不要求用户名
                has_credentials = openlist_username if openlist_auth_mode == "password" else openlist_token
                if not openlist_url or not has_credentials:
                    def show_incomplete_params():
                        for widget in self.conn_test_results_frame.winfo_children():
                            widget.destroy()
                        ttk.Label(self.conn_test_results_frame, text="OpenList参数不完整", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
                        elapsed_time = time.time() - start_time
                        ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                    self.root.after(0, show_incomplete_params)
                else:
                    # 测试 OpenList 连通性
                    try:
                        from alist import AListAsync, AListUser
                        import asyncio
                        import tempfile
                        import os as os_module
                        
                        # 先显示登录成功信息
                        result_frame = None
                        def show_login_success():
                            nonlocal result_frame
                            for widget in self.conn_test_results_frame.winfo_children():
                                widget.destroy()
                            result_frame = ttk.LabelFrame(self.conn_test_results_frame, text="OpenList: 登录测试成功")
                            result_frame.pack(fill=tk.X, padx=5, pady=2)
                            ttk.Label(result_frame, text=f"  服务器 URL: {openlist_url}").pack(anchor=tk.W, padx=10, pady=1)
                            account_label = f"  用户名: {openlist_username}" if openlist_auth_mode == "password" else "  登录方式: 长效令牌"
                            ttk.Label(result_frame, text=account_label).pack(anchor=tk.W, padx=10, pady=1)
                            ttk.Label(result_frame, text="  上传测试进行中...", foreground="blue").pack(anchor=tk.W, padx=10, pady=1)
                        
                        # 更新上传测试结果
                        def update_upload_result(result_data):
                            if not result_frame:
                                # 上传测试可能比登录回调更早完成，此时结果框还没建好，先补建一次
                                show_login_success()
                            
                            # 移除之前的"上传测试进行中..."标签
                            for widget in result_frame.winfo_children():
                                if widget.cget("text") == "  上传测试进行中...":
                                    widget.destroy()
                                    break
                            
                            # 添加新的上传测试结果
                            if result_data['upload_success']:
                                if result_data['delete_success']:
                                    ttk.Label(result_frame, text="  上传/删除测试: 成功", foreground="green").pack(anchor=tk.W, padx=10, pady=1)
                                else:
                                    ttk.Label(result_frame, text=f"  上传测试: 成功 (删除失败: {result_data['delete_error']})", foreground="orange").pack(anchor=tk.W, padx=10, pady=1)
                            else:
                                if result_data['upload_error']:
                                    ttk.Label(result_frame, text=f"  上传测试: 错误 - {result_data['upload_error']}", foreground="red").pack(anchor=tk.W, padx=10, pady=1)
                                else:
                                    ttk.Label(result_frame, text="  上传测试: 失败", foreground="red").pack(anchor=tk.W, padx=10, pady=1)
                            
                            # 添加测试用时
                            elapsed_time = time.time() - start_time
                            ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                        
                        # 异步测试函数
                        async def test_upload_and_delete(client):
                            result_data = {
                                'openlist_url': openlist_url,
                                'username': openlist_username,
                                'upload_success': False,
                                'delete_success': False,
                                'upload_error': None,
                                'delete_error': None
                            }
                            
                            # 创建测试文件
                            test_file_name = ".obu_connectivity_test.tmp"
                            test_file_path = os_module.path.join(tempfile.gettempdir(), test_file_name)
                            with open(test_file_path, 'w') as f:
                                f.write("Office Backup Utility Connectivity Test File\n")
                                f.write(f"Test Time: {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
                            
                            if openlist_target_folder == '/':
                                target_file_path = '/' + test_file_name
                            else:
                                target_file_path = openlist_target_folder + '/' + test_file_name
                            
                            client.headers['Overwrite'] = 'true'   #上次测试中断可能残留同名文件，显式覆盖
                            try:
                                result_data['upload_success'] = await client.upload(target_file_path, test_file_path)
                                if result_data['upload_success']:
                                    try:
                                        await client.remove(target_file_path)
                                        result_data['delete_success'] = True
                                    except Exception as delete_error:
                                        result_data['delete_error'] = str(delete_error)
                            except Exception as upload_error:
                                result_data['upload_error'] = str(upload_error)
                            finally:
                                client.headers.pop('Overwrite', None)   #不要把这个头带到后续请求
                            
                            # 删除本地临时文件
                            try:
                                os_module.remove(test_file_path)
                            except Exception:
                                pass
                            
                            return result_data
                        
                        # 运行异步测试并更新结果
                        def run_async_test():
                            # 先登录（或装载长效令牌）
                            loop = asyncio.new_event_loop()
                            asyncio.set_event_loop(loop)
                            try:
                                client = AListAsync(openlist_url)
                                if openlist_auth_mode == "token":
                                    client.token = openlist_token   #长效令牌直接用于Authorization，不调用登录接口
                                    client.headers["Authorization"] = openlist_token
                                else:
                                    user = AListUser(openlist_username, openlist_password)
                                    loop.run_until_complete(client.login(user))   #登录失败会抛异常，由外层except捕获
                                
                                # 显示登录成功信息
                                self.root.after(0, show_login_success)
                                
                                # 运行上传测试
                                result_data = loop.run_until_complete(test_upload_and_delete(client))
                                self.root.after(0, lambda: update_upload_result(result_data))
                            except Exception as e:
                                error_detail = str(e)   #先固化异常文本，闭包延迟到主线程执行时 e 已被删除
                                def show_test_error():
                                    for widget in self.conn_test_results_frame.winfo_children():
                                        widget.destroy()
                                    ttk.Label(self.conn_test_results_frame, text=f"OpenList: 登录或测试失败 - {error_detail}", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
                                    elapsed_time = time.time() - start_time
                                    ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                                self.root.after(0, show_test_error)
                            finally:
                                loop.close()
                        
                        threading.Thread(target=run_async_test, daemon=True).start()
                        
                    except Exception as e:
                        error_detail = str(e)   #同上：先固化异常文本，供主线程回调使用
                        import traceback
                        traceback.print_exc()   #此处仍在except块内，能打印真实调用栈
                        def show_openlist_error():
                            for widget in self.conn_test_results_frame.winfo_children():
                                widget.destroy()
                            ttk.Label(self.conn_test_results_frame, text=f"OpenList: 连通性测试错误 - {error_detail}", foreground="red").pack(anchor=tk.W, padx=5, pady=2)
                            elapsed_time = time.time() - start_time
                            ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                        self.root.after(0, show_openlist_error)

            else:   #6.5Core 及未知版本没有云盘上传功能，避免界面停在“正在测试”
                def show_unsupported():
                    for widget in self.conn_test_results_frame.winfo_children():
                        widget.destroy()
                    ttk.Label(self.conn_test_results_frame, text=f"{version} 版本没有云盘上传功能", foreground="orange").pack(anchor=tk.W, padx=5, pady=2)
                    elapsed_time = time.time() - start_time
                    ttk.Label(self.conn_test_results_frame, text=f"测试用时: {elapsed_time:.3f} 秒").pack(anchor=tk.W, padx=5, pady=5)
                self.root.after(0, show_unsupported)
        
        # 启动后台线程
        thread = threading.Thread(target=run_test_in_thread, daemon=True)
        thread.start()
    
    def on_version_change(self):
        new_version = self.version_var.get()
        if new_version:
            self.current_version = new_version
            # 显示配置界面
            self.load_config()
            self.status_var.set(f"已加载版本 {new_version} 的配置文件")
        else:
            # 隐藏配置界面
            self.status_var.set("请选择版本")
    
    def refresh_config(self):
        if not hasattr(self, 'current_version') or not self.current_version:
            messagebox.showinfo("提示", "请先选择版本")
            return
        
        self.load_config()
        self.status_var.set(f"已刷新版本 {self.current_version} 的配置文件")
    
    def create_status_bar(self):
        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
    
    def setup_styles(self):
        style = ttk.Style()
        
        # 绿色按钮样式
        style.configure("Green.TButton", foreground="green")
        
        # 红色按钮样式
        style.configure("Red.TButton", foreground="red")
        
        # 选项卡样式
        style.configure("TNotebook.Tab", padding=(10, 1))
    

    
    def load_config(self):
        config_file = self.version_configs[self.current_version]["config_file"]
        
        try:
            config_changed = False
            default_config = self.get_default_config()
            if os.path.exists(config_file):
                with open(config_file, 'r', encoding='utf-8-sig') as f:   #兼容记事本写入的BOM
                    loaded_config = json.load(f)
                if not isinstance(loaded_config, dict):   #顶层必须是对象，否则后续按键遍历会崩溃
                    raise ValueError('配置文件根节点必须是JSON对象')
                
                # 只保留当前版本默认配置中存在的键，过滤掉旧版本的键
                self.config_data = {}
                for key in default_config.keys():
                    if key in loaded_config:
                        self.config_data[key] = loaded_config[key]
                    else:
                        self.config_data[key] = default_config[key]
                        config_changed = True
                
                # 检查是否有缺失的配置项
                for key, value in default_config.items():
                    if key not in self.config_data:
                        self.config_data[key] = value
                        config_changed = True
                
                # 检查是否有被过滤掉的旧版本键
                removed_keys = [key for key in loaded_config.keys() if key not in default_config]
                if removed_keys:
                    config_changed = True
                
                if config_changed:
                    # 保存补全后的配置（已过滤旧版本键）
                    self.save_config_to_file(self.config_data, config_file)
                    if removed_keys:
                        self.status_var.set(f"配置文件已更新，过滤了 {len(removed_keys)} 个旧版本配置项")
                    else:
                        self.status_var.set(f"配置文件已更新，新增了缺失的配置项: {config_file}")
                else:
                    self.status_var.set(f"成功加载配置文件: {config_file}")
            else:
                # 如果文件不存在，使用默认配置
                self.config_data = self.get_default_config()
                # 保存默认配置到文件
                self.save_config_to_file(self.config_data, config_file)
                self.status_var.set(f"未找到配置文件，已创建默认配置: {config_file}")
            
            # 保存原始配置用于比较
            self.original_config = copy.deepcopy(self.config_data)
            # 重置历史记录
            self.history = [copy.deepcopy(self.config_data)]
            self.history_index = 0
            
            # 更新配置界面
            self.update_config_ui()
            
        except Exception as e:
            messagebox.showerror("错误", f"加载配置文件失败: {str(e)}")
            self.status_var.set("加载配置失败")
    
    def get_default_config(self):
        # 根据版本返回默认配置
        if self.current_version == "5.0":
            return {
                "ppt_backup_path": "C:\\Officebackup\\pptbackup",
                "word_backup_path": "C:\\Officebackup\\wordbackup",
                "interval": 60,
                "max_skipping_time": 15,
                "ppt_backup_enable": True,
                "word_backup_enable": True,
                "wps_backup_enable": True,
                "upload_to_123pan_enable": True,
                "client_id": "",
                "client_secret": "",
                "access_token": "",
                "folder_id": 0,
                "accurate_backup_enable": False,
                "accurate_backup_source_path": "",
                "accurate_backup_target_path": "",
                "show_console_window_at_startup": False,
                "save_log": True
            }
        elif self.current_version == "6.5":
            return {
                "ppt_backup_path": "C:\\Officebackup\\pptbackup",
                "word_backup_path": "C:\\Officebackup\\wordbackup",
                "custom_backup_path": "C:\\Officebackup\\custombackup",
                "interval": 60,
                "ppt_backup_enable": True,
                "word_backup_enable": True,
                "wps_backup_enable": True,
                "custom_backup_enable": False,
                "custom_progid": "",
                "custom_com_access_mode": "auto",
                "custom_collection_attr": "auto",
                "upload_to_openlist_enable": True,
                "openlist_url": "",
                "openlist_auth_mode": "password",
                "openlist_username": "",
                "openlist_password": "",
                "openlist_token": "",
                "openlist_token_expire_hours": 48,
                "openlist_target_folder": "",
                "openlist_upload_mode": "standard",
                "openlist_init_retry_enable": True,
                "openlist_init_retry_interval": 3600,
                "accurate_backup_enable": False,
                "accurate_backup_source_path": "",
                "accurate_backup_target_path": "",
                "hide_tray_icon": False,
                "show_console_window_at_startup": False,
                "save_log": True,
                "archive_previous_log": True,
                "log_abnormal_upload": False,
                "backup_timeout": 600,
                "upload_retry_wait": 30,
                "upload_max_retries": "",
                "upload_cache_expire_seconds": 1800
            }
        elif self.current_version == "6.5Core":
            return {
                "ppt_backup_path": "C:\\Officebackup\\pptbackup",
                "word_backup_path": "C:\\Officebackup\\wordbackup",
                "interval": 60,
                "ppt_backup_enable": True,
                "word_backup_enable": True,
                "wps_backup_enable": True,
                "accurate_backup_enable": False,
                "accurate_backup_source_path": "",
                "accurate_backup_target_path": "",
                "show_console_window_at_startup": True,
                "save_log": True,
                "archive_previous_log": True,
                "backup_timeout": 600
            }
    
    def _bind_focus_events_recursive(self, widget):
        # 递归地为所有输入控件绑定焦点事件
        for child in widget.winfo_children():
            # 检查是否是输入控件
            if isinstance(child, (ttk.Entry, ttk.Checkbutton, ttk.Combobox)):
                # 为输入控件绑定焦点事件，确保焦点停留在控件上
                pass
            elif isinstance(child, ttk.Frame) or isinstance(child, ttk.LabelFrame):
                # 递归处理子框架
                self._bind_focus_events_recursive(child)
    
    def update_config_ui(self):
        # 清空现有配置项
        for widget in self.config_content.winfo_children():
            widget.destroy()
        
        # 创建配置项分组，只包含当前版本默认配置中存在的键
        default_config = self.get_default_config()
        sections = {
            "备份路径": [k for k in ["ppt_backup_path", "word_backup_path"] if k in default_config],
            "时间设置": [k for k in ["interval", "max_skipping_time"] if k in default_config],
            "功能开关": [k for k in ["ppt_backup_enable", "word_backup_enable", "wps_backup_enable"] if k in default_config]
        }
        
        # 添加云盘相关配置（如果适用），只包含当前版本默认配置中存在的键
        cloud_section = self.version_configs[self.current_version]["cloud_section"]
        cloud_params = self.version_configs[self.current_version]["cloud_params"]
        if cloud_section and cloud_params:
            if self.current_version == "5.0" and "upload_to_123pan_enable" in default_config:
                sections["功能开关"].append("upload_to_123pan_enable")
            elif self.current_version == "6.5" and "upload_to_openlist_enable" in default_config:
                sections["功能开关"].append("upload_to_openlist_enable")
            sections[cloud_section] = [k for k in cloud_params if k in default_config]
        
        # 添加自定义ProgID配置（仅当当前版本的默认配置包含这些键时显示）
        sections["自定义 ProgID"] = [k for k in ["custom_backup_enable", "custom_progid", "custom_backup_path", "custom_com_access_mode", "custom_collection_attr"] if k in default_config]

        # 添加其他配置，只包含当前版本默认配置中存在的键
        sections["精确备份"] = [k for k in ["accurate_backup_enable", "accurate_backup_source_path", "accurate_backup_target_path"] if k in default_config]
        
        # 添加控制台和日志设置，只包含当前版本默认配置中存在的键
        if self.current_version == "6.5":
            sections["界面与日志"] = [k for k in ["hide_tray_icon", "show_console_window_at_startup", "save_log", "archive_previous_log", "log_abnormal_upload"] if k in default_config]
        else:
            sections["控制台与日志"] = [k for k in ["show_console_window_at_startup", "save_log", "archive_previous_log"] if k in default_config]
        
        # 添加超时和重试设置，只包含当前版本默认配置中存在的键
        if self.current_version == "6.5":
            sections["超时与重试"] = [k for k in ["backup_timeout", "upload_retry_wait", "upload_max_retries", "upload_cache_expire_seconds", "openlist_init_retry_enable", "openlist_init_retry_interval"] if k in default_config]
        else:
            sections["超时设置"] = [k for k in ["backup_timeout"] if k in default_config]
        
        # 为每个分组创建框架
        for section_name, keys in sections.items():
            section_frame = ttk.LabelFrame(self.config_content, text=section_name, padding="10")
            section_frame.pack(fill=tk.X, padx=5, pady=5)
            
            for key in keys:
                if key in self.config_data:
                    self.create_config_item(section_frame, key)
        
        # 绑定焦点事件，防止画布获得焦点
        self.bind_focus_events()
        # 绑定框架点击事件，实现点击空白处去除焦点的功能
        self.bind_frame_click_events()
        # 绑定滚轮事件，实现滚动功能
        self.bind_wheel_events()
    
    def create_config_item(self, parent, key):
        value = self.config_data[key]
        frame = ttk.Frame(parent)
        frame.pack(fill=tk.X, pady=1)
        
        # 标签
        display_name = self.get_key_display_name(key)
        label = ttk.Label(frame, text=display_name, font=self.font)
        label.pack(side=tk.LEFT, padx=5)
        
        # 根据值类型创建不同的输入控件
        if isinstance(value, bool):
            var = tk.BooleanVar(value=value)
            var.trace_add("write", lambda *args, k=key, v=var: self.on_config_change(k, v.get()))
            ttk.Checkbutton(frame, variable=var, takefocus=False).pack(side=tk.LEFT, padx=5)
        elif isinstance(value, int):
            minimum, maximum, fallback = self.INT_FIELD_LIMITS.get(key, (0, 10 ** 9, value))   #数值字段的安全范围
            var = tk.StringVar(value=str(value))   #原样显示，非法值在失焦时恢复
            state = {'last': value if minimum <= value <= maximum else fallback}   #记录最近一次有效值

            def commit_int(*_args, k=key, v=var, lo=minimum, hi=maximum, st=state):   #只在输入合法时写配置
                number = self._parse_uint_text(v.get())
                if number is None:   #空值或非数字不写盘，避免变成0
                    return
                if number < lo or number > hi:   #越界值不写盘
                    return
                st['last'] = number   #记住最近有效值
                self.on_config_change(k, number)

            def restore_int(event=None, k=key, v=var, lo=minimum, hi=maximum, st=state):   #失焦或回车时校验
                number = self._parse_uint_text(v.get())
                if number is not None and lo <= number <= hi:   #合法值已由trace写入
                    return
                if getattr(self, 'status_var', None) is not None:   #状态栏提示原因
                    self.status_var.set(k + ' 需在 ' + str(lo) + '~' + str(hi) + ' 之间，已恢复为 ' + str(st['last']))
                v.set(str(st['last']))   #恢复最近有效值，trace会以合法值写回

            var.trace_add("write", lambda *args: commit_int())
            vcmd = (self.root.register(lambda s: s == '' or (s.isascii() and s.isdigit())), '%P')   #从输入源头拦截非ASCII数字
            entry = ttk.Entry(frame, textvariable=var, takefocus=False, validate='key', validatecommand=vcmd)
            entry.bind('<FocusOut>', restore_int)
            entry.bind('<Return>', restore_int)
            entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        else:  # 字符串
            var = tk.StringVar(value=str(value))
            var.trace_add("write", lambda *args, k=key, v=var: self.on_config_change(k, v.get()))

            # 为OpenList上传模式提供下拉选择
            if key == "openlist_upload_mode":
                combo = ttk.Combobox(frame, textvariable=var, values=["chunked", "standard"], state="readonly", takefocus=False)
                combo.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
            # OpenList登录方式：账号+密码，或长效令牌
            elif key == "openlist_auth_mode":
                combo = ttk.Combobox(frame, textvariable=var, values=["password", "token"], state="readonly", takefocus=False)
                combo.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
            # 自定义ProgID的获取方式：auto为自动回退，getobject仅连接，dispatch由COM启动
            elif key == "custom_com_access_mode":
                combo = ttk.Combobox(frame, textvariable=var, values=["auto", "getobject", "dispatch"], state="readonly", takefocus=False)
                combo.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
            # 集合属性：auto为自动探测，也可直接输入Presentations、Documents或其它属性名
            elif key == "custom_collection_attr":
                combo = ttk.Combobox(frame, textvariable=var, values=["auto", "Presentations", "Documents"], state="normal", takefocus=False)
                combo.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
            # 为路径类型的配置项添加浏览按钮
            elif "_path" in key:
                entry_frame = ttk.Frame(frame)
                entry_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
                entry = ttk.Entry(entry_frame, textvariable=var, takefocus=False)
                entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
                if key == "accurate_backup_target_path":
                    ttk.Button(entry_frame, text="自动补全", command=lambda v=var: self.auto_complete_target_path(v), takefocus=False).pack(side=tk.LEFT, padx=2)
                ttk.Button(entry_frame, text="浏览...", command=lambda v=var: self.browse_path(v), takefocus=False).pack(side=tk.LEFT, padx=5)
            else:
                entry = ttk.Entry(frame, textvariable=var, takefocus=False)
                entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
    
    def browse_path(self, var):
        path = filedialog.askdirectory()
        if path:
            # 确保路径使用Windows格式的反斜杠
            path = path.replace('/', '\\')
            var.set(path)
    
    def auto_complete_target_path(self, var):
        source_path = self.config_data.get("accurate_backup_source_path", "")
        if not source_path:
            messagebox.showinfo("提示", "请先设置精确备份源路径")
            return
        
        source_path = os.path.normpath(source_path)
        folder_name = os.path.basename(source_path)
        if not folder_name:
            messagebox.showinfo("提示", "无法从源路径提取文件夹名称")
            return
        
        current_target = var.get()
        if not current_target:
            messagebox.showinfo("提示", "请先设置目标路径")
            return
        
        current_target = os.path.normpath(current_target)
        new_target = os.path.join(current_target, folder_name + "-backup")
        new_target = new_target.replace('/', '\\')
        var.set(new_target)
    
    def on_config_change(self, key, value):
        # 只处理当前版本默认配置中存在的键
        default_config = self.get_default_config()
        if key not in default_config:
            return
        
        # 处理路径格式，确保Windows路径在JSON中正确保存
        if "_path" in key and value:
            # 确保路径使用正确的Windows格式
            value = os.path.normpath(value)
        
        self.config_data[key] = value
        
        # 更新历史记录
        self.history = self.history[:self.history_index + 1]
        self.history.append(copy.deepcopy(self.config_data))
        self.history_index += 1
        
        # 限制历史记录长度
        if len(self.history) > 50:
            self.history.pop(0)
            self.history_index -= 1
        
        # 自动保存配置
        self.save_config()
    
    def save_config(self):
        config_file = self.version_configs[self.current_version]["config_file"]
        
        # 保存配置，只保存当前版本默认配置中存在的键
        try:
            default_config = self.get_default_config()
            # 过滤掉旧版本的键
            filtered_config = {k: v for k, v in self.config_data.items() if k in default_config}
            self.save_config_to_file(filtered_config, config_file)
            self.config_data = filtered_config
            self.original_config = copy.deepcopy(self.config_data)
            self.status_var.set(f"配置已保存到: {config_file}")
        except Exception as e:
            messagebox.showerror("错误", f"保存配置失败: {str(e)}")
            self.status_var.set("保存失败")
    
    def save_config_to_file(self, config, file_path):
        tmp_path = file_path + '.tmp'   #先写临时文件，避免断电或崩溃留下半截JSON
        try:
            with open(tmp_path, 'w', encoding='utf-8') as f:
                json.dump(config, f, indent=4, ensure_ascii=False)
                f.flush()   #刷新Python缓冲区
                os.fsync(f.fileno())   #落盘，确保数据真正写入磁盘
            os.replace(tmp_path, file_path)   #同目录原子替换，旧配置要么完整保留、要么被完整替换
        except Exception:   #序列化或写入失败时清理临时文件
            try:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
            except Exception:   #清理失败不掩盖原始异常
                pass
            raise
    
    def undo(self):
        if self.history_index > 0:
            self.history_index -= 1
            self.config_data = copy.deepcopy(self.history[self.history_index])
            self.update_config_ui()
            self.status_var.set("已撤销更改")
            # 自动保存配置
            self.save_config()
    
    def redo(self):
        if self.history_index < len(self.history) - 1:
            self.history_index += 1
            self.config_data = copy.deepcopy(self.history[self.history_index])
            self.update_config_ui()
            self.status_var.set("已恢复更改")
            # 自动保存配置
            self.save_config()

    def reset_to_default_config(self):
        # 确认操作
        if messagebox.askyesno("确认", "确定要恢复默认配置吗？当前配置将被覆盖。"):
            # 先把当前配置添加到历史记录，以便撤销
            self.history = self.history[:self.history_index + 1]
            self.history.append(copy.deepcopy(self.config_data))
            self.history_index = len(self.history) - 1
            if len(self.history) > 50:
                self.history.pop(0)
                self.history_index -= 1

            default_config = self.get_default_config()
            self.config_data = copy.deepcopy(default_config)
            self.save_config()
            self.original_config = copy.deepcopy(self.config_data)
            self.history.append(copy.deepcopy(self.config_data))
            self.history_index = len(self.history) - 1
            if len(self.history) > 50:
                self.history.pop(0)
                self.history_index -= 1
            self.update_config_ui()
            self.status_var.set("已恢复默认配置（可撤销）")
    
    def toggle_key_name_mode(self):
        # 切换键名显示模式
        if self.key_name_mode == "original":
            self.key_name_mode = "simple"
            if self.key_name_button:
                self.key_name_button.config(text="切换到原始键名")
        else:
            self.key_name_mode = "original"
            if self.key_name_button:
                self.key_name_button.config(text="切换到简明键名")
        
        # 更新配置界面
        self.update_config_ui()
        # 显示中文状态
        if self.key_name_mode == "simple":
            self.status_var.set("已切换到简明键名模式")
        else:
            self.status_var.set("已切换到原始键名模式")
    
    def get_key_display_name(self, key):
        # 映射原始键名到中文名称
        key_map = {
            "ppt_backup_path": "PPT备份路径",
            "word_backup_path": "Word备份路径",
            "interval": "轮询间隔(秒)",
            "max_skipping_time": "相同文件最大跳过次数",
            "ppt_backup_enable": "启用PPT备份",
            "word_backup_enable": "启用Word备份",
            "wps_backup_enable": "启用WPS备份",
            "upload_to_123pan_enable": "启用123云盘上传",
            "client_id": "123云盘客户端ID",
            "client_secret": "123云盘客户端密钥",
            "access_token": "123云盘访问令牌",
            "folder_id": "123云盘文件夹ID",
            "upload_to_openlist_enable": "启用OpenList上传",
            "openlist_url": "OpenList服务器地址",
            "openlist_auth_mode": "OpenList登录方式",
            "openlist_username": "OpenList用户名",
            "openlist_password": "OpenList密码",
            "openlist_token": "OpenList长效令牌",
            "openlist_token_expire_hours": "登录令牌有效期(小时)",
            "openlist_target_folder": "OpenList目标文件夹",
            "openlist_upload_mode": "OpenList上传模式",
            "openlist_init_retry_enable": "初始化失败自动重试",
            "openlist_init_retry_interval": "初始化重试间隔(秒)",
            "accurate_backup_enable": "启用精确备份",
            "accurate_backup_source_path": "精确备份源路径",
            "accurate_backup_target_path": "精确备份目标路径",
            "custom_backup_enable": "启用自定义 ProgID",
            "custom_progid": "自定义 ProgID",
            "custom_backup_path": "自定义备份路径",
            "custom_com_access_mode": "获取方式",
            "custom_collection_attr": "集合属性",
            "hide_tray_icon": "隐藏托盘图标",
            "show_console_window_at_startup": "启动时显示控制台",
            "save_log": "保存日志",
            "archive_previous_log": "归档之前的日志",
            "log_abnormal_upload": "记录上传异常文件",
            "backup_timeout": "备份超时时间(秒)",
            "upload_retry_wait": "上传重试等待(秒)",
            "upload_max_retries": "上传最大重试次数",
            "upload_cache_expire_seconds": "远端缓存有效期(秒)"
        }
        
        if self.key_name_mode == "simple" and key in key_map:
            return key_map[key]
        else:
            return key
    
    def start_program(self):
        # 启动对应版本的程序
        version = self.version_var.get()
        if not version:
            messagebox.showerror("错误", "请先选择版本")
            return
        
        # 根据版本确定程序文件
        program_files = {
            "5.0": "OfficebackupSingle5.0",
            "6.5": "Officebackup6.5",
            "6.5Core": "Officebackup6.5Core"
        }
        
        if version in program_files:
            base_name = program_files[version]
            # 优先尝试启动 py 文件
            py_file = f"{base_name}.py"
            if os.path.exists(py_file):
                # 启动 py 文件
                try:
                    import subprocess
                    subprocess.Popen(["python", py_file])
                    self.status_var.set(f"已启动{version}版本程序")
                    messagebox.showinfo("成功", f"已启动{version}版本程序")
                    return
                except Exception as e:
                    messagebox.showerror("错误", f"启动程序失败: {str(e)}")
                    self.status_var.set("启动程序失败")
                    return
            
            # 如果 py 文件不存在，尝试启动 exe 文件
            exe_file = f"{base_name}.exe"
            if os.path.exists(exe_file):
                # 启动 exe 文件
                try:
                    import subprocess
                    subprocess.Popen([exe_file])
                    self.status_var.set(f"已启动{version}版本程序")
                    messagebox.showinfo("成功", f"已启动{version}版本程序")
                except Exception as e:
                    messagebox.showerror("错误", f"启动程序失败: {str(e)}")
                    self.status_var.set("启动程序失败")
            else:
                messagebox.showerror("错误", f"程序文件不存在: {py_file} 或 {exe_file}")
                self.status_var.set("程序文件不存在")
        else:
            messagebox.showerror("错误", "无效的版本")
            self.status_var.set("无效的版本")
    
    def on_exit(self):
        self.root.destroy()

if __name__ == "__main__":
    root = tk.Tk()
    app = ConfigEditor(root)
    root.mainloop()
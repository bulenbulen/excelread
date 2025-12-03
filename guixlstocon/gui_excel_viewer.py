import tkinter as tk
from tkinter import ttk
from tkinter import filedialog
import pandas as pd

class ExcelViewer:
    """
    Excel/CSV数据查看器GUI主类
    
    功能特性：
    1. 支持Excel(xlsx/xls)和CSV文件浏览
    2. 提供列选择和数据搜索功能
    3. 双击查看行详情并支持数据修改
    4. 集成服务器连接等扩展功能
    
    GUI布局结构：
    - 顶部：文件选择栏+状态提示
    - 中部：列选择器+搜索框
    - 底部：左右分栏（数据表格+详情面板）
    """
    def __init__(self, root):
        """
        初始化GUI界面组件
        
        参数：
        root -- Tkinter根窗口对象
        
        组件结构：
        1. 顶部框架：文件选择按钮+路径显示+状态标签
        2. 中部框架：列选择组合框+搜索框
        3. 主内容区：左表格（带滚动条）+右详情面板
        """
        self.root = root
        self.root.title("there there,here here")
        
        # 文件选择框架
        self.frame_top = tk.Frame(root)
        self.btn_open = tk.Button(self.frame_top, text="打开Excel", command=self.open_file)
        self.btn_open.pack(side=tk.LEFT, padx=5)
        
        # 新增新增按钮
        self.btn_insert = tk.Button(self.frame_top, text="新增", command=self.insert_data)
        self.btn_insert.pack(side=tk.LEFT, padx=5)
        
        # 文件路径显示
        self.path_entry = tk.Entry(self.frame_top, width=50, state='readonly', readonlybackground='white')
        self.path_entry.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        # 状态标签移到右侧
        self.lbl_status = tk.Label(self.frame_top, text="未选择文件")
        self.lbl_status.pack(side=tk.RIGHT, padx=10)
        
        self.frame_top.pack(pady=10, fill=tk.X)

        # 列选择框架
        self.frame_mid = tk.Frame(root)
        self.lbl_column = tk.Label(self.frame_mid, text="选择列：")
        self.lbl_column.pack(side=tk.LEFT)
        self.combo_column = ttk.Combobox(self.frame_mid, state="readonly")
        self.combo_column.pack(side=tk.LEFT)
        self.combo_column.bind("<<ComboboxSelected>>", self.show_column_data)
        self.frame_mid.pack(pady=5)

        # 搜索框框架
        self.frame_search = tk.Frame(root)
        self.lbl_search = tk.Label(self.frame_search, text="搜索:")
        self.lbl_search.pack(side=tk.LEFT)
        self.entry_search = tk.Entry(self.frame_search)
        self.entry_search.pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)
        self.lbl_search_status = tk.Label(self.frame_search, text="输入内容实时搜索")
        self.lbl_search_status.pack(side=tk.RIGHT)
        self.frame_search.pack(pady=5, fill=tk.X, padx=10)
        self.entry_search.bind("<KeyRelease>", self.show_column_data)

        # 主内容框架（左右分栏）
        self.frame_main = tk.Frame(root)
        
        # 左侧数据表格框架
        self.frame_left = tk.Frame(self.frame_main)
        self.tree = ttk.Treeview(self.frame_left, show="headings")
        vsb = ttk.Scrollbar(self.frame_left, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(self.frame_left, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.frame_left.pack(side=tk.LEFT, fill="both", expand=True, padx=5)
        
        # 右侧详情面板
        self.frame_right = tk.Frame(self.frame_main)
        
        # 初始化canvas组件
        self.canvas_right = tk.Canvas(self.frame_right, width=300, bg="#f0f0f0")
        
        # 创建关联滚动条
        vsb_right = ttk.Scrollbar(self.frame_right, orient="vertical", command=self.canvas_right.yview)
        hsb_right = ttk.Scrollbar(self.frame_right, orient="horizontal", command=self.canvas_right.xview)
        self.canvas_right.configure(yscrollcommand=vsb_right.set, xscrollcommand=hsb_right.set)
        
        # 配置canvas布局
        self.canvas_right.grid(row=0, column=0, sticky="nsew")
        vsb_right.grid(row=0, column=1, sticky="ns")
        hsb_right.grid(row=1, column=0, sticky="ew")
        
        self.frame_right.pack(side=tk.RIGHT, fill="both", expand=True, padx=5)
        
        # 配置frame_right网格布局权重
        self.frame_right.rowconfigure(0, weight=1)
        self.frame_right.columnconfigure(0, weight=1)
        self.inner_frame = tk.Frame(self.canvas_right, bg="#f0f0f0")
        
        self.canvas_right.create_window((0, 0), window=self.inner_frame, anchor="nw")
        
        self.inner_frame.bind("<Configure>", lambda e: self.canvas_right.configure(scrollregion=self.canvas_right.bbox("all")))
        
        self.frame_main.pack(fill="both", expand=True, pady=10)
        
        # 绑定双击事件
        self.tree.bind("<Double-1>", self.show_row_details)

    def open_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("所有支持文件","*.xlsx;*.xls;*.csv")])
        if file_path:
            try:
                if file_path.endswith('.csv'):
                    self.df = pd.read_csv(file_path, sep=None, engine='python').fillna('')
                elif file_path.endswith(('.xlsx', '.xls')):
                    self.df = pd.read_excel(file_path).fillna('')
                else:
                    self.lbl_status.config(text="不支持的文件类型")
                    return
                self.current_file_path = file_path
                self.path_entry.config(state='normal')
                self.path_entry.delete(0, tk.END)
                self.path_entry.insert(0, file_path)
                self.path_entry.config(state='readonly')
                self.lbl_status.config(text="加载成功")
                self.setup_columns()
            except Exception as e:
                self.lbl_status.config(text=f"错误：{str(e)}")
                print(e)

    def setup_columns(self):
        self.combo_column["values"] = self.df.columns.tolist()
        self.combo_column.current(0)
        self.show_column_data()

    def show_row_details(self, event):
        try:
            item = self.tree.selection()[0]
            values = self.tree.item(item, 'values')
            selected_index = int(self.tree.item(item, 'tags')[0])
            
            # 清空旧内容
            for widget in self.inner_frame.winfo_children():
                widget.destroy()
            
            # 显示完整行数据
            row_data = self.df.iloc[selected_index]
            for i, (col, value) in enumerate(row_data.items()):
                tk.Label(self.inner_frame, text=f"{col}:", bg="#f0f0f0").grid(row=i, column=0, sticky="e", padx=5, pady=2)
                tk.Label(self.inner_frame, text=str(value), bg="#ffffff", relief="groove").grid(row=i, column=1, sticky="ew", padx=5, pady=2)
                tk.Button(self.inner_frame, text="📋", bg="#e6e6e6", command=lambda v=value: self.copy_single_field(v)).grid(row=i, column=2, padx=5)
            
            # 按钮容器
            btn_frame = tk.Frame(self.inner_frame, bg="#f0f0f0")
            btn_frame.grid(row=len(row_data)+1, columnspan=2, sticky='ew', pady=5)
            
            # 添加操作按钮
            self.btn_edit = tk.Button(btn_frame, text="修改", command=lambda: self.toggle_edit_mode(row_data, selected_index))
            self.btn_edit.pack(side=tk.LEFT, padx=2)
            
            self.btn_delete_row = tk.Button(btn_frame, text="删除该行", command=lambda: self.delete_row(selected_index))
            self.btn_delete_row.pack(side=tk.LEFT, padx=2)
            
            self.btn_copy = tk.Button(btn_frame, text="复制全部", command=lambda: self.copy_row_data(selected_index))
            self.btn_copy.pack(side=tk.LEFT, padx=2)
            
            btn_connect = tk.Button(btn_frame, text="连接",
                                  command=lambda: self.connect_server(row_data))
            btn_connect.pack(side=tk.LEFT, padx=2)
            
            # 添加错误提示标签
            self.lbl_error = tk.Label(self.inner_frame, text="", fg="red", bg="#f0f0f0")
            self.lbl_error.grid(row=len(row_data)+2, columnspan=2)
            
            # 配置网格布局权重
            self.inner_frame.rowconfigure(len(row_data)+1, weight=1)
            
            # 自动调整画布滚动区域
            self.inner_frame.update_idletasks()
            self.canvas_right.configure(scrollregion=self.canvas_right.bbox("all"))
            
            # 初始化编辑状态
            self.edit_mode = False
            self.entry_widgets = []
        except Exception as e:
            if hasattr(self, 'lbl_error'):
                self.lbl_error.config(text=f"显示详情错误: {str(e)}")

    def toggle_edit_mode(self, row_data, index):
        if not self.edit_mode:
            # 进入编辑模式
            self.edit_mode = True
            self.btn_edit.config(text="保存")
            self.original_values = {}
            
            # 创建可编辑输入框
            for i, (col, value) in enumerate(row_data.items()):
                self.original_values[col] = value
                entry = tk.Entry(self.inner_frame)
                entry.insert(0, str(value))
                entry.grid(row=i, column=1, sticky="ew", padx=5, pady=2)
                self.entry_widgets.append(entry)
        else:
            # 保存修改
            try:
                new_values = {col: entry.get() for col, entry in zip(self.df.columns, self.entry_widgets)}
                # 类型转换，保持数据类型一致
                for col in new_values:
                    try:
                        dtype = self.df[col].dtype
                        if dtype != object:
                            new_values[col] = pd.Series([new_values[col]]).astype(dtype)[0]
                    except Exception:
                        pass
                self.df.iloc[index] = new_values
                
                # 写回原始文件
                file_path = self.current_file_path
                if file_path.endswith('.csv'):
                    self.df.to_csv(file_path, index=False)
                else:
                    self.df.to_excel(file_path, index=False)
                
                self.lbl_status.config(text=f"已保存修改到: {file_path}")
                self.show_row_details(None)  # 刷新显示
                
            except Exception as e:
                self.lbl_error.config(text=f"保存失败: {str(e)}")
            
            # 恢复初始状态
            self.edit_mode = False
            self.btn_edit.config(text="修改")
            self.entry_widgets.clear()

    def copy_row_data(self, selected_index):
        try:
            import pyperclip
            row_data = self.df.iloc[selected_index]
            text = "\n".join([f"{col}: {val}" for col, val in row_data.items()])
            pyperclip.copy(text)
            self.lbl_status.config(text="已复制到剪贴板")
        except Exception as e:
            self.lbl_error.config(text=f"复制失败: {str(e)}")

    def copy_single_field(self, value):
        try:
            import pyperclip
            pyperclip.copy(str(value))
            self.lbl_status.config(text="已复制字段值")
        except Exception as e:
            self.lbl_error.config(text=f"复制失败: {str(e)}")

    def connect_server(self, row_data):
        try:
            self.lbl_error.config(text="")
            server = row_data['server']
            username = row_data['username']
            password = row_data['password']
          
            from mstscconnect import connect_single_server
            import threading
            
            threading.Thread(target=connect_single_server, 
                           args=(server, username, password)).start()
            
        except KeyError as e:
            self.lbl_status.config(text=f"缺少必要列: {e}")
        except Exception as e:
            self.lbl_status.config(text=f"连接错误: {str(e)}")

    def show_column_data(self, event=None):
        selected_col = self.combo_column.get()
        if selected_col in self.df.columns:
            for i in self.tree.get_children():
                self.tree.delete(i)
            
            self.tree["columns"] = [selected_col]
            self.tree.column(selected_col, width=200, anchor="w")
            self.tree.heading(selected_col, text=selected_col)
            
            search_term = self.entry_search.get().strip().lower()
            filtered_data = [(i, v) for i, v in enumerate(self.df[selected_col].astype(str)) if search_term in v.lower()]
            for i, value in filtered_data:
                self.tree.insert("", "end", values=(value,), tags=(str(i),))
            self.lbl_search_status.config(text=f"找到 {len(filtered_data)} 条结果")

    def insert_data(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("新增数据")
        
        entries = {}
        for idx, col in enumerate(self.df.columns):
            tk.Label(dlg, text=f"{col}:").grid(row=idx, column=0, padx=5, pady=2)
            entry = tk.Entry(dlg)
            entry.grid(row=idx, column=1, padx=5, pady=2)
            entries[col] = entry
        
        btn_frame = tk.Frame(dlg)
        btn_frame.grid(row=len(self.df.columns)+1, columnspan=2)
        
        tk.Button(btn_frame, text="保存", command=lambda: self.save_new_data(dlg, entries)).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="取消", command=dlg.destroy).pack(side=tk.LEFT, padx=5)
    
    def save_new_data(self, dlg, entries):
        try:
            new_data = {}
            for col, entry in entries.items():
                val = entry.get().strip()
                if not val and col in ['服务器', '用户名']:
                    raise ValueError(f"{col}不能为空")
                new_data[col] = val
            
            new_row = pd.DataFrame([new_data])
            for col in new_row.columns:
                try:
                    dtype = self.df[col].dtype
                    if dtype != object:
                        new_row[col] = new_row[col].astype(dtype)
                except Exception:
                    pass
            self.df = pd.concat([self.df, new_row]).reset_index(drop=True)
            
            file_path = self.current_file_path
            if file_path.endswith('.csv'):
                self.df.to_csv(file_path, index=False)
            else:
                self.df.to_excel(file_path, index=False)
            
            self.lbl_status.config(text="数据新增成功")
            dlg.destroy()
            self.setup_columns()
        except ValueError as e:
            self.lbl_status.config(text=str(e))

    def delete_row(self, index):
        try:
            self.df = self.df.drop(index).reset_index(drop=True)
            
            file_path = self.current_file_path
            if file_path.endswith('.csv'):
                self.df.to_csv(file_path, index=False)
            else:
                self.df.to_excel(file_path, index=False)
            
            self.lbl_status.config(text=f"已删除第{index+1}行并保存文件")
            self.show_column_data()
            for widget in self.inner_frame.winfo_children():
                widget.destroy()
        except Exception as e:
            self.lbl_status.config(text=f"删除失败: {str(e)}")
            
if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelViewer(root)
    root.geometry("600x400")
    root.mainloop()
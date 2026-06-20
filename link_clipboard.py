import tkinter as tk
from tkinter import filedialog, messagebox
import csv
import pyperclip
import time
import openpyxl
import keyboard
import threading

class LinkClipboardApp:
    def __init__(self, root):
        self.root = root
        self.root.title("链接复制工具")
        self.root.geometry("800x600")
        self.root.resizable(True, True)
        
        # 数据存储
        self.links = []
        self.titles = []
        self.create_times = []
        self.current_batch = 0
        self.space_count = 0
        self.batch_size = 10
        self.last_space_time = 0
        self.space_press_count = 0
        self.running = True
        
        # 创建界面
        self.create_widgets()
        
        # 启动全局键盘监听线程
        self.keyboard_thread = threading.Thread(target=self.global_keyboard_listener, daemon=True)
        self.keyboard_thread.start()
        
        # 程序退出时的清理
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
    
    def create_widgets(self):
        # 顶部按钮区域
        top_frame = tk.Frame(self.root, padx=10, pady=10)
        top_frame.pack(fill=tk.X)
        
        self.load_button = tk.Button(top_frame, text="加载文件", command=self.load_file, font=('Arial', 12))
        self.load_button.pack(side=tk.LEFT, padx=5)
        
        self.space_count_label = tk.Label(top_frame, text="空格敲击次数: 0", font=('Arial', 12))
        self.space_count_label.pack(side=tk.RIGHT, padx=5)
        
        # 标题显示区域
        title_frame = tk.Frame(self.root, padx=10, pady=5)
        title_frame.pack(fill=tk.X)

        tk.Label(title_frame, text="标题 & 创建时间:", font=('Arial', 12, 'bold')).pack(anchor=tk.W)
        self.title_text = tk.Text(title_frame, height=10, font=('Arial', 10))
        self.title_text.pack(fill=tk.BOTH, expand=True)
        self.title_text.config(state=tk.DISABLED)

        # 链接显示区域
        link_frame = tk.Frame(self.root, padx=10, pady=5)
        link_frame.pack(fill=tk.BOTH, expand=True)

        tk.Label(link_frame, text="链接:", font=('Arial', 12, 'bold')).pack(anchor=tk.W)
        self.link_text = tk.Text(link_frame, height=10, font=('Arial', 10))
        self.link_text.pack(fill=tk.BOTH, expand=True)
        self.link_text.config(state=tk.DISABLED)

        # 状态信息
        status_frame = tk.Frame(self.root, padx=10, pady=10)
        status_frame.pack(fill=tk.X)

        self.status_label = tk.Label(status_frame, text="请加载文件", font=('Arial', 12))
        self.status_label.pack(anchor=tk.W)
    
    def load_file(self):
        file_path = filedialog.askopenfilename(
            filetypes=[("表格文件", "*.csv *.xlsx *.xls"), ("CSV文件", "*.csv"), ("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if not file_path:
            return
        
        try:
            self.links = []
            self.titles = []
            self.create_times = []

            if file_path.endswith('.csv'):
                # 读取CSV文件
                with open(file_path, 'r', encoding='utf-8') as f:
                    reader = csv.DictReader(f)
                    for row in reader:
                        if '链接' in row and '标题' in row:
                            self.links.append(row['链接'])
                            self.titles.append(row['标题'])
                            self.create_times.append(row.get('创建时间', ''))
                        elif 'link' in row and 'title' in row:
                            self.links.append(row['link'])
                            self.titles.append(row['title'])
                            self.create_times.append(row.get('create_time', ''))
            elif file_path.endswith('.xlsx') or file_path.endswith('.xls'):
                # 读取Excel文件
                wb = openpyxl.load_workbook(file_path)
                ws = wb.active

                # 查找标题行
                header_row = None
                for row in ws.iter_rows(values_only=True):
                    if row and any(cell and ('标题' in str(cell) or 'title' in str(cell).lower()) for cell in row):
                        header_row = row
                        break

                if not header_row:
                    messagebox.showerror("错误", "Excel文件中未找到标题列")
                    return

                # 确定标题、链接和创建时间列的索引
                title_col = None
                link_col = None
                time_col = None
                for i, cell in enumerate(header_row):
                    if cell:
                        cell_str = str(cell).lower()
                        if '标题' in str(cell) or 'title' in cell_str:
                            title_col = i
                        elif '链接' in str(cell) or 'link' in cell_str:
                            link_col = i
                        elif '创建时间' in str(cell) or 'create_time' in cell_str or '时间' in str(cell) or 'time' in cell_str:
                            time_col = i

                if title_col is None or link_col is None:
                    messagebox.showerror("错误", "Excel文件中未找到链接和标题列")
                    return

                # 读取数据行
                for row in ws.iter_rows(values_only=True, min_row=2):
                    if len(row) > max(title_col, link_col):
                        title = row[title_col]
                        link = row[link_col]
                        create_time = row[time_col] if time_col is not None and len(row) > time_col else ''
                        if title and link:
                            self.titles.append(str(title))
                            self.links.append(str(link))
                            self.create_times.append(str(create_time) if create_time else '')
            
            if not self.links:
                messagebox.showerror("错误", "文件中未找到链接和标题数据")
                return
            
            self.current_batch = 0
            self.space_count = 0
            self.update_space_count()
            self.show_current_batch()
            
        except Exception as e:
            messagebox.showerror("错误", f"加载文件失败: {str(e)}")
    
    def show_current_batch(self):
        start = self.current_batch * self.batch_size
        end = start + self.batch_size
        batch_links = self.links[start:end]
        batch_titles = self.titles[start:end]
        batch_times = self.create_times[start:end]

        # 更新标题和创建时间显示
        self.title_text.config(state=tk.NORMAL)
        self.title_text.delete(1.0, tk.END)
        for i, (title, create_time) in enumerate(zip(batch_titles, batch_times), 1):
            self.title_text.insert(tk.END, f"{i}. {title}  [{create_time}]\n")
        self.title_text.config(state=tk.DISABLED)

        # 更新链接显示
        self.link_text.config(state=tk.NORMAL)
        self.link_text.delete(1.0, tk.END)
        for link in batch_links:
            self.link_text.insert(tk.END, f"{link}\n")
        self.link_text.config(state=tk.DISABLED)

        # 复制链接到剪贴板
        links_text = '\n'.join(batch_links)
        pyperclip.copy(links_text)

        # 更新状态
        current_batch_number = self.current_batch + 1
        self.status_label.config(text=f"已复制第 {start+1}-{min(end, len(self.links))} 条链接到剪贴板，当前批次：{current_batch_number}，总行数：{len(self.links)}")
    
    def global_keyboard_listener(self):
        # 定义空格键回调函数
        def on_space_press(event):
            if event.name == 'space':
                # 记录每次空格敲击
                self.space_count += 1
                self.update_space_count()
                
                # 每敲击2次空格更换一次批次
                if self.space_count % 2 == 0 and self.links:
                    # 计算目标批次：批次 = 1 + (敲击次数 // 2)
                    target_batch = self.space_count // 2
                    # 确保批次在有效范围内
                    while target_batch > self.current_batch:
                        self.root.after(0, self.next_batch)
                        target_batch -= 1
        
        # 注册键盘事件监听器
        keyboard.on_press(on_space_press)
        
        # 保持线程运行
        while self.running:
            time.sleep(0.1)
    
    def handle_double_space(self):
        if self.links:
            self.next_batch()
    
    def on_close(self):
        self.running = False
        # 清理键盘监听器
        keyboard.unhook_all()
        self.root.destroy()
    
    def next_batch(self):
        if not self.links:
            return
        
        self.current_batch += 1
        if self.current_batch * self.batch_size >= len(self.links):
            self.current_batch = 0  # 循环到开始
        
        self.show_current_batch()
    
    def update_space_count(self):
        self.space_count_label.config(text=f"空格敲击次数: {self.space_count}")

if __name__ == "__main__":
    root = tk.Tk()
    app = LinkClipboardApp(root)
    root.mainloop()
#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
图形用户界面 - 清爽版 (Clean UI)
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import sys
from typing import List
class ModernStyle:
    """清爽版样式配置"""
    COLORS = {
        'bg': '#F0F2F5',       # 浅灰背景
        'card': '#FFFFFF',     # 白色卡片
        'primary': '#0078D4',  # 微软蓝
        'primary_hover': '#106EBE',
        'text': '#333333',
        'text_sub': '#666666',
        'border': '#E1E4E8',
        'danger': '#D93025',
        'success': '#107C10',
    }
    FONTS = {
        'title': ('Microsoft YaHei UI', 12, 'bold'),
        'body': ('Microsoft YaHei UI', 10),
        'mono': ('Consolas', 9),
    }
class ExcelMergerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel 合并工具")
        self.root.geometry("850x650")
        self.root.minsize(750, 550)
        
        self._set_window_icon()
        self._setup_style()
        self._create_widgets()
        
        self.input_files: List[str] = []
        self._center_window()
    
    def _set_window_icon(self):
        """设置窗口图标 - 支持打包后 exe 场景"""
        try:
            icon_path = None
            if getattr(sys, 'frozen', False):
                base_path = sys._MEIPASS
                icon_path = os.path.join(base_path, 'app_icon.ico')
            else:
                base_path = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
                icon_path = os.path.join(base_path, 'app_icon.ico')
            
            if icon_path and os.path.exists(icon_path):
                self.root.iconbitmap(default=icon_path)
                self.root.iconbitmap(icon_path)
        except Exception as e:
            pass
    
    def _center_window(self):
        """窗口居中"""
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f'{w}x{h}+{x}+{y}')
    
    def _setup_style(self):
        """配置样式"""
        style = ttk.Style()
        style.theme_use('clam')
        c = ModernStyle.COLORS
        f = ModernStyle.FONTS
        
        self.root.configure(bg=c['bg'])
        style.configure('TFrame', background=c['bg'])
        style.configure('Card.TFrame', background=c['card'], relief='flat')
        style.configure('SectionTitle.TLabel', background=c['card'], foreground=c['text'], font=f['title'])
        style.configure('Body.TLabel', background=c['card'], foreground=c['text'], font=f['body'])
        style.configure('Sub.TLabel', background=c['card'], foreground=c['text_sub'], font=f['body'])
        style.configure('Primary.TButton', background=c['primary'], foreground='white', font=f['body'], borderwidth=0, padding=(15, 6))
        style.map('Primary.TButton', background=[('active', c['primary_hover']), ('pressed', c['primary_hover'])])
        style.configure('Secondary.TButton', background='#E1E4E8', foreground=c['text'], font=f['body'], borderwidth=0, padding=(10, 5))
        style.map('Secondary.TButton', background=[('active', '#C8CCD0'), ('pressed', '#C8CCD0')])
        style.configure('Danger.TButton', background=c['danger'], foreground='white', font=f['body'], borderwidth=0, padding=(10, 5))
        style.configure('Modern.TEntry', fieldbackground='white', borderwidth=1, relief='solid', padding=5, font=f['body'])
        style.configure('Modern.Horizontal.TProgressbar', background=c['primary'], troughcolor='#E1E4E8', borderwidth=0, thickness=8)
    
    def _create_section(self, parent, title):
        """创建一个带标题的卡片区域"""
        card = ttk.Frame(parent, style='Card.TFrame')
        card.pack(fill=tk.X, pady=(0, 15))
        title_label = ttk.Label(card, text=title, style='SectionTitle.TLabel')
        title_label.pack(fill=tk.X, padx=15, pady=(12, 8))
        sep = ttk.Separator(card, orient='horizontal')
        sep.pack(fill=tk.X, padx=15, pady=(0, 12))
        content = ttk.Frame(card, style='Card.TFrame')
        content.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))
        return content
    
    def _create_widgets(self):
        main_frame = ttk.Frame(self.root, style='TFrame')
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=15)
        
        # 1. 文件列表区域
        file_content = self._create_section(main_frame, "📁 输入文件列表")
        list_frame = ttk.Frame(file_content, style='Card.TFrame')
        list_frame.pack(fill=tk.BOTH, expand=True)
        
        self.file_listbox = tk.Listbox(list_frame, selectmode=tk.EXTENDED, font=ModernStyle.FONTS['mono'],
            bg='white', fg=ModernStyle.COLORS['text'], selectbackground=ModernStyle.COLORS['primary'],
            selectforeground='white', borderwidth=0, highlightthickness=0, activestyle='none')
        
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=scrollbar.set)
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        btn_frame = ttk.Frame(file_content, style='Card.TFrame')
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        
        self.btn_add = ttk.Button(btn_frame, text="➕ 添加文件", command=self._add_files, style='Secondary.TButton')
        self.btn_add.pack(side=tk.LEFT, padx=2)
        self.btn_remove = ttk.Button(btn_frame, text="🗑️ 移除选中", command=self._remove_selected, style='Secondary.TButton')
        self.btn_remove.pack(side=tk.LEFT, padx=2)
        self.btn_clear = ttk.Button(btn_frame, text="🗑️ 清空", command=self._clear_all, style='Danger.TButton')
        self.btn_clear.pack(side=tk.LEFT, padx=2)
        
        # 2. 合并配置区域
        config_content = self._create_section(main_frame, "⚙️ 合并配置")
        
        out_row = ttk.Frame(config_content, style='Card.TFrame')
        out_row.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(out_row, text="输出路径:", style='Body.TLabel').pack(side=tk.LEFT)
        self.output_var = tk.StringVar(value="merged_output.xlsx")
        self.entry_output = ttk.Entry(out_row, textvariable=self.output_var, width=50, style='Modern.TEntry')
        self.entry_output.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        self.btn_browse = ttk.Button(out_row, text="浏览...", command=self._browse_output, style='Secondary.TButton')
        self.btn_browse.pack(side=tk.LEFT, padx=(5, 0))
        
        fmt_row = ttk.Frame(config_content, style='Card.TFrame')
        fmt_row.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(fmt_row, text="输出格式:", style='Body.TLabel').pack(side=tk.LEFT)
        self.format_var = tk.StringVar(value="xlsx")
        self.radio_buttons_fmt = []
        for text, val in [("XLSX", "xlsx"), ("XLS", "xls"), ("ODS", "ods"), ("CSV", "csv"), ("XML", "xml")]:
            rb = ttk.Radiobutton(fmt_row, text=text, variable=self.format_var, value=val)
            rb.pack(side=tk.LEFT, padx=5)
            self.radio_buttons_fmt.append(rb)
            
        mode_row = ttk.Frame(config_content, style='Card.TFrame')
        mode_row.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(mode_row, text="合并模式:", style='Body.TLabel').pack(side=tk.LEFT)
        self.mode_var = tk.StringVar(value="files")
        self.radio_buttons_mode = []
        for text, val in [("保留工作表", "files"), ("合并为单表", "worksheets")]:
            rb = ttk.Radiobutton(mode_row, text=text, variable=self.mode_var, value=val)
            rb.pack(side=tk.LEFT, padx=5)
            self.radio_buttons_mode.append(rb)
            
        adv_row = ttk.Frame(config_content, style='Card.TFrame')
        adv_row.pack(fill=tk.X)
        self.fast_mode_var = tk.BooleanVar(value=False)
        self.cb_fast = ttk.Checkbutton(adv_row, text="⚡ 超快模式", variable=self.fast_mode_var)
        self.cb_fast.pack(side=tk.LEFT, padx=5)
        ttk.Label(adv_row, text="范围 (如 Sheet1!A1:D100):", style='Body.TLabel').pack(side=tk.LEFT, padx=(15, 5))
        self.range_var = tk.StringVar()
        self.entry_range = ttk.Entry(adv_row, textvariable=self.range_var, width=25, style='Modern.TEntry')
        self.entry_range.pack(side=tk.LEFT)
        
        # 3. 底部操作区域
        action_frame = ttk.Frame(self.root, style='TFrame')
        action_frame.pack(fill=tk.X, padx=20, pady=(0, 20))
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(action_frame, variable=self.progress_var, maximum=100, style='Modern.Horizontal.TProgressbar')
        self.progress_bar.pack(fill=tk.X, pady=(0, 10))
        
        self.status_label = ttk.Label(action_frame, text="✨ 就绪", foreground=ModernStyle.COLORS['success'], style='Body.TLabel')
        self.status_label.pack(side=tk.LEFT)
        
        self.btn_exit = ttk.Button(action_frame, text="❌ 退出", command=self.root.quit, style='Secondary.TButton')
        self.btn_exit.pack(side=tk.RIGHT, padx=5)
        self.btn_start = ttk.Button(action_frame, text="🚀 开始合并", command=self._start_merge, style='Primary.TButton')
        self.btn_start.pack(side=tk.RIGHT, padx=5)
    
    def _set_all_buttons_state(self, state):
        """递归设置所有按钮状态"""
        widgets = [self.root]
        while widgets:
            widget = widgets.pop(0)
            for child in widget.winfo_children():
                if isinstance(child, ttk.Button):
                    child.configure(state=state)
                elif isinstance(child, (ttk.Frame, ttk.LabelFrame)):
                    widgets.append(child)
    
    def _parse_range(self, range_str: str):
        """解析范围 - 修复问题 2：支持 Sheet1!A1:D100 格式"""
        if not range_str:
            return None
        
        range_str = range_str.strip()
        sheet_name = None
        cell_range = range_str
        
        if '!' in range_str:
            parts = range_str.split('!', 1)
            sheet_name = parts[0].strip()
            cell_range = parts[1].strip()
        
        try:
            import re
            match = re.match(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', cell_range.upper())
            if match:
                from excel_merger.core.merge_engine import RangeConfig
                return RangeConfig(
                    sheet_name=sheet_name,
                    start_row=int(match.group(2)) - 1,
                    end_row=int(match.group(4)),
                    start_col=self._col_to_num(match.group(1)) - 1,
                    end_col=self._col_to_num(match.group(3))
                )
        except Exception as e:
            print(f"⚠️ 范围解析失败: {e}")
            pass
        
        return None
    
    def _add_files(self):
        files = filedialog.askopenfilenames(
            title="选择要合并的文件",
            filetypes=[("所有支持格式", "*.xlsx *.xls *.ods *.csv *.xml"), ("所有文件", "*.*")]
        )
        for file in files:
            if file not in self.input_files:
                self.input_files.append(file)
                self.file_listbox.insert(tk.END, os.path.basename(file))
        self._update_status(f"已添加 {len(files)} 个文件，共 {len(self.input_files)} 个")
    
    def _remove_selected(self):
        selected = list(self.file_listbox.curselection())
        selected.reverse()
        for index in selected:
            del self.input_files[index]
            self.file_listbox.delete(index)
        self._update_status(f"已移除 {len(selected)} 个文件")
    
    def _clear_all(self):
        if self.input_files:
            if messagebox.askyesno("确认", "确定要清空所有文件吗？"):
                self.input_files.clear()
                self.file_listbox.delete(0, tk.END)
                self._update_status("已清空所有文件")
    
    def _browse_output(self):
        file = filedialog.asksaveasfilename(
            title="保存为", defaultextension=".xlsx",
            filetypes=[("XLSX 文件", "*.xlsx"), ("所有文件", "*.*")],
            initialfile=self.output_var.get()
        )
        if file:
            self.output_var.set(file)
    
    def _start_merge(self):
        if not self.input_files:
            messagebox.showwarning("提示", "请先添加要合并的文件！")
            return
        if not self.output_var.get():
            messagebox.showwarning("提示", "请指定输出文件路径！")
            return
        
        # 禁用所有按钮
        self._set_all_buttons_state('disabled')
        
        self._update_status("🔄 正在合并...")
        self.progress_var.set(50)
        self.root.after(100, lambda: self._do_merge(self.output_var.get()))
    
    def _do_merge(self, output_path):
        try:
            _root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            if _root not in sys.path: sys.path.insert(0, _root)
            from excel_merger.core.merge_engine import MergeConfig, MergeEngine, RangeConfig
            
            range_str = self.range_var.get().strip()
            range_config = self._parse_range(range_str) if range_str else None
            
            config = MergeConfig(
                output_path=output_path, output_format=self.format_var.get(),
                merge_mode=self.mode_var.get(), range_config=range_config,
                fast_mode=self.fast_mode_var.get(), include_styles=True
            )
            
            engine = MergeEngine(config)
            success = engine.execute(self.input_files)
            
            if success:
                self.progress_var.set(100)
                self._update_status("✅ 合并成功！")
                messagebox.showinfo("成功", f"文件已保存到:\n{output_path}")
            else:
                self.progress_var.set(0)
                self._update_status("❌ 合并失败")
                messagebox.showerror("错误", "合并过程中发生错误，请检查日志。")
        except Exception as e:
            self.progress_var.set(0)
            self._update_status("❌ 错误")
            messagebox.showerror("错误", f"合并失败:\n{str(e)}")
        finally:
            # 恢复所有按钮
            self._set_all_buttons_state('normal')
    
    def _col_to_num(self, col: str) -> int:
        num = 0
        for char in col: num = num * 26 + (ord(char) - ord('A') + 1)
        return num
    
    def _update_status(self, message: str):
        self.status_label.configure(text=message)
def main():
    root = tk.Tk()
    app = ExcelMergerGUI(root)
    root.mainloop()
if __name__ == '__main__':
    main()
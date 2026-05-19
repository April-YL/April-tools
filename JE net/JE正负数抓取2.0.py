# -*- coding: utf-8 -*-
"""
JE正负数抓取工具
功能：支持智能剔除功能，自动识别同一科目下金额相等、符号相反的计提与冲销记录

"""

import pandas as pd
import os
import sys
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import warnings
import subprocess
import threading
import re
from datetime import datetime
import numpy as np



def resource_path(relative_path):
    """获取资源的绝对路径，支持打包后的exe文件"""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


class ExpenseMatcherApp:
    """JE匹配应用主类 """

    def __init__(self, root):
        self.root = root
        self.root.title("JE正负数抓取工具 v2.0")
        self.root.geometry("800x550")
        self.root.resizable(True, True)
        self.root.minsize(750, 500)

        try:
            icon_path = resource_path("app_icon.ico")
            self.root.iconbitmap(icon_path)
        except:
            pass

        self.setup_ui()
        self.suppress_warnings()

    def setup_ui(self):
        """设置用户界面"""
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(5, weight=1)

        title_label = ttk.Label(main_frame, text="JE正负数抓取工具 v2.0",
                                font=("Arial", 12, "bold"), foreground="darkblue")
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 8))

        disclaimer_frame = ttk.Frame(main_frame, relief="solid", borderwidth=1)
        disclaimer_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 8))

        disclaimer_label = ttk.Label(disclaimer_frame,
                                     text="本程序仅供参考，具体抽样指引参考SOP。结果需人工复核确认。",
                                     font=("Arial", 8, "italic"), foreground="red",
                                     wraplength=650, justify="center")
        disclaimer_label.pack(padx=3, pady=3)

        file_frame = ttk.LabelFrame(main_frame, text="文件选择", padding="10")
        file_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 6))
        file_frame.columnconfigure(0, weight=1)

        ttk.Label(file_frame, text="序时账文件 (必选):", font=("Arial", 9, "bold")).grid(row=0, column=0, sticky=tk.W)
        self.file_path = tk.StringVar()
        file_entry = ttk.Entry(file_frame, textvariable=self.file_path, width=50)
        file_entry.grid(row=1, column=0, sticky=(tk.W, tk.E), columnspan=2, padx=(0, 5))
        ttk.Button(file_frame, text="浏览...", command=lambda: self.browse_file("main")).grid(row=1, column=2)

        ttk.Label(file_frame, text="剔除规则文件 (可选):", font=("Arial", 9)).grid(row=2, column=0, sticky=tk.W,
                                                                                   pady=(6, 0))
        self.remove_file_path = tk.StringVar()
        remove_entry = ttk.Entry(file_frame, textvariable=self.remove_file_path, width=50)
        remove_entry.grid(row=3, column=0, sticky=(tk.W, tk.E), columnspan=2, padx=(0, 5), pady=(2, 0))
        ttk.Button(file_frame, text="浏览...", command=lambda: self.browse_file("remove")).grid(row=3, column=2,
                                                                                                pady=(2, 0))

        format_label = ttk.Label(file_frame,
                                 text="支持格式: Excel(.xlsx/.xls), CSV(.csv), JSON(.json)",
                                 font=("Arial", 8), foreground="blue")
        format_label.grid(row=4, column=0, columnspan=3, sticky=tk.W, pady=(4, 0))

        config_frame = ttk.LabelFrame(main_frame, text="匹配配置", padding="10")
        config_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 6))

        ttk.Label(config_frame, text="金额列名:").grid(row=0, column=0, sticky=tk.W, padx=(0, 5))
        self.amount_column = tk.StringVar(value="金额")
        ttk.Entry(config_frame, textvariable=self.amount_column, width=15).grid(row=0, column=1, sticky=tk.W,
                                                                                padx=(0, 15))

        ttk.Label(config_frame, text="科目列名:").grid(row=0, column=2, sticky=tk.W, padx=(0, 5))
        self.subject_column = tk.StringVar(value="科目名称")
        ttk.Entry(config_frame, textvariable=self.subject_column, width=15).grid(row=0, column=3, sticky=tk.W,
                                                                                 padx=(0, 15))

        ttk.Label(config_frame, text="剔除匹配列:").grid(row=0, column=4, sticky=tk.W, padx=(0, 5))
        self.remove_match_column = tk.StringVar(value="科目名称")
        ttk.Entry(config_frame, textvariable=self.remove_match_column, width=15).grid(row=0, column=5, sticky=tk.W)

        ttk.Button(config_frame, text="检查列名", command=self.check_column_names, width=10).grid(row=0, column=6,
                                                                                                  padx=(10, 0))

        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=6)

        text_frame = ttk.Frame(main_frame)
        text_frame.grid(row=5, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 6))
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)

        self.status_text = tk.Text(text_frame, height=12, width=80, font=("Consolas", 9))
        self.status_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        scrollbar = ttk.Scrollbar(text_frame, orient="vertical", command=self.status_text.yview)
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        self.status_text.configure(yscrollcommand=scrollbar.set)

        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=6, column=0, columnspan=3, pady=4)

        ttk.Button(button_frame, text="开始匹配", command=self.start_processing, width=12).pack(side=tk.LEFT,
                                                                                                padx=(0, 8))
        ttk.Button(button_frame, text="清空日志", command=self.clear_log, width=10).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(button_frame, text="退出程序", command=self.root.quit, width=8).pack(side=tk.LEFT)

    def suppress_warnings(self):
        """抑制警告信息"""
        warnings.filterwarnings("ignore", message=".*tRNS.*alpha channel.*")
        warnings.filterwarnings("ignore", message=".*iccp.*known incorrect sRGB profile.*")

    def browse_file(self, file_type):
        """浏览选择文件"""
        file_types = [
            ("Excel files", "*.xlsx *.xls"),
            ("CSV files", "*.csv"),
            ("JSON files", "*.json"),
            ("All files", "*.*")
        ]

        if file_type == "main":
            title = "请选择序时账文件"
            file_path = filedialog.askopenfilename(title=title, filetypes=file_types)
            if file_path:
                self.file_path.set(file_path)
                self.log_message(f"✓ 已选择序时账文件: {file_path}")
                self.check_column_names()
        else:
            title = "请选择剔除规则文件"
            file_path = filedialog.askopenfilename(title=title, filetypes=file_types)
            if file_path:
                self.remove_file_path.set(file_path)
                self.log_message(f"✓ 已选择剔除规则文件: {file_path}")

    def clean_column_name(self, column_name):
        """清理列名，去除括号等特殊字符"""
        if pd.isna(column_name) or column_name is None:
            return ""
        cleaned = re.sub(r'\([^)]*\)', '', str(column_name))
        cleaned = re.sub(r'（[^）]*）', '', cleaned)
        cleaned = cleaned.strip()
        return cleaned

    def check_column_names(self):
        """检查用户输入的列名是否存在"""
        if not self.file_path.get() or not os.path.exists(self.file_path.get()):
            return

        try:
            file_path = self.file_path.get()
            file_extension = Path(file_path).suffix.lower()

            if file_extension in ['.xlsx', '.xls']:
                df_preview = pd.read_excel(file_path, nrows=5)
            elif file_extension == '.csv':
                try:
                    df_preview = pd.read_csv(file_path, nrows=5, encoding='utf-8')
                except UnicodeDecodeError:
                    try:
                        df_preview = pd.read_csv(file_path, nrows=5, encoding='gbk')
                    except UnicodeDecodeError:
                        df_preview = pd.read_csv(file_path, nrows=5, encoding='latin1')
            elif file_extension == '.json':
                df_preview = pd.read_json(file_path)
                if len(df_preview) > 5:
                    df_preview = df_preview.head(5)
            else:
                self.log_message("⚠ 警告: 不支持的文件格式")
                return

            actual_columns = df_preview.columns.tolist()
            self.log_message(f"📊 文件实际列名: {actual_columns}")

            amount_col = self.amount_column.get()
            subject_col = self.subject_column.get()

            amount_found = amount_col in actual_columns
            subject_found = subject_col in actual_columns

            if amount_found and subject_found:
                self.log_message("✅ 列名检查通过")
                if amount_col in df_preview.columns:
                    dtype = str(df_preview[amount_col].dtype)
                    sample_values = df_preview[amount_col].head(3).tolist()
                    self.log_message(f"📋 金额列数据类型: {dtype}, 样本值: {sample_values}")
            else:
                if not amount_found:
                    self.log_message(f"❌ 错误: 金额列 '{amount_col}' 未找到")
                if not subject_found:
                    self.log_message(f"❌ 错误: 科目列 '{subject_col}' 未找到")
                self.log_message("💡 请修改列名配置或检查文件格式")

        except Exception as e:
            self.log_message(f"❌ 列名检查错误: {e}")

    def log_message(self, message):
        """在状态文本框中添加日志消息"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.status_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.status_text.see(tk.END)
        self.root.update_idletasks()

    def clear_log(self):
        """清空日志"""
        self.status_text.delete(1.0, tk.END)

    def start_processing(self):
        """开始处理"""
        if not self.file_path.get():
            messagebox.showerror("错误", "请先选择序时账文件")
            return

        if not os.path.exists(self.file_path.get()):
            messagebox.showerror("错误", "选择的序时账文件不存在，请重新选择")
            return

        if self.remove_file_path.get() and not os.path.exists(self.remove_file_path.get()):
            messagebox.showerror("错误", "选择的剔除规则文件不存在，请重新选择或清空该字段")
            return

        thread = threading.Thread(target=self.process_data)
        thread.daemon = True
        thread.start()

    def smart_read_file(self, file_path, file_type="main"):
        """智能读取多种格式的文件"""
        file_extension = Path(file_path).suffix.lower()

        try:
            if file_extension in ['.xlsx', '.xls']:
                self.log_message(f"📖 读取{file_type}Excel文件...")
                return pd.read_excel(file_path)
            elif file_extension == '.csv':
                self.log_message(f"📖 读取{file_type}CSV文件...")
                encodings = ['utf-8', 'gbk', 'latin1', 'utf-8-sig']
                for encoding in encodings:
                    try:
                        return pd.read_csv(file_path, encoding=encoding)
                    except UnicodeDecodeError:
                        continue
                raise UnicodeDecodeError(f"无法以 {encodings} 编码读取文件")
            elif file_extension == '.json':
                self.log_message(f"📖 读取{file_type}JSON文件...")
                return pd.read_json(file_path)
            else:
                raise ValueError(f"不支持的文件格式: {file_extension}")
        except Exception as e:
            raise Exception(f"读取{file_type}文件失败: {str(e)}")

    def strict_column_match(self, df, user_amount_col, user_subject_col):
        """严格列名匹配"""
        actual_columns = df.columns.tolist()

        amount_col_match = None
        subject_col_match = None

        if user_amount_col in actual_columns:
            amount_col_match = user_amount_col
        if user_subject_col in actual_columns:
            subject_col_match = user_subject_col

        error_messages = []
        if not amount_col_match:
            error_messages.append(f"金额列 '{user_amount_col}' 未找到。可用列名: {actual_columns}")
        if not subject_col_match:
            error_messages.append(f"科目列 '{user_subject_col}' 未找到。可用列名: {actual_columns}")

        if error_messages:
            raise ValueError("\n".join(error_messages))

        return amount_col_match, subject_col_match

    def robust_numeric_conversion(self, series):
        """健壮的数值转换函数，处理各种数字格式[7,8](@ref)"""
        try:
            if series.dtype == 'object':
                # 处理常见的数字格式问题[8](@ref)
                # 1. 移除货币符号和千分位分隔符
                cleaned_series = series.astype(str).str.replace(r'[^\d.-]', '', regex=True)
                # 2. 处理空字符串和无效值
                cleaned_series = cleaned_series.replace(['', ' ', 'NaN', 'N/A', 'NULL', 'None'], np.nan)
                # 3. 转换为数值
                converted = pd.to_numeric(cleaned_series, errors='coerce')
            else:
                converted = pd.to_numeric(series, errors='coerce')

            # 检查转换成功率
            original_count = len(series)
            success_count = original_count - converted.isna().sum()
            conversion_rate = success_count / original_count if original_count > 0 else 0

            if conversion_rate < 0.5:
                self.log_message(f"⚠ 数值转换成功率较低: {conversion_rate:.1%}，尝试备用方案...")
                # 备用方案：尝试更宽松的转换
                try:
                    converted = pd.to_numeric(series, errors='coerce')
                except:
                    converted = series.astype(str).apply(lambda x: pd.to_numeric(x, errors='coerce'))

            self.log_message(f"📊 数值转换成功率: {conversion_rate:.1%} ({success_count}/{original_count})")
            return converted

        except Exception as e:
            self.log_message(f"⚠ 数值转换过程中遇到问题: {e}，使用备用方案")
            return pd.to_numeric(series, errors='coerce')

    def apply_remove_rules(self, df, remove_file_path, subject_col, remove_match_col):
        """应用剔除规则"""
        try:
            self.log_message("🔍 正在读取剔除规则文件...")
            remove_df = self.smart_read_file(remove_file_path, "剔除规则")

            # 获取剔除列（尝试多种可能）
            remove_col = None
            possible_columns = [remove_match_col, '科目', '科目名称', '名称', '项目', 'subject', 'account']

            for col in possible_columns:
                if col in remove_df.columns:
                    remove_col = col
                    break

            if remove_col is None:
                remove_col = remove_df.columns[0]
                self.log_message(f"⚠ 使用第一列作为剔除列: {remove_col}")

            # 获取剔除列表
            remove_list = remove_df[remove_col].dropna().astype(str).unique().tolist()
            self.log_message(f"📋 剔除规则数量: {len(remove_list)}")

            # 应用剔除规则
            original_count = len(df)
            df['处理状态'] = '待匹配'

            # 使用模糊匹配（包含关系）
            mask = df[subject_col].astype(str).apply(
                lambda x: any(remove_item in str(x) for remove_item in remove_list)
            )

            removed_count = mask.sum()
            df.loc[mask, '处理状态'] = '已剔除'

            self.log_message(f"✅ 剔除完成: 移除了 {removed_count} 条记录，剩余 {len(df) - removed_count} 条待匹配记录")
            return df, removed_count

        except Exception as e:
            self.log_message(f"❌ 剔除规则应用失败: {e}")
            # 如果剔除失败，将所有记录标记为待匹配
            df['处理状态'] = '待匹配'
            return df, 0

    def process_data(self):
        """处理数据的主函数 - 修复逻辑顺序"""
        try:
            self.progress.start()
            self.log_message("=" * 50)
            self.log_message("🚀 开始处理数据...")
            self.log_message(f"📁 序时账文件: {self.file_path.get()}")
            self.log_message(f"📁 剔除规则文件: {self.remove_file_path.get() or '未提供'}")

            file_path = self.file_path.get()
            amount_col = self.amount_column.get()
            subject_col = self.subject_column.get()
            remove_match_col = self.remove_match_column.get()

            # 读取主数据
            df = self.smart_read_file(file_path)
            self.log_message(f"✅ 成功读取序时账，总记录数: {len(df):,}")

            # 严格列名匹配
            self.log_message("🔍 执行列名匹配...")
            actual_amount_col, actual_subject_col = self.strict_column_match(df, amount_col, subject_col)
            self.log_message(f"✅ 使用金额列: {actual_amount_col}")
            self.log_message(f"✅ 使用科目列: {actual_subject_col}")

            # 数据预处理 - 确保在所有分支之前进行[7](@ref)
            self.log_message("🔄 正在预处理数据...")

            # 1. 转换金额列为数值类型
            df[actual_amount_col] = self.robust_numeric_conversion(df[actual_amount_col])

            # 2. 记录转换统计
            original_count = len(df)
            df_clean = df.dropna(subset=[actual_amount_col])
            if len(df_clean) < original_count:
                removed_null = original_count - len(df_clean)
                self.log_message(f"⚠ 移除 {removed_null} 行金额为空的记录")

            # 3. 创建金额符号列 - 确保这个列在所有情况下都会被创建[4](@ref)
            df['金额绝对值'] = df[actual_amount_col].abs()
            df['金额符号'] = df[actual_amount_col].apply(lambda x: '正数' if x >= 0 else '负数')
            self.log_message("✅ 金额列预处理完成")

            # 应用剔除规则（如果提供了剔除文件）
            removed_count = 0
            if self.remove_file_path.get() and os.path.exists(self.remove_file_path.get()):
                df, removed_count = self.apply_remove_rules(df, self.remove_file_path.get(),
                                                            actual_subject_col, remove_match_col)
            else:
                df['处理状态'] = '待匹配'
                self.log_message("ℹ️ 未提供剔除规则文件，所有记录将参与匹配")

            # 执行匹配
            result_df, output_path = self.match_expense_data(df, file_path, actual_amount_col, actual_subject_col)

            if result_df is not None:
                self.show_statistics(result_df, output_path, removed_count)

                if messagebox.askyesno("处理完成", "处理已完成！是否打开输出文件所在目录？"):
                    self.open_output_directory(output_path)

        except Exception as e:
            error_msg = f"❌ 处理过程中发生错误: {str(e)}"
            self.log_message(error_msg)
            # 添加详细的错误信息以便调试[3](@ref)
            import traceback
            self.log_message(f"🔍 错误详情: {traceback.format_exc()}")
            messagebox.showerror("错误", error_msg)
        finally:
            self.progress.stop()

    def match_expense_data(self, df, file_path, amount_col, subject_col):
        """执行费用匹配逻辑 - 修复核心逻辑"""
        try:
            self.log_message("🔍 开始匹配计提和冲销记录...")

            # 检查必要的列是否存在[4](@ref)
            required_columns = [amount_col, subject_col, '金额绝对值', '金额符号', '处理状态']
            missing_columns = [col for col in required_columns if col not in df.columns]
            if missing_columns:
                raise ValueError(f"缺少必要的列: {missing_columns}。现有列: {df.columns.tolist()}")

            # 只处理待匹配的记录
            df_to_match = df[df['处理状态'] == '待匹配'].copy()
            self.log_message(f"🔍 待匹配记录数: {len(df_to_match):,}")

            if len(df_to_match) == 0:
                self.log_message("⚠ 没有待匹配的记录，跳过匹配过程")
                # 直接保存结果
                return self.save_results(df, file_path)

            # 匹配逻辑
            matched_pairs = []
            grouped = df_to_match.groupby([subject_col, '金额绝对值'])
            match_count = 0
            group_count = len(grouped)

            self.log_message(f"🔍 正在对 {group_count} 个分组进行匹配...")
            processed_groups = 0

            for name, group in grouped:
                processed_groups += 1
                if processed_groups % 1000 == 0:
                    self.log_message(f"📊 匹配进度: {processed_groups}/{group_count} 组")

                if len(group['金额符号'].unique()) > 1:
                    positive_indices = group.index[group['金额符号'] == '正数'].tolist()
                    negative_indices = group.index[group['金额符号'] == '负数'].tolist()

                    pairs_to_match = min(len(positive_indices), len(negative_indices))
                    for i in range(pairs_to_match):
                        matched_pairs.extend([positive_indices[i], negative_indices[i]])
                        match_count += 1

            # 标记匹配状态
            df.loc[df_to_match.index, '匹配状态'] = '未匹配'
            df.loc[matched_pairs, '匹配状态'] = '已匹配'

            # 进一步细分匹配类型
            matched_indices = df.loc[matched_pairs].index
            positive_matched = matched_indices.intersection(df[df['金额符号'] == '正数'].index)
            negative_matched = matched_indices.intersection(df[df['金额符号'] == '负数'].index)

            df.loc[positive_matched, '匹配状态'] = '已匹配-计提'
            df.loc[negative_matched, '匹配状态'] = '已匹配-冲销'

            self.log_message(f"✅ 匹配完成: 共找到 {match_count} 对匹配记录")

            # 保存结果
            return self.save_results(df, file_path)

        except Exception as e:
            self.log_message(f"❌ 匹配过程中发生错误: {e}")
            # 即使匹配失败，也尝试保存当前状态的数据
            try:
                self.log_message("💾 尝试保存当前处理进度...")
                result_df, output_path = self.save_results(df, file_path)
                self.log_message(f"✅ 已保存当前进度到: {output_path}")
                return result_df, output_path
            except Exception as save_error:
                self.log_message(f"❌ 保存进度失败: {save_error}")
                raise e

    def save_results(self, df, file_path):
        """保存结果到文件"""
        input_path = Path(file_path)
        output_filename = input_path.stem + '_已标记匹配状态.xlsx'
        output_file_path = input_path.parent / output_filename

        # 避免覆盖
        counter = 1
        while output_file_path.exists():
            output_filename = f"{input_path.stem}_已标记匹配状态_{counter}.xlsx"
            output_file_path = input_path.parent / output_filename
            counter += 1

        # 保存结果
        try:
            df.to_excel(output_file_path, index=False)
            self.log_message(f"💾 结果已保存: {output_file_path}")
            return df, output_file_path
        except Exception as e:
            # 尝试使用不同的引擎保存[6](@ref)
            try:
                self.log_message("⚠ 首次保存失败，尝试使用openpyxl引擎...")
                df.to_excel(output_file_path, index=False, engine='openpyxl')
                self.log_message("💾 使用openpyxl引擎重新保存成功")
                return df, output_file_path
            except Exception as e2:
                error_msg = f"❌ 保存文件失败: {e2}"
                self.log_message(error_msg)
                raise Exception(error_msg)

    def show_statistics(self, df, output_path, removed_count):
        """显示统计信息"""
        total_records = len(df)
        matched_records = len(df[df['匹配状态'].str.startswith('已匹配', na=False)])
        unmatched_records = total_records - matched_records - removed_count

        match_rate = matched_records / total_records if total_records > 0 else 0

        self.log_message("\n" + "=" * 50)
        self.log_message("📊 最终统计结果:")
        self.log_message("=" * 50)
        self.log_message(f"• 总记录数: {total_records:,}")
        self.log_message(f"• 已剔除记录: {removed_count:,}")
        self.log_message(f"• 已匹配记录: {matched_records:,}")
        self.log_message(f"• 未匹配记录: {unmatched_records:,}")
        self.log_message(f"• 整体匹配率: {match_rate:.1%}")

        # 显示详细的状态分布
        if '处理状态' in df.columns:
            self.log_message("\n📈 处理状态分布:")
            status_counts = df['处理状态'].value_counts()
            for status, count in status_counts.items():
                self.log_message(f"  {status}: {count:,}")

        # 显示匹配类型分布
        if '匹配状态' in df.columns:
            self.log_message("\n🔍 匹配类型分布:")
            match_status_counts = df['匹配状态'].value_counts()
            for status, count in match_status_counts.items():
                self.log_message(f"  {status}: {count:,}")

        self.log_message("=" * 50)

    def open_output_directory(self, file_path):
        """打开输出文件所在目录"""
        try:
            path = Path(file_path)
            if sys.platform == "win32":
                os.startfile(path.parent)
            elif sys.platform == "darwin":
                subprocess.run(["open", path.parent])
            else:
                subprocess.run(["xdg-open", path.parent])
            self.log_message("📂 已打开输出文件所在目录")
        except Exception as e:
            self.log_message(f"❌ 无法打开目录: {e}")


def main():
    """主函数"""
    try:
        # 检查依赖
        try:
            import pandas as pd
        except ImportError:
            root = tk.Tk()
            root.withdraw()
            if messagebox.askyesno("缺少依赖", "缺少必要的pandas库，是否立即安装？"):
                subprocess.check_call([sys.executable, "-m", "pip", "install", "pandas", "openpyxl"])
                messagebox.showinfo("成功", "依赖安装完成，请重新启动程序")
            root.destroy()
            return

        # 创建主窗口
        root = tk.Tk()
        app = ExpenseMatcherApp(root)

        # 运行主循环
        root.mainloop()

    except Exception as e:
        print(f"程序启动错误: {e}")
        input("按Enter键退出...")


if __name__ == "__main__":
    main()
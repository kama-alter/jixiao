#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
教师绩效自动计算系统 - GUI版本（支持自定义档位）
提供图形界面，方便用户选择文件和配置档位
"""

import io
import os
import json
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import msoffcrypto
import threading


class PerformanceCalculator:
    """教师绩效计算器"""
    
    def __init__(self):
        self.grade_data = {
            'grade_6': [],
            'grade_7': [],
            'grade_8': [],
            'grade_9': []
        }
        self.teacher_order = []
        self.all_performance = {}
        
        # 默认年级配置（将由用户输入覆盖）
        self.grade_config = {
            'grade_6': {
                'tier_classes': [3, 6],
                'subjects': [('语文', 'A'), ('数学', 'B'), ('英语', 'B')]
            },
            'grade_7': {
                'tier_classes': [1, 3],
                'subjects': [('语文', 'B'), ('数学', 'B'), ('英语', 'B')]
            },
            'grade_8': {
                'tier_classes': [1, 7],
                'subjects': [
                    ('语文', 'B'), ('数学', 'B'), ('英语', 'B'), ('历史', 'B'),
                    ('物理', 'A'), ('化学', 'A'), ('道法', 'C')
                ]
            },
            'grade_9': {
                'tier_classes': ['九3', '九5'],
                'subjects': [
                    ('语文', 'B'), ('数学', 'A'), ('英语', 'A'), ('历史', 'A'),
                    ('物理', 'A'), ('化学', 'A'), ('道法', 'A'), ('跨学科', 'A')
                ]
            }
        }
        
        # 名字映射
        self.name_mapping = {
            '徐菁蔚': '徐箐蔚',
            '侯喆俐': '侯喆琍',
        }
    
    def update_grade_config(self, new_config):
        """更新档位配置"""
        for grade_key, config in new_config.items():
            if grade_key in self.grade_config:
                self.grade_config[grade_key]['subjects'] = config['subjects']
    
    def load_score_data(self, file_path):
        """加载成绩数据"""
        wb = load_workbook(file_path, data_only=True)
        sheet = wb.active
        
        # 提取六年级数据
        for row_idx in range(10, 17):
            class_num = sheet.cell(row_idx, 3).value
            if class_num and class_num != '年级':
                self.grade_data['grade_6'].append({
                    '班级': class_num,
                    '语文教师': sheet.cell(row_idx, 10).value,
                    '语文估分': float(sheet.cell(row_idx, 13).value or 0),
                    '数学教师': sheet.cell(row_idx, 15).value,
                    '数学估分': float(sheet.cell(row_idx, 18).value or 0),
                    '英语教师': sheet.cell(row_idx, 20).value,
                    '英语估分': float(sheet.cell(row_idx, 23).value or 0),
                })
        
        # 提取七年级数据
        for row_idx in range(19, 26):
            class_num = sheet.cell(row_idx, 3).value
            if class_num and class_num != '年级':
                self.grade_data['grade_7'].append({
                    '班级': class_num,
                    '语文教师': sheet.cell(row_idx, 10).value,
                    '语文估分': float(sheet.cell(row_idx, 13).value or 0),
                    '数学教师': sheet.cell(row_idx, 15).value,
                    '数学估分': float(sheet.cell(row_idx, 18).value or 0),
                    '英语教师': sheet.cell(row_idx, 20).value,
                    '英语估分': float(sheet.cell(row_idx, 23).value or 0),
                })
        
        # 提取八年级数据
        # 注意：Excel中八年级科目顺序是 语文、数学、英语、物理、化学、道法、历史
        for row_idx in range(28, 35):
            class_num = sheet.cell(row_idx, 3).value
            if class_num and class_num != '年级':
                self.grade_data['grade_8'].append({
                    '班级': class_num,
                    '语文教师': sheet.cell(row_idx, 10).value,
                    '语文估分': float(sheet.cell(row_idx, 13).value or 0),
                    '数学教师': sheet.cell(row_idx, 15).value,
                    '数学估分': float(sheet.cell(row_idx, 18).value or 0),
                    '英语教师': sheet.cell(row_idx, 20).value,
                    '英语估分': float(sheet.cell(row_idx, 23).value or 0),
                    '物理教师': sheet.cell(row_idx, 25).value,
                    '物理估分': float(sheet.cell(row_idx, 28).value or 0),
                    '化学教师': sheet.cell(row_idx, 30).value,
                    '化学估分': float(sheet.cell(row_idx, 33).value or 0),
                    '道法教师': sheet.cell(row_idx, 35).value,
                    '道法估分': float(sheet.cell(row_idx, 38).value or 0),
                    '历史教师': sheet.cell(row_idx, 40).value,
                    '历史估分': float(sheet.cell(row_idx, 43).value or 0),
                })
        
        # 提取九年级数据
        for row_idx in range(37, 42):
            class_num = sheet.cell(row_idx, 3).value
            if class_num and '年级' not in str(class_num):
                self.grade_data['grade_9'].append({
                    '班级': class_num,
                    '语文教师': sheet.cell(row_idx, 10).value,
                    '语文估分': float(sheet.cell(row_idx, 13).value or 0),
                    '数学教师': sheet.cell(row_idx, 15).value,
                    '数学估分': float(sheet.cell(row_idx, 18).value or 0),
                    '英语教师': sheet.cell(row_idx, 20).value,
                    '英语估分': float(sheet.cell(row_idx, 23).value or 0),
                    '历史教师': sheet.cell(row_idx, 25).value,
                    '历史估分': float(sheet.cell(row_idx, 28).value or 0),
                    '物理教师': sheet.cell(row_idx, 30).value,
                    '物理估分': float(sheet.cell(row_idx, 33).value or 0),
                    '化学教师': sheet.cell(row_idx, 35).value,
                    '化学估分': float(sheet.cell(row_idx, 38).value or 0),
                    '道法教师': sheet.cell(row_idx, 40).value,
                    '道法估分': float(sheet.cell(row_idx, 43).value or 0),
                    '跨学科教师': sheet.cell(row_idx, 45).value,
                    '跨学科估分': float(sheet.cell(row_idx, 48).value or 0),
                })
    
    def load_teacher_order(self, file_path, password=None):
        """加载教师顺序"""
        if password:
            with open(file_path, 'rb') as f:
                file = msoffcrypto.OfficeFile(f)
                file.load_key(password=password)
                decrypted = io.BytesIO()
                file.decrypt(decrypted)
                decrypted.seek(0)
                wb = load_workbook(decrypted, data_only=True)
        else:
            wb = load_workbook(file_path, data_only=True)
        
        ws = wb.active
        
        for row_idx in range(4, ws.max_row + 1):
            teacher_name = ws.cell(row_idx, 4).value
            if teacher_name and isinstance(teacher_name, str) and teacher_name.strip():
                self.teacher_order.append(teacher_name.strip())
    
    def calculate_performance(self, data, subject, tier_classes, grade_level, grade_name):
        """计算单个科目的绩效"""
        base_bonus = {'A': 600, 'B': 400, 'C': 0}[grade_level]
        teacher_key = f'{subject}教师'
        score_key = f'{subject}估分'
        
        tier_data = []
        parallel_data = []
        
        for item in data:
            class_num = item['班级']
            teacher = item.get(teacher_key)
            score = item.get(score_key, 0)
            
            if not teacher:
                continue
            
            if isinstance(class_num, str) and '九' in class_num:
                class_key = class_num
            else:
                class_key = class_num
            
            if class_key in tier_classes:
                tier_data.append((class_num, teacher, score))
            else:
                parallel_data.append((class_num, teacher, score))
        
        result = {}
        
        if tier_data:
            tier_scores = [s for _, _, s in tier_data]
            max_tier_score = max(tier_scores)
            
            for class_num, teacher, score in tier_data:
                diff = max_tier_score - score
                
                if grade_level == 'A':
                    if diff >= 4:
                        bonus = 0
                    elif diff >= 3:
                        bonus = 200
                    elif diff >= 2:
                        bonus = 400
                    else:
                        bonus = base_bonus
                elif grade_level == 'B':
                    if diff > 4:
                        bonus = 0
                    elif diff > 3:
                        bonus = 200
                    else:
                        bonus = base_bonus
                else:
                    bonus = 0
                
                if teacher not in result:
                    result[teacher] = []
                result[teacher].append({
                    '年级': grade_name,
                    '科目': subject,
                    '档位': grade_level,
                    '班级': class_num,
                    '分数': score,
                    '类型': '分层班',
                    '差距': diff,
                    '绩效': bonus
                })
        
        if parallel_data:
            parallel_scores = [s for _, _, s in parallel_data]
            max_parallel_score = max(parallel_scores)
            
            for class_num, teacher, score in parallel_data:
                diff = max_parallel_score - score
                
                if grade_level == 'A':
                    if diff >= 4:
                        bonus = 0
                    elif diff >= 3:
                        bonus = 200
                    elif diff >= 2:
                        bonus = 400
                    else:
                        bonus = base_bonus
                elif grade_level == 'B':
                    if diff > 4:
                        bonus = 0
                    elif diff > 3:
                        bonus = 200
                    else:
                        bonus = base_bonus
                else:
                    bonus = 0
                
                if teacher not in result:
                    result[teacher] = []
                result[teacher].append({
                    '年级': grade_name,
                    '科目': subject,
                    '档位': grade_level,
                    '班级': class_num,
                    '分数': score,
                    '类型': '平行班',
                    '差距': diff,
                    '绩效': bonus
                })
        
        return result
    
    def calculate_all_performance(self):
        """计算所有教师的绩效"""
        grade_names = {
            'grade_6': '六年级',
            'grade_7': '七年级',
            'grade_8': '八年级',
            'grade_9': '九年级'
        }
        
        for grade_key, config in self.grade_config.items():
            grade_name = grade_names[grade_key]
            data = self.grade_data[grade_key]
            tier_classes = config['tier_classes']
            
            for subject, level in config['subjects']:
                result = self.calculate_performance(
                    data, subject, tier_classes, level, grade_name
                )
                
                for teacher, classes in result.items():
                    if teacher not in self.all_performance:
                        self.all_performance[teacher] = []
                    self.all_performance[teacher].extend(classes)
    
    def generate_detailed_excel(self, output_path):
        """生成详细版Excel报表"""
        wb = Workbook()
        ws = wb.active
        ws.title = "教师绩效汇总（详细版）"
        
        title_font = Font(bold=True, size=14, color="FFFFFF")
        title_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, size=11, color="FFFFFF")
        header_fill = PatternFill(start_color="5B9BD5", end_color="5B9BD5", fill_type="solid")
        total_font = Font(bold=True, size=11, color="FF0000")
        total_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        ws.merge_cells('A1:K1')
        ws['A1'] = '2025学年第一学期 阶段练习 教师绩效汇总表（详细版）'
        ws['A1'].font = title_font
        ws['A1'].fill = title_fill
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 30
        
        headers = ['序号', '教师姓名', '年级', '科目', '档位', '班级', '分数', '类型', '差距', '绩效', '总计']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(3, col, header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        
        ws.row_dimensions[3].height = 25
        
        current_row = 4
        teacher_index = 1
        total_performance = 0
        
        for order_name in self.teacher_order:
            actual_name = self.name_mapping.get(order_name, order_name)
            
            if actual_name in self.all_performance:
                classes = self.all_performance[actual_name]
                teacher_total = sum(c['绩效'] for c in classes)
                total_performance += teacher_total
                
                classes_sorted = sorted(classes, key=lambda x: (x['年级'], x['科目'], x['班级']))
                
                first_row = current_row
                
                for c in classes_sorted:
                    ws.cell(current_row, 1, teacher_index)
                    ws.cell(current_row, 2, actual_name)
                    ws.cell(current_row, 3, c['年级'])
                    ws.cell(current_row, 4, c['科目'])
                    ws.cell(current_row, 5, c['档位'])
                    ws.cell(current_row, 6, str(c['班级']))
                    ws.cell(current_row, 7, c['分数'])
                    ws.cell(current_row, 8, c['类型'])
                    ws.cell(current_row, 9, round(c['差距'], 2))
                    ws.cell(current_row, 10, c['绩效'])
                    
                    for col in range(1, 12):
                        ws.cell(current_row, col).alignment = Alignment(horizontal='center', vertical='center')
                        ws.cell(current_row, col).border = border
                    
                    current_row += 1
                
                if len(classes_sorted) > 1:
                    ws.merge_cells(f'A{first_row}:A{current_row-1}')
                    ws.merge_cells(f'B{first_row}:B{current_row-1}')
                    ws.merge_cells(f'K{first_row}:K{current_row-1}')
                
                ws.cell(first_row, 11, teacher_total)
                ws.cell(first_row, 11).font = total_font
                ws.cell(first_row, 11).fill = total_fill
                ws.cell(first_row, 11).alignment = Alignment(horizontal='center', vertical='center')
                ws.cell(first_row, 11).border = border
                
                teacher_index += 1
        
        current_row += 1
        ws.merge_cells(f'A{current_row}:J{current_row}')
        ws.cell(current_row, 1, f'总计: {teacher_index-1}位教师，总绩效: {total_performance}元')
        ws.cell(current_row, 1).font = Font(bold=True, size=12)
        ws.cell(current_row, 1).fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        ws.cell(current_row, 1).alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[current_row].height = 25
        
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 10
        ws.column_dimensions['D'].width = 10
        ws.column_dimensions['E'].width = 8
        ws.column_dimensions['F'].width = 10
        ws.column_dimensions['G'].width = 10
        ws.column_dimensions['H'].width = 10
        ws.column_dimensions['I'].width = 10
        ws.column_dimensions['J'].width = 10
        ws.column_dimensions['K'].width = 12
        
        wb.save(output_path)
    
    def generate_summary_excel(self, output_path):
        """生成简洁版Excel报表"""
        wb = Workbook()
        ws = wb.active
        ws.title = "教师绩效汇总（简洁版）"
        
        title_font = Font(bold=True, size=14, color="FFFFFF")
        title_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, size=11, color="FFFFFF")
        header_fill = PatternFill(start_color="5B9BD5", end_color="5B9BD5", fill_type="solid")
        high_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        mid_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        low_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        ws.merge_cells('A1:E1')
        ws['A1'] = '2025学年第一学期 阶段练习 教师绩效汇总表（简洁版）'
        ws['A1'].font = title_font
        ws['A1'].fill = title_fill
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 30
        
        headers = ['序号', '教师姓名', '任教年级/科目', '总绩效', '备注']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(3, col, header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        
        ws.row_dimensions[3].height = 25
        
        current_row = 4
        teacher_index = 1
        total_performance = 0
        processed_teachers = set()
        
        for order_name in self.teacher_order:
            if order_name in processed_teachers:
                continue
            
            actual_name = self.name_mapping.get(order_name, order_name)
            
            if actual_name in self.all_performance:
                processed_teachers.add(order_name)
                
                classes = self.all_performance[actual_name]
                teacher_total = sum(c['绩效'] for c in classes)
                total_performance += teacher_total
                
                grades_subjects = set()
                for c in classes:
                    grades_subjects.add(f"{c['年级']}{c['科目']}")
                teaching_info = '、'.join(sorted(grades_subjects))
                
                ws.cell(current_row, 1, teacher_index)
                ws.cell(current_row, 1).alignment = Alignment(horizontal='center', vertical='center')
                ws.cell(current_row, 1).border = border
                
                ws.cell(current_row, 2, actual_name)
                ws.cell(current_row, 2).alignment = Alignment(horizontal='center', vertical='center')
                ws.cell(current_row, 2).border = border
                ws.cell(current_row, 2).font = Font(bold=True)
                
                ws.cell(current_row, 3, teaching_info)
                ws.cell(current_row, 3).alignment = Alignment(horizontal='left', vertical='center')
                ws.cell(current_row, 3).border = border
                
                ws.cell(current_row, 4, teacher_total)
                ws.cell(current_row, 4).alignment = Alignment(horizontal='center', vertical='center')
                ws.cell(current_row, 4).border = border
                ws.cell(current_row, 4).font = Font(bold=True, size=11)
                
                if teacher_total >= 1500:
                    ws.cell(current_row, 4).fill = high_fill
                    ws.cell(current_row, 5, "优秀")
                elif teacher_total >= 800:
                    ws.cell(current_row, 4).fill = mid_fill
                    ws.cell(current_row, 5, "良好")
                elif teacher_total > 0:
                    ws.cell(current_row, 5, "一般")
                else:
                    ws.cell(current_row, 4).fill = low_fill
                    ws.cell(current_row, 5, "需改进")
                
                ws.cell(current_row, 5).alignment = Alignment(horizontal='center', vertical='center')
                ws.cell(current_row, 5).border = border
                
                teacher_index += 1
                current_row += 1
        
        current_row += 1
        ws.merge_cells(f'A{current_row}:C{current_row}')
        ws.cell(current_row, 1, f'总计: {teacher_index-1}位教师')
        ws.cell(current_row, 1).font = Font(bold=True, size=12)
        ws.cell(current_row, 1).fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        ws.cell(current_row, 1).alignment = Alignment(horizontal='center', vertical='center')
        
        ws.cell(current_row, 4, total_performance)
        ws.cell(current_row, 4).font = Font(bold=True, size=12, color="FF0000")
        ws.cell(current_row, 4).fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        ws.cell(current_row, 4).alignment = Alignment(horizontal='center', vertical='center')
        
        ws.merge_cells(f'E{current_row}:E{current_row}')
        ws.cell(current_row, 5).fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        
        ws.row_dimensions[current_row].height = 25
        
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 35
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 12
        
        wb.save(output_path)
    
    def get_summary_stats(self):
        """获取统计数据"""
        total_teachers = len(self.all_performance)
        total_performance = sum(sum(c['绩效'] for c in classes) for classes in self.all_performance.values())
        avg_performance = total_performance / total_teachers if total_teachers > 0 else 0
        
        high_performers = []
        mid_performers = []
        low_performers = []
        zero_performers = []
        
        for teacher, classes in self.all_performance.items():
            total = sum(c['绩效'] for c in classes)
            if total >= 1500:
                high_performers.append((teacher, total))
            elif total >= 800:
                mid_performers.append((teacher, total))
            elif total > 0:
                low_performers.append((teacher, total))
            else:
                zero_performers.append((teacher, total))
        
        return {
            'total_teachers': total_teachers,
            'total_performance': total_performance,
            'avg_performance': avg_performance,
            'high_performers': sorted(high_performers, key=lambda x: -x[1]),
            'mid_performers': mid_performers,
            'low_performers': low_performers,
            'zero_performers': zero_performers
        }


class GradeConfigDialog:
    """档位配置对话框"""
    
    def __init__(self, parent):
        self.result = None
        self.dialog = tk.Toplevel(parent)
        self.dialog.title("科目档位配置")
        self.dialog.geometry("650x600")
        self.dialog.resizable(False, False)
        
        # 使对话框模态
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        self.setup_ui()
        
        # 居中显示
        self.dialog.update_idletasks()
        x = (self.dialog.winfo_screenwidth() // 2) - (650 // 2)
        y = (self.dialog.winfo_screenheight() // 2) - (600 // 2)
        self.dialog.geometry(f'650x600+{x}+{y}')
    
    def setup_ui(self):
        """设置界面"""
        # 标题
        title_frame = tk.Frame(self.dialog, bg="#5B9BD5", height=50)
        title_frame.pack(fill=tk.X)
        title_frame.pack_propagate(False)
        
        tk.Label(
            title_frame,
            text="请选择各年级各科目的档位",
            font=("微软雅黑", 14, "bold"),
            bg="#5B9BD5",
            fg="white"
        ).pack(pady=12)
        
        # 说明
        info_frame = tk.Frame(self.dialog, bg="#FFF9E6", height=60)
        info_frame.pack(fill=tk.X, padx=10, pady=10)
        info_frame.pack_propagate(False)
        
        tk.Label(
            info_frame,
            text="档位说明：A档=600元基础分  B档=400元基础分  C档=0元\n请根据本次考试的实际情况选择每门学科的档位",
            font=("微软雅黑", 9),
            bg="#FFF9E6",
            fg="#856404",
            justify=tk.LEFT
        ).pack(pady=10, padx=10)
        
        # 滚动区域
        canvas = tk.Canvas(self.dialog, bg="white")
        scrollbar = ttk.Scrollbar(self.dialog, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="white")
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # 档位选择器
        self.grade_widgets = {}
        
        grades_info = [
            ('六年级', 'grade_6', ['语文', '数学', '英语']),
            ('七年级', 'grade_7', ['语文', '数学', '英语']),
            ('八年级', 'grade_8', ['语文', '数学', '英语', '历史', '物理', '化学', '道法']),
            ('九年级', 'grade_9', ['语文', '数学', '英语', '历史', '物理', '化学', '道法', '跨学科'])
        ]
        
        for grade_name, grade_key, subjects in grades_info:
            # 年级标题
            grade_frame = tk.LabelFrame(
                scrollable_frame,
                text=grade_name,
                font=("微软雅黑", 11, "bold"),
                bg="white",
                padx=15,
                pady=10
            )
            grade_frame.pack(fill=tk.X, padx=20, pady=10)
            
            self.grade_widgets[grade_key] = {}
            
            # 科目档位选择
            for i, subject in enumerate(subjects):
                subject_frame = tk.Frame(grade_frame, bg="white")
                subject_frame.pack(fill=tk.X, pady=5)
                
                tk.Label(
                    subject_frame,
                    text=f"{subject}:",
                    font=("微软雅黑", 10),
                    bg="white",
                    width=8,
                    anchor=tk.W
                ).pack(side=tk.LEFT, padx=(0, 10))
                
                var = tk.StringVar(value="B")  # 默认B档
                self.grade_widgets[grade_key][subject] = var
                
                for level in ['A', 'B', 'C']:
                    rb = tk.Radiobutton(
                        subject_frame,
                        text=f"{level}档",
                        variable=var,
                        value=level,
                        font=("微软雅黑", 10),
                        bg="white",
                        activebackground="white"
                    )
                    rb.pack(side=tk.LEFT, padx=10)
        
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=10)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, padx=(0, 10), pady=10)
        
        # 底部按钮
        button_frame = tk.Frame(self.dialog, bg="white")
        button_frame.pack(fill=tk.X, padx=10, pady=15)
        
        tk.Button(
            button_frame,
            text="使用默认档位",
            command=self.use_default,
            bg="#C5C5C5",
            fg="black",
            font=("微软雅黑", 11),
            width=15,
            height=2
        ).pack(side=tk.LEFT, padx=10)
        
        tk.Button(
            button_frame,
            text="确认并继续",
            command=self.confirm,
            bg="#70AD47",
            fg="white",
            font=("微软雅黑", 11, "bold"),
            width=15,
            height=2
        ).pack(side=tk.RIGHT, padx=10)
    
    def use_default(self):
        """使用默认档位"""
        defaults = {
            'grade_6': {'语文': 'A', '数学': 'B', '英语': 'B'},
            'grade_7': {'语文': 'B', '数学': 'B', '英语': 'B'},
            'grade_8': {'语文': 'B', '数学': 'B', '英语': 'B', '历史': 'B', 
                       '物理': 'A', '化学': 'A', '道法': 'C'},
            'grade_9': {'语文': 'B', '数学': 'A', '英语': 'A', '历史': 'A',
                       '物理': 'A', '化学': 'A', '道法': 'A', '跨学科': 'A'}
        }
        
        for grade_key, subjects in defaults.items():
            for subject, level in subjects.items():
                if grade_key in self.grade_widgets and subject in self.grade_widgets[grade_key]:
                    self.grade_widgets[grade_key][subject].set(level)
    
    def confirm(self):
        """确认配置"""
        self.result = {}
        
        for grade_key, subjects in self.grade_widgets.items():
            self.result[grade_key] = {
                'subjects': [(subject, var.get()) for subject, var in subjects.items()]
            }
        
        self.dialog.destroy()
    
    def get_result(self):
        """获取结果"""
        self.dialog.wait_window()
        return self.result


class PerformanceCalculatorGUI:
    """图形界面"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("教师绩效自动计算系统 v2.0")
        self.root.geometry("800x700")
        self.root.resizable(False, False)
        
        # 变量
        self.score_file = tk.StringVar()
        self.order_file = tk.StringVar()
        self.password = tk.StringVar(value="esfl7006")
        self.output_dir = tk.StringVar()
        
        self.calculator = None
        self.grade_config = None
        
        self.setup_ui()
    
    def setup_ui(self):
        """设置界面"""
        # 标题
        title_frame = tk.Frame(self.root, bg="#4472C4", height=60)
        title_frame.pack(fill=tk.X)
        title_frame.pack_propagate(False)
        
        title_label = tk.Label(
            title_frame,
            text="教师绩效自动计算系统 v2.0",
            font=("微软雅黑", 18, "bold"),
            bg="#4472C4",
            fg="white"
        )
        title_label.pack(pady=15)
        
        # 主内容区域
        main_frame = tk.Frame(self.root, padx=20, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 文件选择区域
        file_frame = tk.LabelFrame(main_frame, text="文件选择", font=("微软雅黑", 11, "bold"), padx=10, pady=10)
        file_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 成绩文件
        tk.Label(file_frame, text="成绩数据文件:", font=("微软雅黑", 10)).grid(row=0, column=0, sticky=tk.W, pady=5)
        tk.Entry(file_frame, textvariable=self.score_file, width=50).grid(row=0, column=1, padx=5, pady=5)
        tk.Button(file_frame, text="选择文件", command=self.select_score_file, bg="#5B9BD5", fg="white", width=10).grid(row=0, column=2, pady=5)
        
        # 教师顺序文件
        tk.Label(file_frame, text="教师顺序文件:", font=("微软雅黑", 10)).grid(row=1, column=0, sticky=tk.W, pady=5)
        tk.Entry(file_frame, textvariable=self.order_file, width=50).grid(row=1, column=1, padx=5, pady=5)
        tk.Button(file_frame, text="选择文件", command=self.select_order_file, bg="#5B9BD5", fg="white", width=10).grid(row=1, column=2, pady=5)
        
        # 密码
        tk.Label(file_frame, text="文件密码 (如有):", font=("微软雅黑", 10)).grid(row=2, column=0, sticky=tk.W, pady=5)
        tk.Entry(file_frame, textvariable=self.password, width=50, show="*").grid(row=2, column=1, padx=5, pady=5)
        
        # 输出目录
        tk.Label(file_frame, text="输出目录:", font=("微软雅黑", 10)).grid(row=3, column=0, sticky=tk.W, pady=5)
        tk.Entry(file_frame, textvariable=self.output_dir, width=50).grid(row=3, column=1, padx=5, pady=5)
        tk.Button(file_frame, text="选择目录", command=self.select_output_dir, bg="#5B9BD5", fg="white", width=10).grid(row=3, column=2, pady=5)
        
        # 进度条
        self.progress = ttk.Progressbar(main_frame, length=760, mode='indeterminate')
        self.progress.pack(pady=10)
        
        # 按钮区域
        button_frame = tk.Frame(main_frame)
        button_frame.pack(pady=10)
        
        tk.Button(
            button_frame,
            text="配置档位",
            command=self.config_grades,
            bg="#FF8C00",
            fg="white",
            font=("微软雅黑", 12, "bold"),
            width=15,
            height=2
        ).pack(side=tk.LEFT, padx=10)
        
        self.calc_button = tk.Button(
            button_frame,
            text="开始计算",
            command=self.start_calculation,
            bg="#70AD47",
            fg="white",
            font=("微软雅黑", 12, "bold"),
            width=15,
            height=2
        )
        self.calc_button.pack(side=tk.LEFT, padx=10)
        
        tk.Button(
            button_frame,
            text="清空",
            command=self.clear_all,
            bg="#C5C5C5",
            fg="black",
            font=("微软雅黑", 12),
            width=15,
            height=2
        ).pack(side=tk.LEFT, padx=10)
        
        # 日志区域
        log_frame = tk.LabelFrame(main_frame, text="运行日志", font=("微软雅黑", 11, "bold"), padx=10, pady=10)
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=15,
            font=("Consolas", 9),
            bg="#F5F5F5"
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # 底部状态栏
        self.status_label = tk.Label(
            self.root,
            text="就绪 - 请先配置档位，再选择文件开始计算",
            font=("微软雅黑", 9),
            bg="#E7E6E6",
            anchor=tk.W,
            relief=tk.SUNKEN
        )
        self.status_label.pack(side=tk.BOTTOM, fill=tk.X)
        
        # 默认输出目录为桌面
        desktop = os.path.join(os.path.expanduser("~"), "Desktop")
        self.output_dir.set(desktop)
        
        self.log("系统已启动")
        self.log("提示: 请先点击【配置档位】按钮设置各科目档位")
        self.log("提示: 如不配置将使用默认档位")
    
    def config_grades(self):
        """配置档位"""
        dialog = GradeConfigDialog(self.root)
        result = dialog.get_result()
        
        if result:
            self.grade_config = result
            self.log("\n" + "="*60)
            self.log("档位配置已更新:")
            self.log("="*60)
            
            grade_names = {
                'grade_6': '六年级',
                'grade_7': '七年级',
                'grade_8': '八年级',
                'grade_9': '九年级'
            }
            
            for grade_key, config in result.items():
                grade_name = grade_names.get(grade_key, grade_key)
                subjects_str = ', '.join([f"{s}({l}档)" for s, l in config['subjects']])
                self.log(f"{grade_name}: {subjects_str}")
            
            self.log("="*60)
            self.log("✓ 档位配置完成，可以开始计算了\n")
            self.set_status("档位已配置，请选择文件开始计算")
    
    def select_score_file(self):
        """选择成绩文件"""
        filename = filedialog.askopenfilename(
            title="选择成绩数据文件",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if filename:
            self.score_file.set(filename)
            self.log(f"已选择成绩文件: {os.path.basename(filename)}")
    
    def select_order_file(self):
        """选择教师顺序文件"""
        filename = filedialog.askopenfilename(
            title="选择教师顺序文件",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if filename:
            self.order_file.set(filename)
            self.log(f"已选择顺序文件: {os.path.basename(filename)}")
    
    def select_output_dir(self):
        """选择输出目录"""
        dirname = filedialog.askdirectory(title="选择输出目录")
        if dirname:
            self.output_dir.set(dirname)
            self.log(f"输出目录: {dirname}")
    
    def log(self, message):
        """添加日志"""
        self.log_text.insert(tk.END, f"{message}\n")
        self.log_text.see(tk.END)
        self.root.update()
    
    def set_status(self, status):
        """设置状态栏"""
        self.status_label.config(text=status)
        self.root.update()
    
    def clear_all(self):
        """清空所有输入"""
        self.score_file.set("")
        self.order_file.set("")
        self.password.set("esfl7006")
        desktop = os.path.join(os.path.expanduser("~"), "Desktop")
        self.output_dir.set(desktop)
        self.log_text.delete(1.0, tk.END)
        self.grade_config = None
        self.log("已清空所有输入")
        self.log("提示: 请重新配置档位")
    
    def validate_inputs(self):
        """验证输入"""
        if not self.grade_config:
            result = messagebox.askyesno(
                "提示",
                "您还没有配置档位，是否使用默认档位？\n\n默认档位：\n六年级: 语文A档, 数学B档, 英语B档\n七年级: 语文B档, 数学B档, 英语B档\n八年级: 语文B档, 数学B档, 英语B档, 历史B档, 物理A档, 化学A档, 道法C档\n九年级: 语文B档, 其他科目全部A档"
            )
            if not result:
                return False
            self.log("使用默认档位配置")
        
        if not self.score_file.get():
            messagebox.showerror("错误", "请选择成绩数据文件")
            return False
        if not self.order_file.get():
            messagebox.showerror("错误", "请选择教师顺序文件")
            return False
        if not self.output_dir.get():
            messagebox.showerror("错误", "请选择输出目录")
            return False
        if not os.path.exists(self.score_file.get()):
            messagebox.showerror("错误", "成绩数据文件不存在")
            return False
        if not os.path.exists(self.order_file.get()):
            messagebox.showerror("错误", "教师顺序文件不存在")
            return False
        if not os.path.exists(self.output_dir.get()):
            messagebox.showerror("错误", "输出目录不存在")
            return False
        return True
    
    def start_calculation(self):
        """开始计算"""
        if not self.validate_inputs():
            return
        
        # 在新线程中执行计算
        thread = threading.Thread(target=self.do_calculation)
        thread.daemon = True
        thread.start()
    
    def do_calculation(self):
        """执行计算（在线程中）"""
        try:
            self.calc_button.config(state=tk.DISABLED)
            self.progress.start()
            self.set_status("正在计算...")
            
            self.log("\n" + "="*60)
            self.log("开始计算教师绩效")
            self.log("="*60)
            
            # 创建计算器
            self.calculator = PerformanceCalculator()
            
            # 应用档位配置
            if self.grade_config:
                self.calculator.update_grade_config(self.grade_config)
            
            # 加载成绩数据
            self.log("正在读取成绩数据...")
            self.set_status("正在读取成绩数据...")
            self.calculator.load_score_data(self.score_file.get())
            self.log(f"✓ 成绩数据加载完成")
            self.log(f"  六年级: {len(self.calculator.grade_data['grade_6'])}个班")
            self.log(f"  七年级: {len(self.calculator.grade_data['grade_7'])}个班")
            self.log(f"  八年级: {len(self.calculator.grade_data['grade_8'])}个班")
            self.log(f"  九年级: {len(self.calculator.grade_data['grade_9'])}个班")
            
            # 加载教师顺序
            self.log("\n正在读取教师顺序...")
            self.set_status("正在读取教师顺序...")
            password = self.password.get() if self.password.get() else None
            self.calculator.load_teacher_order(self.order_file.get(), password)
            self.log(f"✓ 教师顺序加载完成，共 {len(self.calculator.teacher_order)} 位教师")
            
            # 计算绩效
            self.log("\n正在计算教师绩效...")
            self.set_status("正在计算教师绩效...")
            self.calculator.calculate_all_performance()
            self.log(f"✓ 绩效计算完成，共 {len(self.calculator.all_performance)} 位教师")
            
            # 生成报表
            output_dir = self.output_dir.get()
            detailed_path = os.path.join(output_dir, "教师绩效汇总表_详细版.xlsx")
            summary_path = os.path.join(output_dir, "教师绩效汇总表_简洁版.xlsx")
            
            self.log("\n正在生成详细版报表...")
            self.set_status("正在生成详细版报表...")
            self.calculator.generate_detailed_excel(detailed_path)
            self.log(f"✓ 详细版报表已保存")
            
            self.log("\n正在生成简洁版报表...")
            self.set_status("正在生成简洁版报表...")
            self.calculator.generate_summary_excel(summary_path)
            self.log(f"✓ 简洁版报表已保存")
            
            # 显示统计信息
            stats = self.calculator.get_summary_stats()
            
            self.log("\n" + "="*60)
            self.log("统计摘要")
            self.log("="*60)
            self.log(f"参与教师总数: {stats['total_teachers']}人")
            self.log(f"总绩效: {stats['total_performance']}元")
            self.log(f"平均绩效: {stats['avg_performance']:.0f}元/人")
            self.log(f"\n绩效分布:")
            self.log(f"  优秀(≥1500元): {len(stats['high_performers'])}人")
            self.log(f"  良好(800-1499元): {len(stats['mid_performers'])}人")
            self.log(f"  一般(1-799元): {len(stats['low_performers'])}人")
            self.log(f"  零绩效: {len(stats['zero_performers'])}人")
            
            if stats['high_performers']:
                self.log(f"\n🏆 优秀教师TOP 5:")
                for i, (teacher, total) in enumerate(stats['high_performers'][:5], 1):
                    self.log(f"  {i}. {teacher}: {total}元")
            
            if stats['zero_performers']:
                self.log(f"\n⚠️  零绩效教师 ({len(stats['zero_performers'])}人):")
                for teacher, _ in stats['zero_performers']:
                    subjects = set()
                    for c in self.calculator.all_performance[teacher]:
                        subjects.add(f"{c['年级']}{c['科目']}")
                    self.log(f"  - {teacher} ({', '.join(subjects)})")
            
            self.log("\n" + "="*60)
            self.log("✅ 所有任务完成！")
            self.log(f"详细版报表: {detailed_path}")
            self.log(f"简洁版报表: {summary_path}")
            self.log("="*60)
            
            self.progress.stop()
            self.set_status("计算完成")
            self.calc_button.config(state=tk.NORMAL)
            
            # 显示完成对话框
            result = messagebox.askyesno(
                "完成",
                f"绩效计算完成！\n\n总计: {stats['total_teachers']}位教师\n总绩效: {stats['total_performance']}元\n\n是否打开输出目录？"
            )
            if result:
                os.startfile(output_dir)
            
        except Exception as e:
            self.progress.stop()
            self.set_status("计算出错")
            self.calc_button.config(state=tk.NORMAL)
            self.log(f"\n❌ 错误: {str(e)}")
            import traceback
            self.log(traceback.format_exc())
            messagebox.showerror("错误", f"计算过程中出现错误:\n{str(e)}")


def main():
    root = tk.Tk()
    app = PerformanceCalculatorGUI(root)
    root.mainloop()


if __name__ == '__main__':
    main()

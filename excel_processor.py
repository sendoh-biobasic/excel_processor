import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import pandas as pd
import openpyxl
from datetime import datetime
import re
import os
import json
from collections import deque

class ExcelProcessorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel库存处理系统 V11.5")
        self.root.geometry("1200x900")

        self.files = {'prepack': None, 'sap': None, 'biochemical': None}
        self.suffix_cycle = ['W', 'T', 'J']
        self.suffix_index = 0
        self.special_letter_map = {}
        self.next_special_letter_idx = 0
        self.history_path = "lot_history_db.json"
        self.used_lots = self.load_history()

        # 核心替换映射表 (完全保留)
        self.replacement_config = {
            "A610013-0000": ["A800012-0000"], "A800081-0000": ["B810033-0000", "B800381-0000"],
            "A502040-0000": ["B830009-0000"], "A600232-0000": ["A100854-0000"],
            "A813004-0000": ["A813001-0000"], "A801611-0000": ["A601611-0000"],
            "A800252-0000": ["A504112-0000"], "A600198-0000": ["A110694-0000"],
            "A803280-0000": ["A805530-0000"], "A600213-0000": ["A100226-0000"],
            "A614272-0000": ["A614270-0000"], "A803617-0000": ["A610266-0000"],
            "1000487-0000": ["A800613-0000"], "A600277-0000": ["A500529-0000"],
            "A610481-0000": ["A110530-0000"], "A100179-0000": ["A610052-0000"],
            "A600802-0000": ["A800802-0000"], "A600214-0000": ["1011451-0000"],
            "A600641-0000": ["A212133-0000"], "A633000-0000": ["1000569-0000"],
            "A600332-0000": ["A500023-0000"], "A100497-0000": ["A610492-0000"],
            "B100235-0000": ["A421872-0000"], "B600009-0000": ["B600511-0000"],
            "C510003-0000": ["C510003-0050"], "A620046-0000": ["A611001-0000"],
            "A640046-0000": ["A611002-0000"], "A660046-0000": ["A611003-0000"],
            "A680046-0000": ["A611004-0000"], "A610425-0000": ["A100754-0000"],
            "A610319-0000": ["A610318-0000", "A812074-0000"], "B800089-0000": ["B800078-0000"],
            "A100231-0000": ["A503039-0000"], "A604950-0000": ["A111184-0000"],
            "A201130-0000": ["A201157-0000"], "A610093-0000": ["A600092-0000"],
            "A600658-0000": ["A201160-0000"], "A600808-0000": ["A606505-0000"],
            "A610360-0000": ["A620336-0000"], "A620360-0000": ["A212258-0000"],
            "A600920-0000": ["A202543-0000"], "A610329-0000": ["A201219-0000"],
            "A600148-0000": ["A212212-0000"], "A500566-0000": ["A202365-0000"],
            "A610235-0000": ["A202433-0000"], "A800196-0000": ["A501492-0000", "A600194-0000"],
            "A212024-0000": ["A212025-0000"], "A500244-0000": ["A610244-0000", "A800244-0000"],
            "A600264-0000": ["A212045-0000"], "A620234-0000": ["A212254-0000"],
            "A600265-0000": ["A212046-0000"], "A600095-0000": ["A212252-0000"],
            "A607036-0000": ["A212077-0000"], "A600219-0000": ["A212168-0000"],
            "A610044-0000": ["A212204-0000"], "A600884-0000": ["A212139-0000"],
            "A212085-0000": ["A212208-0000"], "A610103-0000": ["A212092-0000"],
            "A600433-0000": ["A212226-0000"], "A600131-0000": ["A212096-0000"],
            "A600486-0000": ["A212100-0000"], "A600335-0000": ["A212117-0000"],
            "A610185-0000": ["A202397-0000"], "A600034-0000": ["A212147-0000"],
            "A212137-0000": ["A212230-0000"], "A620043-0000": ["A212240-0000"],
            "A500795-0000": ["A212236-0000"], "A600569-0000": ["A212120-0000"],
            "A609764-0000": ["A600908-0000"], "A600806-0000": ["A610330-0000"],
            "A610514-0000": ["A610504-0000"], "B610010-0000": ["B300689-0000"],
            "F808196-0000": ["F848196-0000", "F611581-0000"], "F810217-0000": ["F611217-0000"],
            "F601999-0000": ["F601500-0000"], "F616011-0000": ["F516017-0000"],
            "F616010-0000": ["F516018-0000"], "F616009-0000": ["F516019-0000"],
            "F519071-0000": ["F619071-0000"], "F600960-0000": ["F600960-0010", "F601960-0000"],
            "G882127-0000": ["F600127-0000"], "F990008-0000": ["F606001-0000"],
            "F606002-0000": ["F606005-0000"], "Z008831-0000": ["F606006-0000"],
            "Z008832-0000": ["F606007-0000"], "F990004-0000": ["F605113-0000"],
            "1001678-0000": ["F605115-0000"], "1001676-0000": ["1002298-0000"],
            "F990102-0000": ["F990025-0000"], "Z007614-0000": ["A810274-0000"],
            "F615105-0000": ["F870005-0000"], "A610228-0000": ["A100524-0000"],
            "A600445-0000": ["A800445-0000"], "A610447-0000": ["A810447-0000"],
        }
        self.replacement_graph = self.build_bidirectional_graph()
        self.setup_ui()

    def build_bidirectional_graph(self):
        adj = {}
        for key, vals in self.replacement_config.items():
            k = key.strip().upper()
            if k not in adj: adj[k] = set()
            for v in vals:
                v_up = v.strip().upper()
                if v_up not in adj: adj[v_up] = set()
                adj[k].add(v_up)
                adj[v_up].add(k)
        return adj

    def get_all_linked_codes(self, start_code):
        start_code = start_code.upper()
        if start_code not in self.replacement_graph: return [start_code]
        visited = {start_code}; queue = deque([start_code]); results = []
        while queue:
            curr = queue.popleft(); results.append(curr)
            for neighbor in self.replacement_graph[curr]:
                if neighbor not in visited: visited.add(neighbor); queue.append(neighbor)
        return results

    def setup_ui(self):
        tk.Label(self.root, text="Excel库存处理系统 V11.5", font=("微软雅黑", 20, "bold"), pady=10).pack()
        files_frame = tk.LabelFrame(self.root, text="文件选择", padx=15, pady=10)
        files_frame.pack(padx=20, pady=5, fill="x")
        self.labels = {}
        ftypes = [('prepack', 'QF 70 Prepack Log'), ('sap', 'SAP Inventory'), ('biochemical', 'Biochemical Label')]
        for i, (key, name) in enumerate(ftypes):
            tk.Label(files_frame, text=f"{name}:").grid(row=i, column=0, sticky="w", pady=2)
            self.labels[key] = tk.Label(files_frame, text="未选择文件", fg="gray")
            self.labels[key].grid(row=i, column=1, padx=10, sticky="w")
            tk.Button(files_frame, text="选择文件", command=lambda k=key: self.select_file(k)).grid(row=i, column=2)

        tk.Button(self.root, text="执行分配任务", font=("微软雅黑", 12, "bold"), bg="#4CAF50", fg="white",
                  padx=30, pady=8, command=self.process_excel).pack(pady=10)

        self.result_text = scrolledtext.ScrolledText(self.root, height=30, width=140, bg="#ffffff", fg="#000000",
                                                     font=("Consolas", 10))
        self.result_text.pack(padx=20, pady=10, fill="both", expand=True)

    def select_file(self, k):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.files[k] = path
            self.labels[k].config(text=path.split('/')[-1], fg="green")

    def load_history(self):
        if os.path.exists(self.history_path):
            try:
                with open(self.history_path, 'r') as f: return set(json.load(f))
            except: return set()
        return set()

    def save_history(self):
        with open(self.history_path, 'w') as f: json.dump(list(self.used_lots), f)

    def log(self, msg, level="INFO"):
        prefix = {"INFO": "    ", "SUCCESS": "[OK]", "WARN": "[!!]", "FAIL": "[ER]"}.get(level, "    ")
        self.result_text.insert(tk.END, f"{prefix} {msg}\n")
        self.result_text.see(tk.END)

    def convert_to_grams(self, value, unit, loc_info=""):
        if pd.isna(value): return 0.0
        try:
            numeric_part = "".join(re.findall(r"[\d\.]+", str(value)))
            if not numeric_part: return 0.0
            val_num = float(numeric_part)
        except:
            self.log(f"数值解析异常: 位置[{loc_info}], 内容[{value}]", "WARN")
            return 0.0
        u_str = str(unit).lower().strip()
        conv = {'kg': 1000, 'g': 1, 'mg': 0.001, 'ug': 1e-6, 'l': 1000, 'ml': 1, 'ul': 0.001}
        return val_num * conv.get(u_str, 1)

    def clean_item_name(self, name_str):
        if pd.isna(name_str): return ""
        return str(name_str).strip().split('(')[0].split('.')[0].strip()

    def generate_special_lot(self, item_name):
        now = datetime.now()
        year_code = chr(ord('U') + (now.year - 2026))
        m_code = str(now.month) if now.month <= 9 else {10: 'A', 11: 'B', 12: 'C'}.get(now.month)
        day_code = now.strftime("%d")
        prefix_6 = item_name[:6]
        if prefix_6 not in self.special_letter_map:
            self.special_letter_map[prefix_6] = chr(ord('A') + self.next_special_letter_idx)
            self.next_special_letter_idx += 1
        diff_letter = self.special_letter_map[prefix_6]
        base_8 = f"{year_code}{m_code}{day_code}{diff_letter}R0W"
        suffix_loop = self.suffix_cycle[self.suffix_index]
        self.suffix_index = (self.suffix_index + 1) % 3
        for i in range(26):
            cand = f"{base_8}{suffix_loop}{chr(65 + i)}"
            if cand not in self.used_lots: self.used_lots.add(cand); return cand
        return base_8 + suffix_loop + "Z"

    def process_excel(self):
        if not all(self.files.values()):
            messagebox.showerror("错误", "请选择所有Excel文件"); return
        self.result_text.delete(1.0, tk.END)
        self.special_letter_map = {}; self.next_special_letter_idx = 0
        try:
            packing_list = pd.read_excel(self.files['prepack'], sheet_name='Tracy', skiprows=4, header=None)
            sap_database = pd.read_excel(self.files['prepack'], sheet_name='SAP database', skiprows=2, header=None)
            template = pd.read_excel(self.files['prepack'], sheet_name='Template', skiprows=2, header=None)
            sap_inventory = pd.read_excel(self.files['sap'], sheet_name='Sheet1', skiprows=2, header=None)
            biochemical_wb = openpyxl.load_workbook(self.files['biochemical'])
            print_sheet = biochemical_wb['PRINT']

            stock_pool = {}
            for idx, s_row in sap_inventory.iterrows():
                mat_full = str(s_row[0]).strip().upper()
                raw_batch_id = str(s_row[4]).strip() if not pd.isna(s_row[4]) else "UNKNOWN"
                g_val = self.convert_to_grams(s_row[6], s_row[5], loc_info=f"SAP库(行{idx + 3})")
                if g_val > 0:
                    if mat_full not in stock_pool: stock_pool[mat_full] = []
                    stock_pool[mat_full].append({'batch_id': raw_batch_id, 'weight': g_val})

            sap_db_dict = {str(r[3]).strip().upper(): str(r[0]).strip().upper() for _, r in sap_database.iterrows() if len(r) > 3}
            new_rows = []

            for idx, row in packing_list.iterrows():
                row_num = idx + 6
                item_raw = row[1] if len(row) > 1 and not pd.isna(row[1]) else None
                if item_raw is None or str(item_raw).upper() == 'ITEM': continue

                item_str = str(item_raw).strip().upper()
                try:
                    t_str = "".join(re.findall(r"[\d\.]+", str(row[6]))) if len(row) > 6 else "0"
                    target_qty = int(round(float(t_str))) if t_str else 0
                    m_str = "".join(re.findall(r"[\d\.]+", str(row[2]))) if len(row) > 2 else "0"
                    min_qty = int(round(float(m_str))) if m_str else 0
                except:
                    self.log(f"行{row_num}: 数量格式解析失败，跳过", "FAIL"); continue

                if target_qty <= 0: continue

                self.log(f"{'=' * 60}")
                self.log(f"【处理第 {row_num} 行】 物料: {item_str} (需{target_qty}/最少{min_qty})")

                raw_code = sap_db_dict.get(item_str)
                if not raw_code:
                    self.log(f"匹配中断: 该物料未定义 SAP Code", "FAIL"); continue

                std_code = raw_code.split('-')[0] + "-0000"
                search_path = self.get_all_linked_codes(std_code)
                self.log(f"搜索Code路径: {search_path}")

                size, unit = None, None
                for sc in search_path:
                    for _, t_row in template.iterrows():
                        if str(t_row[0]).strip().upper() in [sc, raw_code]:
                            size, unit = t_row[2], t_row[3]; break
                    if size: break

                if not size:
                    self.log(f"规格缺失: Template 未找到 {std_code} 的包装规格", "FAIL"); continue
                single_g = self.convert_to_grams(size, unit, loc_info=f"Template {std_code}")

                best_match = None
                # 第一轮：完全满足
                for scode in search_path:
                    if scode in stock_pool:
                        for entry in stock_pool[scode]:
                            possible = int(entry['weight'] // single_g)
                            if possible >= target_qty:
                                best_match = {'batch_id': entry['batch_id'], 'can_make': target_qty, 'entry': entry,
                                              'type': 'PERFECT', 'found_code': scode}
                                break
                            else:
                                self.log(f"  - 批次 [{entry['batch_id']}] (Code:{scode}): 可做 {possible} 个 -> 不足目标", "INFO")
                    if best_match: break

                # 第二轮：降级满足
                if not best_match:
                    self.log(f"进入第二轮检索: 寻找满足最小要求 {min_qty} 的批次...")
                    for scode in search_path:
                        if scode in stock_pool:
                            for entry in stock_pool[scode]:
                                possible = int(entry['weight'] // single_g)
                                if possible >= min_qty:
                                    best_match = {'batch_id': entry['batch_id'], 'can_make': possible, 'entry': entry,
                                                  'type': 'MIN_REACH', 'found_code': scode}
                                    break
                        if best_match: break

                # --- 提示建议逻辑 (仅在失败时触发) ---
                if not best_match:
                    self.log(f"提示: 按照当前规格 {size}{unit} 未找到满足最小产量的库存。", "WARN")
                    suggestions = []
                    for scode in search_path:
                        if scode in stock_pool:
                            for entry in stock_pool[scode]:
                                suggestions.append(f"Code:[{scode}] 批号:[{entry['batch_id']}] 剩余:{entry['weight']:.2f}g")
                    if suggestions:
                        self.log("【库存建议】以下批次虽不满足规格需求，但SAP中有余货可参考：", "INFO")
                        for s in suggestions: self.log(f"  -> {s}", "INFO")

                lot_res = None
                is_special = (item_str.startswith("SD7") or item_str.startswith("AD7")) and item_str != "SD7002"

                if is_special:
                    lot_res = self.generate_special_lot(item_str)
                    if best_match:
                        best_match['entry']['weight'] -= (best_match['can_make'] * single_g)
                        self.log(f"特殊件分配成功: 使用批次 [{best_match['batch_id']}]", "SUCCESS")
                    else:
                        best_match = {'can_make': target_qty}
                        self.log(f"特殊件强刷: 无库存，强行设为 {target_qty}", "WARN")
                else:
                    if best_match:
                        best_match['entry']['weight'] -= (best_match['can_make'] * single_g)
                        clean_pre = re.sub(r'[^A-Za-z0-9]', '', str(best_match['batch_id']))[:8].upper().ljust(8, '0')
                        s_loop = self.suffix_cycle[self.suffix_index]; self.suffix_index = (self.suffix_index + 1) % 3
                        for i in range(26):
                            cand = f"{clean_pre}{s_loop}{chr(65 + i)}"
                            if cand not in self.used_lots: lot_res = cand; self.used_lots.add(cand); break

                        m_type = "完美覆盖" if best_match['type'] == 'PERFECT' else f"降级满足({best_match['can_make']}个)"
                        # 这里保留了你要求的最后两行详细输出
                        self.log(f"决策成功: 使用 Code[{best_match['found_code']}] 的批次 [{best_match['batch_id']}] | {m_type}", "SUCCESS")
                        self.log(f"生成批号: {lot_res} | 该库存剩余: {best_match['entry']['weight']:.3f}g")
                    else:
                        self.log(f"最终结果: 库存无法满足最小需求 {min_qty}，该行已跳过", "FAIL")

                if lot_res:
                    new_rows.append([datetime.now().strftime('%Y/%m/%d'), "", self.clean_item_name(item_raw), f"{size}{unit}", best_match['can_make'], lot_res])

            if new_rows:
                curr = print_sheet.max_row + 1
                for r in new_rows:
                    for i, val in enumerate(r, 1): print_sheet.cell(row=curr, column=i, value=val)
                    curr += 1
                self.save_history(); biochemical_wb.save(self.files['biochemical'])
                messagebox.showinfo("完成", f"成功处理 {len(new_rows)} 条数据")
        except Exception as e:
            messagebox.showerror("运行异常", f"系统崩溃: {str(e)}")

if __name__ == "__main__":
    root = tk.Tk(); app = ExcelProcessorApp(root); root.mainloop()
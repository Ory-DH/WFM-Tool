import os
import re
import math
import pandas as pd
import numpy as np
import customtkinter as ctk
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from tkinter import filedialog, messagebox
from datetime import datetime, timedelta

ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

class WFMApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("WFM SLA Outlook - Advanced Engine")
        self.geometry("1450x900")
        
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.sidebar_frame = ctk.CTkFrame(self, width=320, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(13, weight=1)
        
        self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="WFM Studio Optimizer", font=ctk.CTkFont(size=20, weight="bold"))
        self.logo_label.grid(row=0, column=0, padx=20, pady=(20, 10))
        
        self.fct_path = ctk.StringVar()
        self.btn_fct = ctk.CTkButton(self.sidebar_frame, text="Load Forecast (Excel)", command=self.load_fct)
        self.btn_fct.grid(row=1, column=0, padx=20, pady=10)
        
        self.lbl_fct = ctk.CTkLabel(self.sidebar_frame, textvariable=self.fct_path, font=ctk.CTkFont(size=10), text_color="gray")
        self.lbl_fct.grid(row=2, column=0, padx=20, pady=(0, 10))

        self.sch_paths = []
        self.sch_path_var = ctk.StringVar(value="No schedules loaded")
        self.btn_sch = ctk.CTkButton(self.sidebar_frame, text="Load Schedules (TXT/CSV)", command=self.load_sch)
        self.btn_sch.grid(row=3, column=0, padx=20, pady=10)
        
        self.lbl_sch = ctk.CTkLabel(self.sidebar_frame, textvariable=self.sch_path_var, font=ctk.CTkFont(size=10), text_color="gray")
        self.lbl_sch.grid(row=4, column=0, padx=20, pady=(0, 20))

        # Target Market Selector
        ctk.CTkLabel(self.sidebar_frame, text="Target Markets:", font=ctk.CTkFont(weight="bold")).grid(row=5, column=0, pady=(10, 0))
        self.market_checkboxes = {}
        mkt_frame = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        mkt_frame.grid(row=6, column=0, padx=20, pady=(5, 10))
        for i, m in enumerate(["FR", "UK", "ES", "IT"]):
            var = ctk.BooleanVar(value=True)
            chk = ctk.CTkCheckBox(mkt_frame, text=m, variable=var, width=50)
            chk.grid(row=0, column=i, padx=5)
            self.market_checkboxes[m] = var

        # Date Range Selector
        ctk.CTkLabel(self.sidebar_frame, text="Date Range:", font=ctk.CTkFont(weight="bold")).grid(row=7, column=0, pady=(10, 0))
        date_frame = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        date_frame.grid(row=8, column=0, padx=20, pady=(5, 15))
        self.opt_date_start = ctk.CTkOptionMenu(date_frame, width=120, values=["Select Schedule"])
        self.opt_date_start.grid(row=0, column=0, padx=5)
        self.opt_date_end = ctk.CTkOptionMenu(date_frame, width=120, values=["Select Schedule"])
        self.opt_date_end.grid(row=0, column=1, padx=5)

        self.lbl_mod = ctk.CTkLabel(self.sidebar_frame, text="Global Modifiers", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_mod.grid(row=9, column=0, padx=20, pady=10)

        self.mod_frame = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        self.mod_frame.grid(row=10, column=0, padx=20, pady=0, sticky="ew")
        self.mod_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self.mod_frame, text="Volume Mod (%):").grid(row=0, column=0, sticky="w", pady=5)
        self.entry_vol_mod = ctk.CTkEntry(self.mod_frame, width=80)
        self.entry_vol_mod.insert(0, "0")
        self.entry_vol_mod.grid(row=0, column=1, pady=5, sticky="e")

        ctk.CTkLabel(self.mod_frame, text="Unplanned Absence (%):").grid(row=1, column=0, sticky="w", pady=5)
        self.entry_absence = ctk.CTkEntry(self.mod_frame, width=80)
        self.entry_absence.insert(0, "5")
        self.entry_absence.grid(row=1, column=1, pady=5, sticky="e")
        
        self.chk_backoffice = ctk.CTkCheckBox(self.sidebar_frame, text="Include Backoffice as Active")
        self.chk_backoffice.grid(row=11, column=0, padx=20, pady=20)

        self.btn_run = ctk.CTkButton(self.sidebar_frame, text="Run SLA Outlook", command=self.run_simulation, fg_color="green", hover_color="darkgreen")
        self.btn_run.grid(row=12, column=0, padx=20, pady=20)

        # ---------------- MAIN CONTENT (TABS) ---------------- #
        self.tabview = ctk.CTkTabview(self)
        self.tabview.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")

        self.tab_dashboard = self.tabview.add("Dashboard")
        self.tab_market = self.tabview.add("Market Config")

        self.setup_dashboard_tab()
        self.setup_market_config_tab()

    def setup_dashboard_tab(self):
        self.tab_dashboard.grid_columnconfigure(0, weight=3)
        self.tab_dashboard.grid_columnconfigure(1, weight=1)
        self.tab_dashboard.grid_rowconfigure(1, weight=1)

        self.lbl_main_title = ctk.CTkLabel(self.tab_dashboard, text="SLA Heatmap Outlook (Aggregated to 30m)", font=ctk.CTkFont(size=20, weight="bold"))
        self.lbl_main_title.grid(row=0, column=0, columnspan=2, sticky="w", padx=10, pady=10)

        self.plot_frame = ctk.CTkFrame(self.tab_dashboard)
        self.plot_frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=10)

        self.side_summary_frame = ctk.CTkFrame(self.tab_dashboard, width=320)
        self.side_summary_frame.grid(row=1, column=1, sticky="nsew", padx=10, pady=10)
        self.side_summary_frame.grid_propagate(False)

        lbl_side_title = ctk.CTkLabel(self.side_summary_frame, text="Daily SLA Trends", font=ctk.CTkFont(size=16, weight="bold"))
        lbl_side_title.pack(anchor="w", padx=15, pady=10)

        self.scroll_summary = ctk.CTkScrollableFrame(self.side_summary_frame, fg_color="transparent")
        self.scroll_summary.pack(fill="both", expand=True, padx=5, pady=5)
        
        lbl_empty = ctk.CTkLabel(self.scroll_summary, text="No simulation results yet.\nRun the simulation to calculate.", text_color="gray")
        lbl_empty.pack(pady=20)

    def setup_market_config_tab(self):
        self.tab_market.grid_columnconfigure(0, weight=1)
        
        lbl = ctk.CTkLabel(self.tab_market, text="Market Global Constraints", font=ctk.CTkFont(size=20, weight="bold"))
        lbl.grid(row=0, column=0, sticky="w", padx=10, pady=10)

        msg = ctk.CTkLabel(self.tab_market, text="Configure target AHT, Concurrency, Occupancy, and Opening times per market.\nEmail remains 24/7 automatically.", justify="left", text_color="gray")
        msg.grid(row=1, column=0, sticky="w", padx=10, pady=(0, 20))

        header_frame = ctk.CTkFrame(self.tab_market, fg_color="transparent")
        header_frame.grid(row=2, column=0, sticky="ew", padx=10)
        header_frame.grid_columnconfigure(tuple(range(9)), weight=1)

        headers = ["Market", "Wkdy Open", "Wkdy Close", "Wknd Open", "Wknd Close", "Phone AHT(m)", "Chat AHT(m)", "Chat Conc", "Occ (%)"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(header_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, pady=5)

        self.market_vars = {}
        target_markets = [
            ("FR", "07:00", "22:00", "07:00", "22:00", "12", "15", "2", "85"),
            ("UK", "07:30", "22:00", "07:30", "22:00", "10", "14", "2", "85"),
            ("ES", "07:30", "22:30", "07:30", "18:00", "11", "13", "1.5", "85"),
            ("IT", "07:30", "22:00", "07:30", "18:00", "11", "13", "2", "85")
        ]

        self.markets_frame = ctk.CTkFrame(self.tab_market, fg_color="transparent")
        self.markets_frame.grid(row=3, column=0, sticky="ew", padx=10)
        self.markets_frame.grid_columnconfigure(tuple(range(9)), weight=1)

        for i, (mkt, wd_o, wd_c, we_o, we_c, pt, ct, cc, occ) in enumerate(target_markets):
            ctk.CTkLabel(self.markets_frame, text=mkt).grid(row=i, column=0, pady=10)
            
            v_wdo = ctk.StringVar(value=wd_o)
            v_wdc = ctk.StringVar(value=wd_c)
            v_weo = ctk.StringVar(value=we_o)
            v_wec = ctk.StringVar(value=we_c)
            v_pt = ctk.StringVar(value=pt)
            v_ct = ctk.StringVar(value=ct)
            v_cc = ctk.StringVar(value=cc)
            v_occ = ctk.StringVar(value=occ)
            
            ctk.CTkEntry(self.markets_frame, textvariable=v_wdo, width=70).grid(row=i, column=1, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_wdc, width=70).grid(row=i, column=2, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_weo, width=70).grid(row=i, column=3, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_wec, width=70).grid(row=i, column=4, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_pt, width=70).grid(row=i, column=5, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_ct, width=70).grid(row=i, column=6, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_cc, width=70).grid(row=i, column=7, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_occ, width=70).grid(row=i, column=8, padx=5)

            self.market_vars[mkt] = {
                "wd_o": v_wdo, "wd_c": v_wdc, "we_o": v_weo, "we_c": v_wec,
                "ph_aht": v_pt, "ch_aht": v_ct, "ch_conc": v_cc, "occ": v_occ
            }
            
    def load_fct(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if file_path:
            self.fct_path.set(file_path)

    def load_sch(self):
        file_paths = filedialog.askopenfilenames(filetypes=[("Text/CSV Files", "*.txt *.csv")])
        if file_paths:
            self.sch_paths = list(file_paths)
            self.sch_path_var.set(f"{len(self.sch_paths)} files selected")
            try:
                self.update_date_menus()
            except Exception as e:
                messagebox.showerror("Error", f"Failed to extract dates: {str(e)}")

    def extract_unique_dates(self):
        unique_dates = set()
        for path in self.sch_paths:
            try:
                with open(path, 'r', encoding='utf-8') as f:
                    content = f.read()
            except UnicodeDecodeError:
                try:
                    with open(path, 'r', encoding='utf-16') as f:
                        content = f.read()
                except:
                    continue
            dates_found = re.findall(r'\b\d{2}/\d{2}/\d{4}\b', content)
            for d in dates_found:
                try:
                    dt = datetime.strptime(d, '%m/%d/%Y')
                    unique_dates.add(dt.strftime('%Y-%m-%d'))
                except:
                    pass
        return sorted(list(unique_dates))

    def update_date_menus(self):
        dates = self.extract_unique_dates()
        if dates:
            self.opt_date_start.configure(values=dates)
            self.opt_date_start.set(dates[0])
            self.opt_date_end.configure(values=dates)
            self.opt_date_end.set(dates[min(len(dates)-1, 6)])

    # ---------------- MATHEMATICS ---------------- #
    def erlang_c_sla(self, agents, volume, aht, target_time, interval_sec=900):
        if volume <= 0: return 1.0
        if agents <= 0: return 0.0
            
        intensity = (volume * aht) / interval_sec
        
        a_floor = int(math.floor(agents))
        a_ceil = int(math.ceil(agents))
        
        def calc_single_sla(num_agents):
            if num_agents <= intensity: return 0.0
            
            inv_b = 1.0
            for i in range(1, num_agents + 1):
                inv_b = 1.0 + inv_b * (i / intensity)
            b = 1.0 / inv_b
            
            prob_delay = b / (1 - (intensity / num_agents) * (1 - b))
            prob_delay = max(0.0, min(1.0, prob_delay))
            
            power = -(num_agents - intensity) * (target_time / aht)
            pr_wait_gt_target = prob_delay * math.exp(power)
            
            sla = 1.0 - pr_wait_gt_target
            return max(0.0, min(1.0, sla))
            
        if a_floor == a_ceil:
            return calc_single_sla(a_floor)
            
        sla_floor = calc_single_sla(a_floor)
        sla_ceil = calc_single_sla(a_ceil)
        
        fraction = agents - a_floor
        sla = sla_floor + fraction * (sla_ceil - sla_floor)
        return max(0.0, min(1.0, sla))

    def calc_req_agents(self, volume, aht, target_time, target_sla=0.80, interval_sec=900):
        if volume <= 0: return 0.0
        intensity = (volume * aht) / interval_sec
        agents = max(1, int(math.floor(intensity)))
        while True:
            sla_val = self.erlang_c_sla(agents, volume, aht, target_time, interval_sec)
            if sla_val >= target_sla:
                return agents
            agents += 1
            if agents > intensity + 300: # Safety upper bound
                return agents



    # ---------------- PARSING ---------------- #
    def parse_time_offs(self):
        return [
            "bereavement", "bypass pto", "callout", "circumcision", "family care",
            "holiday", "maternity", "no call no show", "paternity", "pto", 
            "sick leave", "suspended", "technical pto", "the break tun", "unpaid time off"
        ]

    def parse_fct(self, filepath):
        df = pd.read_excel(filepath)
        df.columns = [c.strip() for c in df.columns]
        
        records = []
        for _, row in df.iterrows():
            try:
                dt = pd.to_datetime(row.get('Local Increment'))
                if pd.isna(dt): continue
            except: continue
                
            camp = str(row.get('Campaign Name', '')).upper()
            mkt = 'Unknown'
            for test_m in ['FR', 'UK', 'ES', 'IT']:
                if test_m in camp:
                    mkt = test_m
                    break
            
            q = str(row.get('Queue Name', '')).lower()
            if "chat" in q: chn = "Chat"
            elif "email" in q: chn = "Email"
            else: chn = "Phone"
            
            vol = float(row.get('Call Volume', 0)) if pd.notna(row.get('Call Volume')) and str(row.get('Call Volume')).strip() else 0.0
            aht = float(row.get('AHT', 0)) if pd.notna(row.get('AHT')) and str(row.get('AHT')).strip() else 0.0
            
            records.append({'Interval': dt, 'Market': mkt, 'Channel': chn, 'Volume': vol, 'AHT': aht})
            
        return pd.DataFrame(records)

    def parse_verint_schedule(self, filepath):
        try:
            with open(filepath, 'r', encoding='utf-8') as f: lines = f.readlines()
        except UnicodeDecodeError:
            with open(filepath, 'r', encoding='utf-16') as f: lines = f.readlines()
                
        header = [x.strip() for x in lines[0].strip('\n').split('\t')]
        records = []
        current_date_str = None
        for line in lines[1:]:
            parts = line.strip('\n').split('\t')
            if len(parts) == 1 and re.match(r'\d{2}/\d{2}/\d{4}', parts[0]):
                current_date_str = parts[0]
            elif len(parts) >= 8:
                rec = {header[i]: parts[i] if i < len(parts) else "" for i in range(len(header))}
                if 'Date' not in rec: rec['Date'] = current_date_str
                records.append(rec)
        return pd.DataFrame(records)

    def process_supply_fte(self, df_sch):
        time_offs = self.parse_time_offs()
        supply = {}

        for _, row in df_sch.iterrows():
            s_period = str(row.get('Scheduling Period', '')).upper()
            mkt = 'Unknown'
            for test_m in ['FR', 'UK', 'ES', 'IT']:
                if test_m in s_period:
                    mkt = test_m
                    break
            
            shift_assign = str(row.get('Shift Assignment', '')).strip()
            if not shift_assign or shift_assign.lower() == 'off': continue
                
            shift_assign_lower = shift_assign.lower()
            sched_per_lower = str(row.get('Scheduling Period', '')).strip().lower()
            skills_text = shift_assign_lower + " " + sched_per_lower
            
            if "phone" in skills_text and "chat" in skills_text: primary_chn = "Dual"
            elif "phone" in skills_text: primary_chn = "Phone"
            elif "chat" in skills_text: primary_chn = "Chat"
            elif "email" in skills_text: primary_chn = "Email"
            else: primary_chn = "Dual"  # fallback for weighted deficit to allocate appropriately
                
            times = re.findall(r'\d{2}/\d{2}/\d{4} \d{1,2}:\d{2} [AP]M', shift_assign)
            if len(times) == 2:
                try:
                    s_start = datetime.strptime(times[0], '%m/%d/%Y %I:%M %p')
                    s_end = datetime.strptime(times[1], '%m/%d/%Y %I:%M %p')
                except: continue
            else: continue
                
            shift_events = str(row.get('Shift Events', '')).split(';')
            events = []
            for ev_str in shift_events:
                ev_str = ev_str.strip()
                if not ev_str: continue
                ev_times = re.findall(r'\d{2}/\d{2}/\d{4} \d{1,2}:\d{2} [AP]M', ev_str)
                if len(ev_times) == 2:
                    try:
                        e_s = datetime.strptime(ev_times[0], '%m/%d/%Y %I:%M %p')
                        e_e = datetime.strptime(ev_times[1], '%m/%d/%Y %I:%M %p')
                        e_name = ev_str[:ev_str.find(ev_times[0])].strip(' .').lower()
                        events.append({'name': e_name, 'start': e_s, 'end': e_e})
                    except: pass
                        
            current = s_start
            while current < s_end:
                interval_end = current + timedelta(minutes=15)
                midpoint = current + timedelta(minutes=7, seconds=30)
                
                state = "Productive"
                active_chn = primary_chn
                
                for ev in events:
                    if ev['start'] <= midpoint < ev['end']:
                        if any(t_off in ev['name'] for t_off in time_offs):
                            state = "OOF"
                        elif "phone" in ev['name'] and "chat" in ev['name']:
                            state, active_chn = "Productive", "Dual"
                        elif "phone" in ev['name']:
                            state, active_chn = "Productive", "Phone"
                        elif "chat" in ev['name']:
                            state, active_chn = "Productive", "Chat"
                        elif "email" in ev['name']:
                            state, active_chn = "Productive", "Email"
                        else:
                            state = "Shrinkage_InOffice"
                        break
                
                if state == "Productive":
                    if active_chn == "Backoffice" and not self.chk_backoffice.get():
                        pass 
                    else:
                        if active_chn == "Backoffice": active_chn = "Phone" # Default mapped fallback
                        key = (mkt, active_chn, current)
                        supply[key] = supply.get(key, 0.0) + 1.0
                
                current = interval_end
        
        return pd.DataFrame([
            {'Market': k[0], 'Channel': k[1], 'Interval': k[2], 'FTE': v}
            for k, v in supply.items()
        ])

    def run_simulation(self):
        self.tabview.set("Dashboard")
        fct = self.fct_path.get()
        if not fct or not self.sch_paths:
            messagebox.showwarning("Warning", "Please strictly load both forecast file and schedule file(s) to proceed.")
            return
            
        try:
            target_markets = [m for m, var in self.market_checkboxes.items() if var.get()]

            market_hours = {}
            for mkt, vars in self.market_vars.items():
                market_hours[mkt] = {
                    "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                    "weekend": (vars["we_o"].get(), vars["we_c"].get())
                }

            vol_mod = float(self.entry_vol_mod.get()) / 100.0
            abs_mod = float(self.entry_absence.get()) / 100.0

            # Execute Core Parsers
            df_forecast = self.parse_fct(fct)
            
            # Parse all schedules
            dfs_sch = []
            for sp in self.sch_paths:
                dfs_sch.append(self.parse_verint_schedule(sp))
            df_sch_raw = pd.concat(dfs_sch, ignore_index=True)

            # Filter Schedule by Target Market
            m_pattern = "|".join(target_markets) if target_markets else "XYZ_NO_MATCH"
            df_sch_raw = df_sch_raw[df_sch_raw['Scheduling Period'].str.contains(m_pattern, na=False, case=False)]
            df_forecast = df_forecast[df_forecast['Market'].isin(target_markets)]

            df_supply = self.process_supply_fte(df_sch_raw)

            # Merge Data
            if not df_supply.empty and not df_forecast.empty:
                df_supply['Date_Str'] = df_supply['Interval'].dt.strftime('%Y-%m-%d')
                valid_dt = set(df_supply['Date_Str'].unique())
                df_supply.drop(columns=['Date_Str'], inplace=True)
                
                df_forecast['Date_Str'] = df_forecast['Interval'].dt.strftime('%Y-%m-%d')
                df_forecast = df_forecast[df_forecast['Date_Str'].isin(valid_dt)]
                df_forecast = df_forecast.drop(columns=['Date_Str'])

                # Filter by explicit date entries
                start_d = self.opt_date_start.get().strip()
                end_d = self.opt_date_end.get().strip()
                if start_d == "Select Schedule" or end_d == "Select Schedule" or not start_d or not end_d:
                    messagebox.showwarning("Warning", "Please strictly load schedule file(s) first and select a date range.")
                    return
                
                start_dt = datetime.strptime(start_d, "%Y-%m-%d")
                end_dt = datetime.strptime(end_d, "%Y-%m-%d")
                
                if (end_dt - start_dt).days < 0:
                    messagebox.showerror("Error", "Start Date must be before or equal to End Date.")
                    return
                if (end_dt - start_dt).days >= 7:
                    messagebox.showwarning("Warning", f"Maximum date range is 7 days. Your selection is {(end_dt - start_dt).days + 1} days. Please limit the range to 7 days or less.")
                    return

                df_supply_pivot = df_supply.pivot_table(index=['Interval', 'Market'], columns='Channel', values='FTE', aggfunc='sum').fillna(0).reset_index()
                for c in ['Phone', 'Chat', 'Email', 'Dual']:
                    if c not in df_supply_pivot.columns: df_supply_pivot[c] = 0.0

                df_forecast_pivot = df_forecast.pivot_table(index=['Interval', 'Market'], columns='Channel', values=['Volume', 'AHT'], aggfunc='sum').fillna(0).reset_index()
                df_forecast_pivot.columns = [f"{col[0]}_{col[1]}" if col[1] else col[0] for col in df_forecast_pivot.columns]
                for c in ['Volume_Phone', 'Volume_Chat', 'Volume_Email', 'AHT_Phone', 'AHT_Chat', 'AHT_Email']:
                    if c not in df_forecast_pivot.columns: df_forecast_pivot[c] = 0.0

                df_sim = pd.merge(df_forecast_pivot, df_supply_pivot, on=['Interval', 'Market'], how='outer').fillna(0)
                
                df_sim['Date_Str'] = df_sim['Interval'].dt.strftime('%Y-%m-%d')
                df_sim = df_sim[(df_sim['Date_Str'] >= start_d) & (df_sim['Date_Str'] <= end_d)]
                df_sim.drop(columns=['Date_Str'], inplace=True)
            else:
                messagebox.showerror("Parse Null", "One of the files resulted in zero valid records parsed after filtering.")
                return

            records = []
            for _, row in df_sim.iterrows():
                mkt = row['Market']
                dt = row['Interval']
                
                # Fetch Market Multipliers dynamically
                phone_aht = row['AHT_Phone']
                chat_aht = row['AHT_Chat']
                if mkt in self.market_vars:
                    mvars = self.market_vars[mkt]
                    val = mvars["ph_aht"].get()
                    if val.strip(): phone_aht = float(val) * 60.0 # Convert minutes to sec
                    val = mvars["ch_aht"].get()
                    if val.strip(): chat_aht = float(val) * 60.0
                    
                    try: chat_conc = float(mvars["ch_conc"].get())
                    except: chat_conc = 2.0
                    try: occ = float(mvars["occ"].get()) / 100.0
                    except: occ = 0.85
                else:
                    chat_conc = 2.0
                    occ = 0.85

                # Email Processing is removed as per requirements
                
                # Phone & Chat processing with Weighted Deficit
                phone_vol = row['Volume_Phone'] * (1 + vol_mod)
                chat_vol = row['Volume_Chat'] * (1 + vol_mod)
                phone_fte_dedicated = row['Phone'] * (1 - abs_mod)
                chat_fte_dedicated = row['Chat'] * (1 - abs_mod)
                dual_fte = row['Dual'] * (1 - abs_mod)

                req_phone = self.calc_req_agents(phone_vol, phone_aht, target_time=60, target_sla=0.80, interval_sec=900)
                req_chat_scaled = self.calc_req_agents(chat_vol, chat_aht, target_time=30, target_sla=0.80, interval_sec=900)
                req_chat = req_chat_scaled / chat_conc if chat_conc > 0 else 0

                deficit_phone = max(0.0, req_phone - phone_fte_dedicated)
                deficit_chat = max(0.0, req_chat - chat_fte_dedicated)
                
                total_deficit = deficit_phone + deficit_chat
                if total_deficit > 0:
                    alloc_phone = dual_fte * (deficit_phone / total_deficit)
                    alloc_chat = dual_fte * (deficit_chat / total_deficit)
                else:
                    total_vol = phone_vol + chat_vol
                    if total_vol > 0:
                        alloc_phone = dual_fte * (phone_vol / total_vol)
                        alloc_chat = dual_fte * (chat_vol / total_vol)
                    else:
                        alloc_phone = dual_fte * 0.5
                        alloc_chat = dual_fte * 0.5
                        
                final_phone_fte = phone_fte_dedicated + alloc_phone
                final_chat_fte = chat_fte_dedicated + alloc_chat

                # Phone SLA
                if final_phone_fte <= 0 and phone_vol <= 0:
                    sla_phone = 1.0
                elif final_phone_fte <= 0 and phone_vol > 0:
                    sla_phone = 0.0
                else:
                    sla_phone = self.erlang_c_sla(final_phone_fte, phone_vol, phone_aht, target_time=60, interval_sec=900)
                    max_occ_fte = final_phone_fte * occ
                    req_p_occ = (phone_vol * phone_aht) / 900.0
                    if req_p_occ > max_occ_fte and max_occ_fte > 0:
                        sla_phone = min(sla_phone, max_occ_fte / req_p_occ)
                
                head_variance_phone = final_phone_fte - req_phone
                records.append({'Interval': dt, 'Market': mkt, 'Channel': 'Phone', 'Volume': phone_vol, 'AHT': phone_aht, 'FTE': final_phone_fte, 'SLA': sla_phone, 'Head_Variance': head_variance_phone})

                # Chat SLA
                if final_chat_fte <= 0 and chat_vol <= 0:
                    sla_chat = 1.0
                elif final_chat_fte <= 0 and chat_vol > 0:
                    sla_chat = 0.0
                else:
                    agents_scaled = final_chat_fte * chat_conc
                    sla_chat = self.erlang_c_sla(agents_scaled, chat_vol, chat_aht, target_time=30, interval_sec=900)
                    max_occ_slots = agents_scaled * occ
                    req_c_occ = (chat_vol * chat_aht) / 900.0
                    if req_c_occ > max_occ_slots and max_occ_slots > 0:
                        sla_chat = min(sla_chat, max_occ_slots / req_c_occ)
                
                head_variance_chat = final_chat_fte - req_chat
                records.append({'Interval': dt, 'Market': mkt, 'Channel': 'Chat', 'Volume': chat_vol, 'AHT': chat_aht, 'FTE': final_chat_fte, 'SLA': sla_chat, 'Head_Variance': head_variance_chat})

            df_merged = pd.DataFrame(records)
            
            # Apply Market Working Hours Filter (Emails stay 24h)
            valid_rows = []
            for _, row in df_merged.iterrows():
                is_val = True
                mkt = row['Market']
                if mkt in market_hours and row['Channel'] != 'Email':
                    dt = row['Interval']
                    is_weekend = dt.weekday() >= 5
                    o, c = market_hours[mkt]["weekend"] if is_weekend else market_hours[mkt]["weekday"]
                    tm = dt.strftime('%H:%M')
                    if tm < o or tm >= c:
                        is_val = False
                valid_rows.append(is_val)
            
            df_merged = df_merged[valid_rows]

            # ---------------- PLOT PROCESSING ---------------- #
            df_merged['Market_Channel'] = df_merged['Market'] + " " + df_merged['Channel']
            
            # Create Overall aggregation
            df_overall = df_merged.copy()
            df_overall['Channel'] = 'Overall'
            df_overall['Market_Channel'] = df_overall['Market'] + " Overall"
            
            # Combine Back for calculating aggregated averages properly
            df_extended = pd.concat([df_merged, df_overall], ignore_index=True)
            
            # Calculate Daily SLA across ALL channels first (including Email)
            daily_slas = []
            for mc, group in df_extended.groupby('Market_Channel'):
                vol_sum = group['Volume'].sum()
                if vol_sum > 0:
                    val = np.average(group['SLA'], weights=group['Volume'])
                else:
                    val = group['SLA'].mean()
                daily_slas.append({'30min': 'Daily SLA', 'Market_Channel': mc, 'SLA': val})

            # Calculate Daily SLA PER DATE in the selected range for the sidebar panel
            df_extended['Date_Label'] = df_extended['Interval'].dt.strftime('%Y-%m-%d')
            daily_by_date = {}
            for (dt_lbl, mc), group in df_extended.groupby(['Date_Label', 'Market_Channel']):
                vol_sum = group['Volume'].sum()
                if vol_sum > 0:
                    val = np.average(group['SLA'], weights=group['Volume'])
                else:
                    val = group['SLA'].mean()
                if dt_lbl not in daily_by_date:
                    daily_by_date[dt_lbl] = []
                daily_by_date[dt_lbl].append((mc, val))

            # Clear previous side summary entries
            for widget in self.scroll_summary.winfo_children():
                widget.destroy()
                
            if not daily_by_date:
                lbl_empty = ctk.CTkLabel(self.scroll_summary, text="No simulation results yet.\nRun the simulation to calculate.", text_color="gray")
                lbl_empty.pack(pady=20)
            else:
                for date_str in sorted(daily_by_date.keys()):
                    card = ctk.CTkFrame(self.scroll_summary, fg_color="#ffffff", corner_radius=6)
                    card.pack(fill="x", pady=6, padx=5)
                    
                    lbl_date = ctk.CTkLabel(card, text=date_str, font=ctk.CTkFont(size=13, weight="bold"), text_color="black")
                    lbl_date.pack(anchor="w", padx=10, pady=(6, 2))
                    
                    items = daily_by_date[date_str]
                    items_sorted = sorted(items, key=lambda x: (1 if "Overall" in x[0] else 0, x[0]))
                    
                    for channel_str, sla_val in items_sorted:
                        row_f = ctk.CTkFrame(card, fg_color="transparent")
                        row_f.pack(fill="x", padx=10, pady=2)
                        
                        lbl_chn = ctk.CTkLabel(row_f, text=channel_str, font=ctk.CTkFont(size=11), text_color="black")
                        lbl_chn.pack(side="left")
                        
                        color = "#4CAF50" if sla_val >= 0.8 else ("#FF9800" if sla_val >= 0.6 else "#F44336")
                        lbl_val = ctk.CTkLabel(row_f, text=f"{sla_val * 100:.1f}%", font=ctk.CTkFont(size=11, weight="bold"), text_color=color)
                        lbl_val.pack(side="right")

            # Render custom layout
            self.render_heatmap(df_extended)

        except Exception as e:
            messagebox.showerror("Simulation Error", str(e))

    def render_heatmap(self, df):
        for widget in self.plot_frame.winfo_children(): widget.destroy()

        if df.empty:
            ctk.CTkLabel(self.plot_frame, text="No Data to display for given range/hours.").pack(fill="both")
            return

        df_plot = df[df['Channel'].isin(['Phone', 'Chat'])].copy()
        if df_plot.empty:
            ctk.CTkLabel(self.plot_frame, text="No Phone or Chat Data to display.").pack(fill="both")
            return
            
        df_plot['Date_Str'] = df_plot['Interval'].dt.strftime('%d/%m')
        df_plot['Weekday'] = df_plot['Interval'].dt.strftime('%a')
        df_plot['30min'] = df_plot['Interval'].dt.floor('30min').dt.strftime('%H:%M')

        fig, axes = plt.subplots(1, 2, figsize=(14, 8), facecolor="#f5f5f5")
        axes = np.atleast_1d(axes)
        
        channels = ['Phone', 'Chat']
        cmap = plt.get_cmap('RdYlGn')
        import matplotlib.colors as mcolors
        norm = mcolors.TwoSlopeNorm(vmin=-5, vcenter=0, vmax=5)

        for ax, chn in zip(axes, channels):
            df_c = df_plot[df_plot['Channel'] == chn]
            if df_c.empty:
                ax.axis('off')
                ax.set_title(f"No Data for {chn}")
                continue

            var_int = df_c.groupby(['Interval', '30min', 'Date_Str', 'Weekday'], as_index=False).agg({'Head_Variance': 'sum', 'Volume':'sum'})
            matrix = var_int.groupby(['30min', 'Date_Str'])['Head_Variance'].mean().unstack(level=1).fillna(0)
            dates = sorted(list(set(df_c['Date_Str'])))
            for d in dates:
                if d not in matrix.columns: matrix[d] = 0.0
            matrix = matrix[dates]
            
            def day_rollups(x):
                v = x['Volume'].sum()
                sla = np.average(x['SLA'], weights=x['Volume']) if v > 0 else x['SLA'].mean()
                aht = np.average(x['AHT'], weights=x['Volume']) / 60.0 if v > 0 else 0.0
                return pd.Series({'SL Expected': sla, 'FC': v, 'AHT': aht})
                
            rollups = df_c.groupby('Date_Str').apply(day_rollups, include_groups=False).reindex(dates).fillna(0)
            
            times = list(matrix.index)
            y_labels = times + [" ", "SL Expected", "FC", "AHT"]
            x_labels = dates
            
            data_rows = len(y_labels)
            data_cols = len(x_labels)
            
            ax.set_xlim(-1.5, data_cols)
            ax.set_ylim(data_rows, -2) 
            ax.axis('off')
            
            # Draw Title Top Bar
            mkt_label = self.opt_target_market.get() if hasattr(self, 'opt_target_market') else "Overall"
            rect = plt.Rectangle((-1.5, -2.5), data_cols + 1.5, 1, facecolor='#4b6b8c', edgecolor='white', lw=1)
            ax.add_patch(rect)
            ax.text(-1.4, -2, f"{mkt_label} {chn}", color='white', fontweight='bold', ha='left', va='center', fontsize=11)
            ax.text(0, -2, "Selected Period", color='white', fontweight='bold', ha='left', va='center', fontsize=11)
            
            # Header Row 1: Weekday
            rect = plt.Rectangle((-1.5, -1.5), 1, 1, facecolor='#b3d1ff', edgecolor='white', lw=1)
            ax.add_patch(rect)
            ax.text(-1, -1, 'Weekday', color='black', ha='center', va='center', fontsize=10)
            for j, d in enumerate(dates):
                wd = df_c[df_c['Date_Str'] == d]['Weekday'].iloc[0]
                rect = plt.Rectangle((j-0.5, -1.5), 1, 1, facecolor='#b3d1ff', edgecolor='white', lw=1)
                ax.add_patch(rect)
                ax.text(j, -1, wd, color='black', ha='center', va='center', fontsize=10)
                
            # Header Row 2: Date
            rect = plt.Rectangle((-1.5, -0.5), 1, 1, facecolor='#b3d1ff', edgecolor='white', lw=1)
            ax.add_patch(rect)
            ax.text(-1, 0, 'Time / Date', color='black', ha='center', va='center', fontsize=10)
            for j, d in enumerate(dates):
                rect = plt.Rectangle((j-0.5, -0.5), 1, 1, facecolor='#4b6b8c', edgecolor='white', lw=1)
                ax.add_patch(rect)
                ax.text(j, 0, d, color='white', fontweight='bold', ha='center', va='center', fontsize=10)
                
            # Matrix body
            for i, tm in enumerate(times):
                y = i + 1
                rect = plt.Rectangle((-1.5, y-0.5), 1, 1, facecolor='#b3d1ff', edgecolor='white', lw=1)
                ax.add_patch(rect)
                ax.text(-1, y, tm, color='black', ha='center', va='center', fontsize=9)
                
                for j, d in enumerate(dates):
                    val = matrix.at[tm, d]
                    c = cmap(norm(val))
                    rect = plt.Rectangle((j-0.5, y-0.5), 1, 1, facecolor=c, edgecolor='white', lw=1)
                    ax.add_patch(rect)
                    ax.text(j, y, f"{val:+.1f}", color='black', ha='center', va='center', fontsize=9)
            
            # Bottom section (Skip a row for spacing, so index offsets by 1 more)
            y_sl = len(times) + 2
            rect = plt.Rectangle((-1.5, y_sl-0.5), 1, 1, facecolor='#b3d1ff', edgecolor='white', lw=1)
            ax.add_patch(rect)
            ax.text(-1, y_sl, 'SL Expected', color='black', ha='center', va='center', fontsize=10)
            for j, d in enumerate(dates):
                val = rollups.at[d, 'SL Expected']
                bgcolor = "#ccffcc" if val >= 0.8 else ("#ffffcc" if val >= 0.6 else "#ffcccc")
                textcolor = "#006600" if val >= 0.8 else ("#996600" if val >= 0.6 else "#cc0000")
                rect = plt.Rectangle((j-0.5, y_sl-0.5), 1, 1, facecolor=bgcolor, edgecolor='gray', lw=1)
                ax.add_patch(rect)
                ax.text(j, y_sl, f"{val*100:.1f}%", color=textcolor, ha='center', va='center', fontsize=10, fontweight='bold')
                
            y_fc = y_sl + 1
            rect = plt.Rectangle((-1.5, y_fc-0.5), 1, 1, facecolor='#b3d1ff', edgecolor='white', lw=1)
            ax.add_patch(rect)
            ax.text(-1, y_fc, 'FC', color='black', ha='center', va='center', fontsize=10)
            for j, d in enumerate(dates):
                val = rollups.at[d, 'FC']
                rect = plt.Rectangle((j-0.5, y_fc-0.5), 1, 1, facecolor='#6baed6', edgecolor='white', lw=1)
                ax.add_patch(rect)
                ax.text(j, y_fc, f"{int(val)}", color='black', ha='center', va='center', fontsize=10)
                
            y_aht = y_fc + 1
            rect = plt.Rectangle((-1.5, y_aht-0.5), 1, 1, facecolor='#b3d1ff', edgecolor='white', lw=1)
            ax.add_patch(rect)
            ax.text(-1, y_aht, 'AHT', color='black', ha='center', va='center', fontsize=10)
            for j, d in enumerate(dates):
                val = rollups.at[d, 'AHT']
                rect = plt.Rectangle((j-0.5, y_aht-0.5), 1, 1, facecolor='#6baed6', edgecolor='white', lw=1)
                ax.add_patch(rect)
                ax.text(j, y_aht, f"{val:.1f}", color='black', ha='center', va='center', fontsize=10)

        plt.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=self.plot_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=ctk.BOTH, expand=True)

if __name__ == "__main__":
    app = WFMApp()
    app.mainloop()

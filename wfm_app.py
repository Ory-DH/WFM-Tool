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

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

class WFMApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("WFM SLA Outlook - Advanced Engine")
        self.geometry("1400x900")
        
        # Grid Layout
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # ---------------- SIDEBAR ---------------- #
        self.sidebar_frame = ctk.CTkFrame(self, width=300, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(9, weight=1)
        
        self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="WFM Studio Optimizer", font=ctk.CTkFont(size=20, weight="bold"))
        self.logo_label.grid(row=0, column=0, padx=20, pady=(20, 10))
        
        # File Selectors
        self.fct_path = ctk.StringVar()
        self.btn_fct = ctk.CTkButton(self.sidebar_frame, text="Load Forecast (Excel)", command=self.load_fct)
        self.btn_fct.grid(row=1, column=0, padx=20, pady=10)
        
        self.lbl_fct = ctk.CTkLabel(self.sidebar_frame, textvariable=self.fct_path, font=ctk.CTkFont(size=10), text_color="gray")
        self.lbl_fct.grid(row=2, column=0, padx=20, pady=(0, 10))

        self.sch_path = ctk.StringVar()
        self.btn_sch = ctk.CTkButton(self.sidebar_frame, text="Load Schedule (TXT)", command=self.load_sch)
        self.btn_sch.grid(row=3, column=0, padx=20, pady=10)
        
        self.lbl_sch = ctk.CTkLabel(self.sidebar_frame, textvariable=self.sch_path, font=ctk.CTkFont(size=10), text_color="gray")
        self.lbl_sch.grid(row=4, column=0, padx=20, pady=(0, 20))

        # Modifiers Segment
        self.lbl_mod = ctk.CTkLabel(self.sidebar_frame, text="Global Modifiers", font=ctk.CTkFont(size=14, weight="bold"))
        self.lbl_mod.grid(row=5, column=0, padx=20, pady=10)

        # Sub-frame for modifiers
        self.mod_frame = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        self.mod_frame.grid(row=6, column=0, padx=20, pady=0, sticky="ew")
        self.mod_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self.mod_frame, text="Volume Mod (%):").grid(row=0, column=0, sticky="w", pady=5)
        self.entry_vol_mod = ctk.CTkEntry(self.mod_frame, width=80)
        self.entry_vol_mod.insert(0, "0")
        self.entry_vol_mod.grid(row=0, column=1, pady=5, sticky="e")

        ctk.CTkLabel(self.mod_frame, text="AHT Mod (%):").grid(row=1, column=0, sticky="w", pady=5)
        self.entry_aht_mod = ctk.CTkEntry(self.mod_frame, width=80)
        self.entry_aht_mod.insert(0, "0")
        self.entry_aht_mod.grid(row=1, column=1, pady=5, sticky="e")
        
        ctk.CTkLabel(self.mod_frame, text="AHT Override (sec):").grid(row=2, column=0, sticky="w", pady=5)
        self.entry_aht_over = ctk.CTkEntry(self.mod_frame, width=80, placeholder_text="e.g. 750")
        self.entry_aht_over.grid(row=2, column=1, pady=5, sticky="e")

        ctk.CTkLabel(self.mod_frame, text="Chat Concurrency:").grid(row=3, column=0, sticky="w", pady=5)
        self.entry_chat_conc = ctk.CTkEntry(self.mod_frame, width=80)
        self.entry_chat_conc.insert(0, "2.0")
        self.entry_chat_conc.grid(row=3, column=1, pady=5, sticky="e")

        ctk.CTkLabel(self.mod_frame, text="Email Target Occ (%):").grid(row=4, column=0, sticky="w", pady=5)
        self.entry_email_occ = ctk.CTkEntry(self.mod_frame, width=80)
        self.entry_email_occ.insert(0, "85")
        self.entry_email_occ.grid(row=4, column=1, pady=5, sticky="e")

        ctk.CTkLabel(self.mod_frame, text="Unplanned Absence (%):").grid(row=5, column=0, sticky="w", pady=5)
        self.entry_absence = ctk.CTkEntry(self.mod_frame, width=80)
        self.entry_absence.insert(0, "5")
        self.entry_absence.grid(row=5, column=1, pady=5, sticky="e")
        
        # Action Buttons
        self.chk_backoffice = ctk.CTkCheckBox(self.sidebar_frame, text="Include Backoffice as Active")
        self.chk_backoffice.grid(row=7, column=0, padx=20, pady=20)

        self.btn_run = ctk.CTkButton(self.sidebar_frame, text="Run SLA Outlook", command=self.run_simulation, fg_color="green", hover_color="darkgreen")
        self.btn_run.grid(row=8, column=0, padx=20, pady=20)

        # ---------------- MAIN CONTENT (TABS) ---------------- #
        self.tabview = ctk.CTkTabview(self)
        self.tabview.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")

        self.tab_dashboard = self.tabview.add("Dashboard")
        self.tab_market = self.tabview.add("Market Config")

        self.setup_dashboard_tab()
        self.setup_market_config_tab()

    def setup_dashboard_tab(self):
        self.tab_dashboard.grid_columnconfigure(0, weight=1)
        self.tab_dashboard.grid_rowconfigure(1, weight=1)

        self.lbl_main_title = ctk.CTkLabel(self.tab_dashboard, text="SLA Heatmap Outlook (Aggregated to 30m)", font=ctk.CTkFont(size=20, weight="bold"))
        self.lbl_main_title.grid(row=0, column=0, sticky="w", padx=10, pady=10)

        self.plot_frame = ctk.CTkFrame(self.tab_dashboard)
        self.plot_frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=10)

    def setup_market_config_tab(self):
        self.tab_market.grid_columnconfigure(0, weight=1)
        
        lbl = ctk.CTkLabel(self.tab_market, text="Market Operating Hours", font=ctk.CTkFont(size=20, weight="bold"))
        lbl.grid(row=0, column=0, sticky="w", padx=10, pady=10)

        msg = ctk.CTkLabel(self.tab_market, text="Configure opening and closing times (HH:MM).\nEmail remains 24/7 automatically.", justify="left", text_color="gray")
        msg.grid(row=1, column=0, sticky="w", padx=10, pady=(0, 20))

        header_frame = ctk.CTkFrame(self.tab_market, fg_color="transparent")
        header_frame.grid(row=2, column=0, sticky="ew", padx=10)
        header_frame.grid_columnconfigure((0,1,2,3,4), weight=1)

        headers = ["Market", "Weekday Open", "Weekday Close", "Weekend Open", "Weekend Close"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(header_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, pady=5)

        self.market_vars = {}
        target_markets = [
            ("FR", "07:00", "22:00", "07:00", "22:00"),
            ("UK", "07:30", "22:00", "07:30", "22:00"),
            ("ES", "07:30", "22:30", "07:30", "18:00"),
            ("IT", "07:30", "22:00", "07:30", "18:00")
        ]

        self.markets_frame = ctk.CTkFrame(self.tab_market, fg_color="transparent")
        self.markets_frame.grid(row=3, column=0, sticky="ew", padx=10)
        self.markets_frame.grid_columnconfigure((0,1,2,3,4), weight=1)

        for i, (mkt, wd_o, wd_c, we_o, we_c) in enumerate(target_markets):
            ctk.CTkLabel(self.markets_frame, text=mkt).grid(row=i, column=0, pady=10)
            
            v_wdo = ctk.StringVar(value=wd_o)
            v_wdc = ctk.StringVar(value=wd_c)
            v_weo = ctk.StringVar(value=we_o)
            v_wec = ctk.StringVar(value=we_c)
            
            ctk.CTkEntry(self.markets_frame, textvariable=v_wdo, width=80).grid(row=i, column=1)
            ctk.CTkEntry(self.markets_frame, textvariable=v_wdc, width=80).grid(row=i, column=2)
            ctk.CTkEntry(self.markets_frame, textvariable=v_weo, width=80).grid(row=i, column=3)
            ctk.CTkEntry(self.markets_frame, textvariable=v_wec, width=80).grid(row=i, column=4)

            self.market_vars[mkt] = {"wd_o": v_wdo, "wd_c": v_wdc, "we_o": v_weo, "we_c": v_wec}
            
    def load_fct(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if file_path:
            self.fct_path.set(file_path)

    def load_sch(self):
        file_path = filedialog.askopenfilename(filetypes=[("Text/CSV Files", "*.txt *.csv")])
        if file_path:
            self.sch_path.set(file_path)

    # ---------------- MATHEMATICS ---------------- #
    def erlang_c_sla(self, agents, volume, aht, target_time, interval_sec=900):
        if volume <= 0: return 1.0
        if agents <= 0: return 0.0
            
        intensity = (volume * aht) / interval_sec
        if agents <= intensity: return 0.0
        
        inv_b = 1.0
        for i in range(1, int(math.floor(agents)) + 1):
            inv_b = 1.0 + inv_b * (i / intensity)
        b = 1.0 / inv_b
        
        prob_delay = b / (1 - (intensity / agents) * (1 - b))
        prob_delay = max(0.0, min(1.0, prob_delay))
        
        power = -(agents - intensity) * (target_time / aht)
        pr_wait_gt_target = prob_delay * math.exp(power)
        
        sla = 1.0 - pr_wait_gt_target
        return max(0.0, min(1.0, sla))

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
            
            org = str(row.get('Organization', '')).lower()
            if "phone" in org: primary_chn = "Phone"
            elif "chat" in org: primary_chn = "Chat"
            elif "email" in org: primary_chn = "Email"
            else: primary_chn = "Backoffice"
            
            shift_assign = str(row.get('Shift Assignment', '')).strip()
            if not shift_assign or shift_assign.lower() == 'off': continue
                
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
        sch = self.sch_path.get()
        
        if not fct or not sch:
            messagebox.showwarning("Warning", "Please strictly load both files to proceed.")
            return
            
        try:
            market_hours = {}
            for mkt, vars in self.market_vars.items():
                market_hours[mkt] = {
                    "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                    "weekend": (vars["we_o"].get(), vars["we_c"].get())
                }

            vol_mod = float(self.entry_vol_mod.get()) / 100.0
            aht_mod = float(self.entry_aht_mod.get()) / 100.0
            try: aht_over = float(self.entry_aht_over.get())
            except: aht_over = None
            chat_conc = float(self.entry_chat_conc.get())
            email_occ = float(self.entry_email_occ.get()) / 100.0
            abs_mod = float(self.entry_absence.get()) / 100.0

            # Execute Core Parsers
            df_forecast = self.parse_fct(fct)
            df_sch_raw = self.parse_verint_schedule(sch)
            df_supply = self.process_supply_fte(df_sch_raw)

            # Merge Data
            if not df_supply.empty and not df_forecast.empty:
                df_merged = pd.merge(df_forecast, df_supply, on=['Interval', 'Market', 'Channel'], how='outer').fillna(0)
            else:
                messagebox.showerror("Parse Null", "One of the files resulted in zero valid records parsed.")
                return

            sla_results = []
            for _, row in df_merged.iterrows():
                vol = row.get('Volume', 0.0) * (1 + vol_mod)
                aht = aht_over if aht_over else (row.get('AHT', 0.0) * (1 + aht_mod))
                fte = row.get('FTE', 0.0) * (1 - abs_mod)
                
                if fte <= 0 and vol <= 0:
                    sla = 1.0
                elif fte <= 0 and vol > 0:
                    sla = 0.0
                else:
                    if row['Channel'] == 'Phone':
                        sla = self.erlang_c_sla(fte, vol, aht, target_time=60, interval_sec=900)
                    elif row['Channel'] == 'Chat':
                        sla = self.erlang_c_sla(fte, vol / chat_conc, aht, target_time=30, interval_sec=900)
                    elif row['Channel'] == 'Email':
                        req_fte = ((vol * aht) / 900.0) / email_occ
                        sla = min(1.0, fte / req_fte) if req_fte > 0 else 1.0
                    else:
                        sla = 1.0
                sla_results.append(sla)

            df_merged['SLA'] = sla_results
            
            # Apply Market Working Hours Filter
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

            # Aggregate to 30 Min Blocks
            df_merged['30min'] = df_merged['Interval'].dt.floor('30min').dt.strftime('%H:%M')
            df_merged['Market_Channel'] = df_merged['Market'] + " " + df_merged['Channel']
            
            heatmap_df = df_merged.groupby(['30min', 'Market_Channel'])['SLA'].mean().unstack(level=1).fillna(0)
            
            self.render_heatmap(heatmap_df)

        except Exception as e:
            messagebox.showerror("Simulation Error", str(e))

    def render_heatmap(self, df):
        for widget in self.plot_frame.winfo_children(): widget.destroy()

        if df.empty:
            ctk.CTkLabel(self.plot_frame, text="No Data to display for given range/hours.").pack(fill="both")
            return

        fig, ax = plt.subplots(figsize=(10, 6), facecolor="#2b2b2b")
        ax.set_facecolor("#2b2b2b")

        data = df.to_numpy()
        y_labels = df.index.tolist()
        x_labels = df.columns.tolist()

        cax = ax.imshow(data, cmap="RdYlGn", vmin=0.6, vmax=1.0, aspect="auto")

        ax.set_xticks(np.arange(len(x_labels)))
        ax.set_yticks(np.arange(len(y_labels)))
        ax.set_xticklabels(x_labels, color="white", fontsize=10, rotation=45, ha="left")
        ax.set_yticklabels(y_labels, color="white", fontsize=8)
        
        ax.tick_params(top=True, bottom=False, labeltop=True, labelbottom=False)

        for i in range(len(y_labels)):
            for j in range(len(x_labels)):
                val = data[i, j] * 100
                if val > 0:
                    ax.text(j, i, f"{val:.1f}%", ha="center", va="center", color="black" if val > 80 else "white", fontsize=9, fontweight='bold')

        ax.spines[:].set_visible(False)
        ax.set_xticks(np.arange(data.shape[1]+1)-.5, minor=True)
        ax.set_yticks(np.arange(data.shape[0]+1)-.5, minor=True)
        ax.grid(which="minor", color="#2b2b2b", linestyle='-', linewidth=2)
        ax.tick_params(which="minor", bottom=False, left=False)

        plt.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=self.plot_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=ctk.BOTH, expand=True)

if __name__ == "__main__":
    app = WFMApp()
    app.mainloop()

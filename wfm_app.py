import os
import re
import math
import platform
from datetime import datetime, timedelta
import pandas as pd
import numpy as np
import customtkinter as ctk
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from tkinter import filedialog, messagebox

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

class WFMApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("WFM SLA Outlook - Custom Python Standalone")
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
        self.btn_sch = ctk.CTkButton(self.sidebar_frame, text="Load Schedule (CSV/TXT)", command=self.load_sch)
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

        self.lbl_main_title = ctk.CTkLabel(self.tab_dashboard, text="SLA Heatmap Outlook", font=ctk.CTkFont(size=20, weight="bold"))
        self.lbl_main_title.grid(row=0, column=0, sticky="w", padx=10, pady=10)

        # Plot Area
        self.plot_frame = ctk.CTkFrame(self.tab_dashboard)
        self.plot_frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=10)

    def setup_market_config_tab(self):
        self.tab_market.grid_columnconfigure(0, weight=1)
        
        lbl = ctk.CTkLabel(self.tab_market, text="Market Operating Hours", font=ctk.CTkFont(size=20, weight="bold"))
        lbl.grid(row=0, column=0, sticky="w", padx=10, pady=10)

        msg = ctk.CTkLabel(self.tab_market, text="Configure opening and closing times (HH:MM).\nEmail remains 24/7 automatically.", justify="left", text_color="gray")
        msg.grid(row=1, column=0, sticky="w", padx=10, pady=(0, 20))

        # Table Header
        header_frame = ctk.CTkFrame(self.tab_market, fg_color="transparent")
        header_frame.grid(row=2, column=0, sticky="ew", padx=10)
        header_frame.grid_columnconfigure((0,1,2,3,4), weight=1)

        headers = ["Market", "Weekday Open", "Weekday Close", "Weekend Open", "Weekend Close"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(header_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, pady=5)

        # Market Data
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
            
    def erlang_c_sla(self, agents, volume, aht, target_time, interval_sec=900):
        if volume <= 0: return 1.0
        if agents <= 0: return 0.0
            
        intensity = (volume * aht) / interval_sec
        if agents <= intensity: return 0.0
        
        # Erlang B
        inv_b = 1.0
        for i in range(1, int(math.floor(agents)) + 1):
            inv_b = 1.0 + inv_b * (i / intensity)
        b = 1.0 / inv_b
        
        # Erlang C (Probability of Wait)
        prob_delay = b / (1 - (intensity / agents) * (1 - b))
        prob_delay = max(0.0, min(1.0, prob_delay))
        
        # P(Wait < TargetTime) = 1 - P(Wait > 0) * exp(-(N - u) * (TargetTime / AHT))
        power = -(agents - intensity) * (target_time / aht)
        pr_wait_gt_target = prob_delay * math.exp(power)
        
        sla = 1.0 - pr_wait_gt_target
        return max(0.0, min(1.0, sla))

    def parse_time_offs(self):
        return [
            "Bereavement TUN", "Bereavement TUN CDO", "Bypass PTO TUN", "Bypass PTO TUN CDO",
            "Callout TUN", "Callout TUN CDO", "Circumcision TUN CDO", "Family Care - Sick Leave",
            "Family Care - Sick Leave CDO", "Holiday TUN", "Holiday TUN CDO", "Holiday Unpaid TUN",
            "Holiday Unpaid TUN CDO", "Maternity Leave TUN", "Maternity Leave TUN CDO", "No Call No Show",
            "No Call No Show TUN", "No Call No Show TUN CDO", "Paternity Leave TUN", "PTO Call Out TUN",
            "PTO Call Out TUN CDO", "PTO Emergency TUN", "PTO Emergency TUN CDO", "PTO TUN", "PTO TUN CDO",
            "Sick Leave Paid TUN", "Sick Leave Paid TUN CDO", "Sick Leave Unpaid TUN", "Sick Leave Unpaid TUN CDO",
            "Suspended TUN", "Technical PTO TUN", "Technical PTO TUN CDO", "The Break TUN", "The Break TUN CDO",
            "Unpaid Time Off TUN"
        ]

    def parse_schedule(self, df_sch):
        # Flatten shift events and allocate 15-min segments.
        # This is a stub placeholder for the ultra-complex textual parsing of VERINT schedules.
        # Standard approach: regex the timestamps per 15-min.
        # Emulating the output: 
        df_sch["Is_Off"] = df_sch["Shift Assignment"].str.lower().str.contains("off", na=False)
        return df_sch

    def run_simulation(self):
        self.tabview.set("Dashboard")
        
        fct = self.fct_path.get()
        sch = self.sch_path.get()
        
        if not fct or not sch:
            messagebox.showinfo("Status", "Running Visualization Mockup.\n(Please load files to process real actuals in future steps.)")
            
        try:
            # 1. Capture Modifiers & Settings
            # This captures the market settings into a dictionary we will use to filter out closed hours
            market_hours = {}
            for mkt, vars in self.market_vars.items():
                market_hours[mkt] = {
                    "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                    "weekend": (vars["we_o"].get(), vars["we_c"].get())
                }

            vol_mod = float(self.entry_vol_mod.get()) / 100.0
            aht_mod = float(self.entry_aht_mod.get()) / 100.0
            aht_over = self.entry_aht_over.get()
            chat_conc = float(self.entry_chat_conc.get())
            email_occ = float(self.entry_email_occ.get()) / 100.0
            abs_mod = float(self.entry_absence.get()) / 100.0
            inc_bo = self.chk_backoffice.get()

            # 2. RUN MATHEMATICS (INTERVAL 15 MIN)
            # - Base Workload Phone/Chat: Workload = (vol * aht) / 900
            # - Email requirement: Required FTE = ((vol * aht) / 900) / OCC
            
            # --- MOCKING DATA FOR VISUALIZATION PROTOTYPE ---
            # Real parsing will take the 15m intervals and mask out arrays based on the opening hours extracted above
            time_blocks = pd.date_range("07:00", "22:30", freq="30min").strftime('%H:%M')
            channels = ['FR Phone', 'UK Phone', 'ES Phone', 'IT Phone', 'FR Chat', 'UK Chat', 'ES Chat', 'IT Chat']
            data = np.random.uniform(0.65, 0.99, size=(len(time_blocks), len(channels)))
            
            # Simulate modifying UI values directly
            data = data - (abs_mod * 0.5) 
            data = np.clip(data, 0, 1)

            self.render_heatmap(time_blocks, channels, data)
            
        except Exception as e:
            messagebox.showerror("Error", f"Computation failed: {e}")

    def render_heatmap(self, y_labels, x_labels, data):
        # Clear old plot
        for widget in self.plot_frame.winfo_children():
            widget.destroy()

        fig, ax = plt.subplots(figsize=(10, 6), facecolor="#2b2b2b")
        ax.set_facecolor("#2b2b2b")

        cax = ax.imshow(data, cmap="RdYlGn", vmin=0.6, vmax=1.0, aspect="auto")

        # Config axes
        ax.set_xticks(np.arange(len(x_labels)))
        ax.set_yticks(np.arange(len(y_labels)))
        ax.set_xticklabels(x_labels, color="white", fontsize=10)
        ax.set_yticklabels(y_labels, color="white", fontsize=8)
        
        ax.tick_params(top=True, bottom=False, labeltop=True, labelbottom=False)

        # Draw Annotations
        for i in range(len(y_labels)):
            for j in range(len(x_labels)):
                val = data[i, j] * 100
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

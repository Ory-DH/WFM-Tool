from core_engine import CoreMathEngine
import os
import re
import math
import pandas as pd
import numpy as np
import threading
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
        
        self.grid_columnconfigure(0, weight=0, minsize=280)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.sidebar_frame = ctk.CTkFrame(self, width=280, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="ns")
        self.sidebar_frame.grid_propagate(False)
        self.sidebar_frame.grid_rowconfigure(13, weight=1)
        
        self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="WFM Studio Optimizer", font=ctk.CTkFont(size=20, weight="bold"))
        self.logo_label.grid(row=0, column=0, padx=20, pady=(20, 10))
        
        self.fct_path = ctk.StringVar()
        self.btn_fct = ctk.CTkButton(self.sidebar_frame, text="Load Forecast (Excel)", command=self.load_fct)
        self.btn_fct.grid(row=1, column=0, padx=20, pady=10)
        
        self.lbl_fct = ctk.CTkLabel(self.sidebar_frame, textvariable=self.fct_path, font=ctk.CTkFont(size=10), text_color="gray", wraplength=240)
        self.lbl_fct.grid(row=2, column=0, padx=20, pady=(0, 10))

        self.sch_paths = []
        self.sch_path_var = ctk.StringVar(value="No schedules loaded")
        self.btn_sch = ctk.CTkButton(self.sidebar_frame, text="Load Schedules (TXT/CSV)", command=self.load_sch)
        self.btn_sch.grid(row=3, column=0, padx=20, pady=10)
        
        self.lbl_sch = ctk.CTkLabel(self.sidebar_frame, textvariable=self.sch_path_var, font=ctk.CTkFont(size=10), text_color="gray", wraplength=240)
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

        self.chk_backoffice = ctk.CTkCheckBox(self.sidebar_frame, text="Include Backoffice as Active")
        self.chk_backoffice.grid(row=11, column=0, padx=20, pady=20)

        self.btn_run = ctk.CTkButton(self.sidebar_frame, text="Run SLA Outlook", command=self.run_simulation, fg_color="green", hover_color="darkgreen")
        self.btn_run.grid(row=12, column=0, padx=20, pady=20)

        # ---------------- MAIN CONTENT (TABS) ---------------- #
        self.tabview = ctk.CTkTabview(self)
        self.tabview.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")

        self.tab_dashboard = self.tabview.add("Dashboard")
        self.tab_market = self.tabview.add("Market Config")
        self.tab_tb = self.tabview.add("Team Building Optimizer")
        self.tab_nh = self.tabview.add("New Hire Recommender")
        self.tab_sc = self.tabview.add("Shift Change Simulator")
        self.tab_to = self.tabview.add("Time Off Recommendation")
        self.tab_opt = self.tabview.add("Automated Shift Optimization")
        self.tab_ot = self.tabview.add("Overtime Recommender")

        self.setup_dashboard_tab()
        self.setup_market_config_tab()
        self.setup_tb_optimizer_tab()
        self.setup_nh_tab()
        self.setup_sc_tab()
        self.setup_to_tab()
        self.setup_opt_tab()
        self.setup_ot_tab()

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
        header_frame.grid_columnconfigure(tuple(range(11)), weight=1)

        headers = ["Market", "Wkdy Open", "Wkdy Close", "Wknd Open", "Wknd Close", "Phone AHT(m)", "Chat AHT(m)", "Chat Conc", "Occ (%)", "Vol Mod(%)", "Abs(%)"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(header_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, pady=5)

        self.market_vars = {}
        target_markets = [
            ("FR", "07:00", "22:00", "07:00", "22:00", "12", "15", "2", "85", "0", "5"),
            ("UK", "07:30", "22:00", "07:30", "22:00", "10", "14", "2", "85", "0", "5"),
            ("ES", "07:30", "22:30", "07:30", "18:00", "11", "13", "1.5", "85", "0", "5"),
            ("IT", "07:30", "22:00", "07:30", "18:00", "11", "13", "2", "85", "0", "5")
        ]

        self.markets_frame = ctk.CTkFrame(self.tab_market, fg_color="transparent")
        self.markets_frame.grid(row=3, column=0, sticky="ew", padx=10)
        self.markets_frame.grid_columnconfigure(tuple(range(11)), weight=1)

        for i, (mkt, wd_o, wd_c, we_o, we_c, pt, ct, cc, occ, vmod, abmod) in enumerate(target_markets):
            ctk.CTkLabel(self.markets_frame, text=mkt).grid(row=i, column=0, pady=10)
            
            v_wdo = ctk.StringVar(value=wd_o)
            v_wdc = ctk.StringVar(value=wd_c)
            v_weo = ctk.StringVar(value=we_o)
            v_wec = ctk.StringVar(value=we_c)
            v_pt = ctk.StringVar(value=pt)
            v_ct = ctk.StringVar(value=ct)
            v_cc = ctk.StringVar(value=cc)
            v_occ = ctk.StringVar(value=occ)
            v_vmod = ctk.StringVar(value=vmod)
            v_abmod = ctk.StringVar(value=abmod)
            
            ctk.CTkEntry(self.markets_frame, textvariable=v_wdo, width=60).grid(row=i, column=1, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_wdc, width=60).grid(row=i, column=2, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_weo, width=60).grid(row=i, column=3, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_wec, width=60).grid(row=i, column=4, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_pt, width=60).grid(row=i, column=5, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_ct, width=60).grid(row=i, column=6, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_cc, width=60).grid(row=i, column=7, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_occ, width=60).grid(row=i, column=8, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_vmod, width=60).grid(row=i, column=9, padx=5)
            ctk.CTkEntry(self.markets_frame, textvariable=v_abmod, width=60).grid(row=i, column=10, padx=5)

            self.market_vars[mkt] = {
                "wd_o": v_wdo, "wd_c": v_wdc, "we_o": v_weo, "we_c": v_wec,
                "ph_aht": v_pt, "ch_aht": v_ct, "ch_conc": v_cc, 
                "occ": v_occ, "vol_mod": v_vmod, "abs_mod": v_abmod
            }

    def setup_tb_optimizer_tab(self):
        self.tab_tb.grid_columnconfigure(0, weight=1)
        self.tab_tb.grid_columnconfigure(1, weight=3)
        self.tab_tb.grid_rowconfigure(1, weight=1)

        # Controls Frame
        controls_frame = ctk.CTkFrame(self.tab_tb, width=300)
        controls_frame.grid(row=0, column=0, rowspan=2, sticky="nsew", padx=10, pady=10)
        controls_frame.grid_propagate(False)

        ctk.CTkLabel(controls_frame, text="Optimizer Config", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)

        ctk.CTkLabel(controls_frame, text="TB Date Range To Analyze:").pack(anchor="w", padx=10)
        self.opt_tb_start = ctk.CTkOptionMenu(controls_frame, values=["-"])
        self.opt_tb_start.pack(fill="x", padx=10, pady=5)
        self.opt_tb_end = ctk.CTkOptionMenu(controls_frame, values=["-"])
        self.opt_tb_end.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(controls_frame, text="Filter by Supervisor:").pack(anchor="w", padx=10, pady=(10, 0))
        self.opt_tb_supervisor = ctk.CTkOptionMenu(controls_frame, values=["All"], command=self.on_supervisor_select)
        self.opt_tb_supervisor.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(controls_frame, text="Select Agents to Pull Offline:").pack(anchor="w", padx=10, pady=(10, 0))
        
        self.agent_list_frame = ctk.CTkScrollableFrame(controls_frame, height=200)
        self.agent_list_frame.pack(fill="both", expand=True, padx=10, pady=5)
        self.agent_checkboxes = {}

        self.btn_run_tb_fast = ctk.CTkButton(controls_frame, text="Fast Schedule Recommendation", command=lambda: threading.Thread(target=self.run_tb_fast_thread).start())
        self.btn_run_tb_fast.pack(fill="x", padx=10, pady=(15, 5))

        self.btn_run_tb_deep = ctk.CTkButton(controls_frame, text="Deep Simulation (Thorough)", command=lambda: threading.Thread(target=self.run_tb_deep_thread).start(), fg_color="gray40")
        self.btn_run_tb_deep.pack(fill="x", padx=10, pady=5)
        
        self.lbl_progress = ctk.CTkLabel(controls_frame, text="", text_color="gray")
        self.lbl_progress.pack(pady=5)

        # Output Table Frame
        self.tb_output_frame = ctk.CTkFrame(self.tab_tb)
        self.tb_output_frame.grid(row=0, column=1, rowspan=2, sticky="nsew", padx=10, pady=10)

        ctk.CTkLabel(self.tb_output_frame, text="Optimization Results (Top 3 Days)", font=ctk.CTkFont(size=18, weight="bold")).pack(pady=10)

        self.tb_table_frame = ctk.CTkScrollableFrame(self.tb_output_frame, fg_color="transparent")
        self.tb_table_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        lbl_empty = ctk.CTkLabel(self.tb_table_frame, text="Upload schedule & run optimizer.", text_color="gray")
        lbl_empty.pack(pady=20)
            
    def setup_nh_tab(self):
        self.tab_nh.grid_columnconfigure(0, weight=1)
        self.tab_nh.grid_columnconfigure(1, weight=3)
        self.tab_nh.grid_rowconfigure(1, weight=1)

        # Controls Frame
        controls_frame = ctk.CTkFrame(self.tab_nh, width=300)
        controls_frame.grid(row=0, column=0, rowspan=2, sticky="nsew", padx=10, pady=10)
        controls_frame.grid_propagate(False)

        ctk.CTkLabel(controls_frame, text="New Hire Config", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)

        ctk.CTkLabel(controls_frame, text="Target Market:").pack(anchor="w", padx=10)
        self.opt_nh_market = ctk.CTkOptionMenu(controls_frame, values=["None"])
        self.opt_nh_market.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(controls_frame, text="Number of New Hires:").pack(anchor="w", padx=10, pady=(10, 0))
        self.entry_nh_count = ctk.CTkEntry(controls_frame)
        self.entry_nh_count.insert(0, "5")
        self.entry_nh_count.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(controls_frame, text="NH Date Range To Analyze (7 Days):").pack(anchor="w", padx=10, pady=(10, 0))
        self.opt_nh_start = ctk.CTkOptionMenu(controls_frame, values=["-"], command=self.on_nh_start_change)
        self.opt_nh_start.pack(fill="x", padx=10, pady=5)
        self.opt_nh_end = ctk.CTkOptionMenu(controls_frame, values=["-"], state="disabled")
        self.opt_nh_end.pack(fill="x", padx=10, pady=5)

        self.btn_run_nh_fast = ctk.CTkButton(controls_frame, text="Fast Recommendation", command=lambda: threading.Thread(target=self.run_nh_thread, args=("fast",)).start())
        self.btn_run_nh_fast.pack(fill="x", padx=10, pady=(20, 5))

        self.btn_run_nh_deep = ctk.CTkButton(controls_frame, text="Deep Simulation (Thorough)", command=lambda: threading.Thread(target=self.run_nh_thread, args=("deep",)).start(), fg_color="gray40")
        self.btn_run_nh_deep.pack(fill="x", padx=10, pady=5)
        
        self.lbl_nh_progress = ctk.CTkLabel(controls_frame, text="", text_color="gray")
        self.lbl_nh_progress.pack(pady=5)

        # Output Table Frame
        self.nh_output_frame = ctk.CTkFrame(self.tab_nh)
        self.nh_output_frame.grid(row=0, column=1, rowspan=2, sticky="nsew", padx=10, pady=10)

        ctk.CTkLabel(self.nh_output_frame, text="New Hire Recommendations", font=ctk.CTkFont(size=18, weight="bold")).pack(pady=10)
        
        self.lbl_nh_sla = ctk.CTkLabel(self.nh_output_frame, text="", font=ctk.CTkFont(size=14))
        self.lbl_nh_sla.pack(pady=5)

        self.nh_results_tabview = ctk.CTkTabview(self.nh_output_frame)
        self.nh_results_tabview.pack(fill="both", expand=True, padx=10, pady=5)
        
        self.tab_nh_roster = self.nh_results_tabview.add("NH Roster")
        self.tab_nh_daily = self.nh_results_tabview.add("Daily SLA")
        self.tab_nh_heatmap = self.nh_results_tabview.add("Interval Heatmap")
        
        self.nh_table_frame = ctk.CTkScrollableFrame(self.tab_nh_roster, fg_color="transparent")
        self.nh_table_frame.pack(fill="both", expand=True, padx=5, pady=5)
        
        lbl_empty_nh = ctk.CTkLabel(self.nh_table_frame, text="Provide parameters & click a Run button.", text_color="gray")
        lbl_empty_nh.pack(pady=20)
        
        self.nh_daily_frame = ctk.CTkScrollableFrame(self.tab_nh_daily, fg_color="transparent")
        self.nh_daily_frame.pack(fill="both", expand=True, padx=5, pady=5)
        
        self.nh_heatmap_frame = ctk.CTkScrollableFrame(self.tab_nh_heatmap, fg_color="transparent")
        self.nh_heatmap_frame.pack(fill="both", expand=True, padx=5, pady=5)


    def setup_sc_tab(self):
        self.tab_sc.grid_columnconfigure(0, weight=1)
        self.tab_sc.grid_columnconfigure(1, weight=3)
        self.tab_sc.grid_rowconfigure(1, weight=1)

        # Controls Frame
        controls_frame = ctk.CTkFrame(self.tab_sc, width=300)
        controls_frame.grid(row=0, column=0, rowspan=2, sticky="nsew", padx=10, pady=10)
        controls_frame.grid_propagate(False)

        ctk.CTkLabel(controls_frame, text="Shift Change Config", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)

        ctk.CTkLabel(controls_frame, text="Target Market:").pack(anchor="w", padx=10)
        self.opt_sc_market = ctk.CTkOptionMenu(controls_frame, values=["None"])
        self.opt_sc_market.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(controls_frame, text="Date Range (7 Days):").pack(anchor="w", padx=10, pady=(10, 0))
        self.opt_sc_start = ctk.CTkOptionMenu(controls_frame, values=["-"], command=self.on_sc_start_change)
        self.opt_sc_start.pack(fill="x", padx=10, pady=5)
        self.opt_sc_end = ctk.CTkOptionMenu(controls_frame, values=["-"], state="disabled")
        self.opt_sc_end.pack(fill="x", padx=10, pady=5)

        self.btn_sc_load_agents = ctk.CTkButton(controls_frame, text="Load Agents", command=self.load_sc_agents)
        self.btn_sc_load_agents.pack(fill="x", padx=10, pady=(20, 5))

        self.btn_sc_run = ctk.CTkButton(controls_frame, text="Run SLA Simulation", command=lambda: threading.Thread(target=self.run_sc_thread).start(), fg_color="green", hover_color="darkgreen")
        self.btn_sc_run.pack(fill="x", padx=10, pady=5)
        
        self.lbl_sc_progress = ctk.CTkLabel(controls_frame, text="", text_color="gray")
        self.lbl_sc_progress.pack(pady=5)

        # Output Frame
        self.sc_output_frame = ctk.CTkFrame(self.tab_sc)
        self.sc_output_frame.grid(row=0, column=1, rowspan=2, sticky="nsew", padx=10, pady=10)
        self.sc_output_frame.grid_rowconfigure(0, weight=2)
        self.sc_output_frame.grid_rowconfigure(1, weight=1)
        self.sc_output_frame.grid_columnconfigure(0, weight=1)

        # Agent Grid Frame
        self.sc_agent_frame = ctk.CTkScrollableFrame(self.sc_output_frame)
        self.sc_agent_frame.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)
        ctk.CTkLabel(self.sc_agent_frame, text="Select parameters and Load Agents", text_color="gray").pack(pady=20)

        # Daily SLA Frame
        self.sc_daily_frame = ctk.CTkScrollableFrame(self.sc_output_frame)
        self.sc_daily_frame.grid(row=1, column=0, sticky="nsew", padx=5, pady=5)
        ctk.CTkLabel(self.sc_daily_frame, text="Simulation results will appear here", text_color="gray").pack(pady=20)

    def load_sc_agents(self):
        if not hasattr(self, 'df_sch_raw') or self.df_sch_raw.empty:
            messagebox.showwarning("Warning", "Please load schedule file first.")
            return

        target_mkt = self.opt_sc_market.get()
        if target_mkt == "None":
            messagebox.showwarning("Warning", "Please select a target market.")
            return
            
        start_date = self.opt_sc_start.get()
        end_date = self.opt_sc_end.get()
        if start_date == "-" or end_date == "-":
            messagebox.showwarning("Warning", "Please select a valid date range.")
            return
            
        # Get agents for market
        self.emp_col = next((c for c in ['Employee Name', 'Name', 'Agent'] if c in self.df_sch_raw.columns), None)
        if not self.emp_col: return

        df_sch_mod = self.df_sch_raw[self.df_sch_raw['Scheduling Period'].str.contains(target_mkt, na=False, case=False)]
        agents = sorted(df_sch_mod[self.emp_col].dropna().unique())
        
        for widget in self.sc_agent_frame.winfo_children():
            widget.destroy()
            
        if not agents:
            ctk.CTkLabel(self.sc_agent_frame, text="No agents found for this market.", text_color="gray").pack(pady=20)
            return

        headers = ["Agent Name", "Modify Skill?", "Weekday Start", "Sat Start", "Sun Start", "Days Off (Max 2)"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(self.sc_agent_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=5, pady=5)
            
        mkt_vars = self.market_vars[target_mkt]
        wd_o, wd_c = mkt_vars["wd_o"].get(), mkt_vars["wd_c"].get()
        we_o, we_c = mkt_vars["we_o"].get(), mkt_vars["we_c"].get()

        def get_valid_starts(open_str, close_str):
            if open_str == "Closed" or close_str == "Closed": return ["Closed"]
            o_h, o_m = map(int, open_str.split(':'))
            c_h, c_m = map(int, close_str.split(':'))
            o_mins = o_h * 60 + o_m
            c_mins = c_h * 60 + c_m
            max_start_mins = c_mins - 9 * 60
            valid_starts = ["Unchanged"]
            for h in range(0, 24):
                for m in [0, 30]:
                    mins = h * 60 + m
                    if o_mins <= mins <= max_start_mins:
                        valid_starts.append(f"{h:02d}:{m:02d}")
            if len(valid_starts) == 1:
                valid_starts.append("No Valid Shift")
            return valid_starts

        wd_starts = get_valid_starts(wd_o, wd_c)
        we_starts = get_valid_starts(we_o, we_c)
                
        skill_opts = ["Unchanged", "Phone & Chat", "Phone", "Chat"]

        self.sc_agent_vars = {}
        
        for i, agent in enumerate(agents):
            ctk.CTkLabel(self.sc_agent_frame, text=agent).grid(row=i+1, column=0, padx=5, pady=5)
            
            skill_var = ctk.StringVar(value="Unchanged")
            opt_skill = ctk.CTkOptionMenu(self.sc_agent_frame, variable=skill_var, values=skill_opts, width=120)
            opt_skill.grid(row=i+1, column=1, padx=5, pady=5)
            
            start_wd_var = ctk.StringVar(value="Unchanged")
            opt_start_wd = ctk.CTkOptionMenu(self.sc_agent_frame, variable=start_wd_var, values=wd_starts, width=100)
            opt_start_wd.grid(row=i+1, column=2, padx=5, pady=5)
            
            start_sa_var = ctk.StringVar(value="Unchanged")
            opt_start_sa = ctk.CTkOptionMenu(self.sc_agent_frame, variable=start_sa_var, values=we_starts, width=100)
            opt_start_sa.grid(row=i+1, column=3, padx=5, pady=5)
            
            start_su_var = ctk.StringVar(value="Unchanged")
            opt_start_su = ctk.CTkOptionMenu(self.sc_agent_frame, variable=start_su_var, values=we_starts, width=100)
            opt_start_su.grid(row=i+1, column=4, padx=5, pady=5)
            
            days_frame = ctk.CTkFrame(self.sc_agent_frame, fg_color="transparent")
            days_frame.grid(row=i+1, column=5, padx=5, pady=5)
            day_vars = []
            
            def check_limit(vars_list, current):
                if sum(v.get() for v in vars_list) > 2:
                    current.set(0)
                    messagebox.showwarning("Warning", "Select exactly 2 days off.")
            
            days_labels = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
            for d_idx, d_name in enumerate(days_labels):
                v = ctk.IntVar(value=0)
                cmd = lambda current=v, vl=day_vars: check_limit(vl, current)
                day_vars.append(v)
                cb = ctk.CTkCheckBox(days_frame, text=d_name, variable=v, command=cmd, width=40)
                cb.pack(side="left", padx=2)
            
            self.sc_agent_vars[agent] = {
                "skill": skill_var,
                "start_wd": start_wd_var,
                "start_sat": start_sa_var,
                "start_sun": start_su_var,
                "days_off": day_vars
            }
    def run_sc_thread(self, *args, **kwargs):
        import threading
        def logic_thread():
            params = {}
            params['fct_path'] = getattr(self, 'fct_path').get() if hasattr(self, 'fct_path') else None
            params['opt_sc_market'] = getattr(self, 'opt_sc_market').get() if hasattr(self, 'opt_sc_market') else None
            params['opt_sc_start'] = getattr(self, 'opt_sc_start').get() if hasattr(self, 'opt_sc_start') else None
            params['df_sch_raw'] = getattr(self, 'df_sch_raw').copy() if hasattr(self, 'df_sch_raw') and getattr(self, 'df_sch_raw') is not None else None
            params['market_vars'] = getattr(self, 'market_vars') if hasattr(self, 'market_vars') else None
            def cb(msg):
                if hasattr(self, 'lbl_sc_progress'): self.lbl_sc_progress.configure(text=msg)
            res = self.engine.run_sc_thread_logic(params, progress_callback=cb)
            if res: self.render_sc_results(*res)
        threading.Thread(target=logic_thread, daemon=True).start()
    def setup_to_tab(self):
        self.tab_to.grid_columnconfigure(0, weight=1)
        self.tab_to.grid_columnconfigure(1, weight=3)
        self.tab_to.grid_rowconfigure(1, weight=1)
        
        controls_frame = ctk.CTkFrame(self.tab_to, width=300)
        controls_frame.grid(row=0, column=0, rowspan=2, sticky="nsew", padx=10, pady=10)
        controls_frame.grid_propagate(False)
        
        ctk.CTkLabel(controls_frame, text="Time Off Recommendation", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)
        
        ctk.CTkLabel(controls_frame, text="Target Market:").pack(anchor="w", padx=10)
        self.opt_to_market = ctk.CTkOptionMenu(controls_frame, values=["None"])
        self.opt_to_market.pack(fill="x", padx=10, pady=5)
        
        ctk.CTkLabel(controls_frame, text="Date Range:").pack(anchor="w", padx=10, pady=(10, 0))
        self.opt_to_start = ctk.CTkOptionMenu(controls_frame, values=["-"], command=self.on_to_start_change)
        self.opt_to_start.pack(fill="x", padx=10, pady=5)
        self.opt_to_end = ctk.CTkOptionMenu(controls_frame, values=["-"])
        self.opt_to_end.pack(fill="x", padx=10, pady=5)
        
        # Sub-modes
        self.to_mode_var = ctk.StringVar(value="macro")
        
        macro_btn = ctk.CTkRadioButton(controls_frame, text="Mode A: Macro Capacity Planner", variable=self.to_mode_var, value="macro", command=self.update_to_ui)
        macro_btn.pack(anchor="w", padx=10, pady=10)
        
        micro_btn = ctk.CTkRadioButton(controls_frame, text="Mode B: Agent Request Simulator", variable=self.to_mode_var, value="micro", command=self.update_to_ui)
        micro_btn.pack(anchor="w", padx=10, pady=5)
        
        # Micro specific frame
        self.to_micro_frame = ctk.CTkFrame(controls_frame, fg_color="transparent")
        self.to_micro_frame.pack(fill="x", padx=10, pady=5)
        
        self.btn_to_load_agents = ctk.CTkButton(self.to_micro_frame, text="Load Agents", command=self.load_to_agents)
        self.btn_to_load_agents.pack(fill="x", pady=5)
        
        ctk.CTkLabel(self.to_micro_frame, text="Select Agent:").pack(anchor="w")
        self.opt_to_agent = ctk.CTkOptionMenu(self.to_micro_frame, values=["None"], command=self.generate_micro_grid)
        self.opt_to_agent.pack(fill="x", pady=5)
        
        self.btn_gen_micro_grid = ctk.CTkButton(self.to_micro_frame, text="Refresh Grid", command=self.generate_micro_grid)
        self.btn_gen_micro_grid.pack(fill="x", pady=5)
        
        self.micro_grid_frame = ctk.CTkScrollableFrame(self.to_micro_frame, height=150)
        self.micro_grid_frame.pack(fill="x", pady=5)
        self.micro_grid_vars = {}
        
        self.btn_to_run = ctk.CTkButton(controls_frame, text="Run Simulation", command=lambda: threading.Thread(target=self.run_to_thread).start(), fg_color="green", hover_color="darkgreen")
        self.btn_to_run.pack(fill="x", padx=10, pady=(20, 5))
        
        self.lbl_to_progress = ctk.CTkLabel(controls_frame, text="", text_color="gray")
        self.lbl_to_progress.pack(pady=5)
        
        self.to_output_frame = ctk.CTkScrollableFrame(self.tab_to)
        self.to_output_frame.grid(row=0, column=1, rowspan=2, sticky="nsew", padx=10, pady=10)
        
        self.update_to_ui()

    def update_to_ui(self):
        if hasattr(self, 'to_mode_var'):
            if self.to_mode_var.get() == "macro":
                self.to_micro_frame.pack_forget()
            else:
                self.to_micro_frame.pack(fill="x", padx=10, pady=5, before=self.btn_to_run)

    def on_to_start_change(self, val):
        if hasattr(self, 'to_dates'):
            idx = self.to_dates.index(val) if val in self.to_dates else 0
            self.opt_to_end.configure(values=self.to_dates[idx:])
            self.opt_to_end.set(self.to_dates[-1])
        if hasattr(self, 'generate_micro_grid'):
            self.generate_micro_grid()

    def load_to_agents(self):
        if not hasattr(self, 'df_sch_raw') or self.df_sch_raw.empty:
            messagebox.showwarning("Warning", "Please load schedule file first.")
            return
        target_mkt = self.opt_to_market.get()
        if target_mkt == "None": return
        self.emp_col = next((c for c in ['Employee Name', 'Name', 'Agent'] if c in self.df_sch_raw.columns), None)
        if not self.emp_col: return
        df_sch_mod = self.df_sch_raw[self.df_sch_raw['Scheduling Period'].str.contains(target_mkt, na=False, case=False)]
        agents = sorted(df_sch_mod[self.emp_col].dropna().unique())
        if agents:
            self.opt_to_agent.configure(values=agents)
            self.opt_to_agent.set(agents[0])
        else:
            self.opt_to_agent.configure(values=["None"])
            self.opt_to_agent.set("None")
            
        self.generate_micro_grid()

    def generate_micro_grid(self, *args):
        for widget in self.micro_grid_frame.winfo_children():
            widget.destroy()
        self.micro_grid_vars.clear()
        
        start_date = self.opt_to_start.get()
        end_date = self.opt_to_end.get()
        if start_date == "-" or end_date == "-": return
        
        try:
            d1 = datetime.strptime(start_date, "%Y-%m-%d")
            d2 = datetime.strptime(end_date, "%Y-%m-%d")
            curr = d1
            row_idx = 0
            while curr <= d2:
                d_str = curr.strftime("%Y-%m-%d")
                ctk.CTkLabel(self.micro_grid_frame, text=d_str).grid(row=row_idx, column=0, padx=5, pady=2, sticky="w")
                var = ctk.StringVar(value="Working (No Time Off)")
                opt = ctk.CTkOptionMenu(self.micro_grid_frame, values=["Working (No Time Off)", "Full Day", "1st Half", "2nd Half"], variable=var, width=120)
                opt.grid(row=row_idx, column=1, padx=5, pady=2, sticky="w")
                self.micro_grid_vars[d_str] = var
                curr += timedelta(days=1)
                row_idx += 1
        except Exception as e:
            pass

    def run_to_thread(self):
        mode = self.to_mode_var.get()
        if mode == "macro":
            self.run_to_macro()
        else:
            self.run_to_micro()

    def run_to_macro(self, *args, **kwargs):
        import threading
        def logic_thread():
            params = {}
            params['opt_to_market'] = getattr(self, 'opt_to_market').get() if hasattr(self, 'opt_to_market') else None
            params['opt_to_start'] = getattr(self, 'opt_to_start').get() if hasattr(self, 'opt_to_start') else None
            params['opt_to_end'] = getattr(self, 'opt_to_end').get() if hasattr(self, 'opt_to_end') else None
            params['fct_path'] = getattr(self, 'fct_path').get() if hasattr(self, 'fct_path') else None
            params['df_sch_raw'] = getattr(self, 'df_sch_raw').copy() if hasattr(self, 'df_sch_raw') and getattr(self, 'df_sch_raw') is not None else None
            params['market_vars'] = getattr(self, 'market_vars') if hasattr(self, 'market_vars') else None
            def cb(msg):
                if hasattr(self, 'lbl_to_progress'): self.lbl_to_progress.configure(text=msg)
            res = self.engine.run_to_macro_logic(params, progress_callback=cb)
            if res: self.render_to_macro_results(*res)
        threading.Thread(target=logic_thread, daemon=True).start()
    def run_to_micro(self, *args, **kwargs):
        import threading
        def logic_thread():
            params = {}
            params['opt_to_agent'] = getattr(self, 'opt_to_agent').get() if hasattr(self, 'opt_to_agent') else None
            params['opt_to_start'] = getattr(self, 'opt_to_start').get() if hasattr(self, 'opt_to_start') else None
            params['opt_to_end'] = getattr(self, 'opt_to_end').get() if hasattr(self, 'opt_to_end') else None
            params['opt_to_market'] = getattr(self, 'opt_to_market').get() if hasattr(self, 'opt_to_market') else None
            params['fct_path'] = getattr(self, 'fct_path').get() if hasattr(self, 'fct_path') else None
            params['df_sch_raw'] = getattr(self, 'df_sch_raw').copy() if hasattr(self, 'df_sch_raw') and getattr(self, 'df_sch_raw') is not None else None
            params['market_vars'] = getattr(self, 'market_vars') if hasattr(self, 'market_vars') else None
            def cb(msg):
                if hasattr(self, 'lbl_to_progress'): self.lbl_to_progress.configure(text=msg)
            res = self.engine.run_to_micro_logic(params, progress_callback=cb)
            if res: self.render_to_micro_results(*res)
        threading.Thread(target=logic_thread, daemon=True).start()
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
                dfs_sch = []
                for sp in self.sch_paths:
                    dfs_sch.append(self.engine.parse_verint_schedule(sp))
                self.df_sch_raw = pd.concat(dfs_sch, ignore_index=True)
                
                self.update_date_menus()
                self.populate_tb_dropdowns()
            except Exception as e:
                messagebox.showerror("Error", f"Failed to extract dates: {str(e)}")

    def extract_unique_dates(self):
        if not hasattr(self, 'df_sch_raw') or self.df_sch_raw.empty:
            return []
        
        unique_dates = set()
        for d_str in self.df_sch_raw['Date'].unique():
            if pd.isna(d_str): continue
            try:
                dt = datetime.strptime(str(d_str), '%m/%d/%Y')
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

            if hasattr(self, 'opt_tb_start'):
                self.opt_tb_start.configure(values=dates)
                self.opt_tb_start.set(dates[0])
                self.opt_tb_end.configure(values=dates)
                self.opt_tb_end.set(dates[min(len(dates)-1, 6)])
            
            if hasattr(self, 'opt_nh_start'):
                mondays = [d for d in dates if datetime.strptime(d, "%Y-%m-%d").weekday() == 0]
                if not mondays: 
                    mondays = dates # Fallback to all dates if no Mondays found in data
                self.opt_nh_start.configure(values=mondays)
                self.opt_nh_start.set(mondays[0])
                self.on_nh_start_change(mondays[0])
        
            if hasattr(self, 'opt_nh_market') and hasattr(self, 'market_vars'):
                markets = list(self.market_vars.keys())
                if markets:
                    self.opt_nh_market.configure(values=markets)
                    self.opt_nh_market.set(markets[0])
            
            if hasattr(self, 'opt_sc_start'):
                mondays = [d for d in dates if datetime.strptime(d, "%Y-%m-%d").weekday() == 0]
                if not mondays: 
                    mondays = dates
                self.opt_sc_start.configure(values=mondays)
                self.opt_sc_start.set(mondays[0])
                self.on_sc_start_change(mondays[0])
                
            if hasattr(self, 'opt_sc_market') and hasattr(self, 'market_vars'):
                markets = list(self.market_vars.keys())
                if markets:
                    self.opt_sc_market.configure(values=markets)
                    self.opt_sc_market.set(markets[0])

            if hasattr(self, 'opt_to_start'):
                self.to_dates = dates
                self.opt_to_start.configure(values=dates)
                self.opt_to_start.set(dates[0])
                self.opt_to_end.configure(values=dates)
                self.opt_to_end.set(dates[min(len(dates)-1, 6)])
                
            if hasattr(self, 'opt_to_market') and hasattr(self, 'market_vars'):
                markets = list(self.market_vars.keys())
                if markets:
                    self.opt_to_market.configure(values=markets)
                    self.opt_to_market.set(markets[0])
                    
            if hasattr(self, 'opt_opt_start'):
                mondays = [d for d in dates if datetime.strptime(d, "%Y-%m-%d").weekday() == 0]
                if not mondays: 
                    mondays = dates
                self.opt_opt_start.configure(values=mondays)
                self.opt_opt_start.set(mondays[0])
                self.on_opt_start_change(mondays[0])
                
            if hasattr(self, 'opt_opt_market') and hasattr(self, 'market_vars'):
                markets = list(self.market_vars.keys())
                if markets:
                    self.opt_opt_market.configure(values=markets)
                    self.opt_opt_market.set(markets[0])


            if hasattr(self, 'ot_start'):
                self.ot_start.configure(values=dates)
                self.ot_start.set(dates[0])
                self.ot_end.configure(values=dates)
                self.ot_end.set(dates[min(len(dates)-1, 6)])
                
            if hasattr(self, 'ot_market') and hasattr(self, 'market_vars'):
                markets = list(self.market_vars.keys())
                if markets:
                    self.ot_market.configure(values=markets)
                    self.ot_market.set(markets[0])

    def on_nh_start_change(self, start_date_str):
        # Calculate exactly 6 days after start_date_str
        try:
            st = datetime.strptime(start_date_str, "%Y-%m-%d")
            end = st + timedelta(days=6)
            end_str = end.strftime("%Y-%m-%d")
            # If we want we can check if it's in dates, but we can also just set it visually
            self.opt_nh_end.configure(values=[end_str])
            self.opt_nh_end.set(end_str)
        except Exception:
            pass

    def on_sc_start_change(self, start_date_str):
        try:
            st = datetime.strptime(start_date_str, "%Y-%m-%d")
            end = st + timedelta(days=6)
            end_str = end.strftime("%Y-%m-%d")
            self.opt_sc_end.configure(values=[end_str])
            self.opt_sc_end.set(end_str)
        except Exception:
            pass

    def populate_tb_dropdowns(self):
        if not hasattr(self, 'df_sch_raw') or self.df_sch_raw.empty:
            return
        
        # Check standard columns
        self.emp_col = next((c for c in ['Employee Name', 'Name', 'Agent'] if c in self.df_sch_raw.columns), None)
        self.sup_col = next((c for c in ['Supervisor', 'Manager', 'Team'] if c in self.df_sch_raw.columns), None)

        if not self.emp_col: return

        if self.sup_col:
            sups = ["All"] + sorted([str(s) for s in self.df_sch_raw[self.sup_col].dropna().unique() if str(s).strip()])
            self.opt_tb_supervisor.configure(values=sups)
            self.opt_tb_supervisor.set("All")
        
        self.on_supervisor_select("All")

    def on_supervisor_select(self, selected_sup):
        if not hasattr(self, 'df_sch_raw') or not hasattr(self, 'emp_col') or not self.emp_col:
            return

        for widget in self.agent_list_frame.winfo_children():
            widget.destroy()
        self.agent_checkboxes = {}

        df_filtered = self.df_sch_raw
        if selected_sup != "All" and self.sup_col:
            df_filtered = df_filtered[df_filtered[self.sup_col] == selected_sup]

        agents = sorted([str(a) for a in df_filtered[self.emp_col].dropna().unique() if str(a).strip()])
        
        # Add a Select All
        self.var_select_all = ctk.BooleanVar(value=False)
        cb_all = ctk.CTkCheckBox(self.agent_list_frame, text="Select All", variable=self.var_select_all, command=self.on_select_all_agents)
        cb_all.pack(anchor="w", pady=2)

        for ag in agents:
            var = ctk.BooleanVar(value=False)
            cb = ctk.CTkCheckBox(self.agent_list_frame, text=ag, variable=var)
            cb.pack(anchor="w", pady=2)
            self.agent_checkboxes[ag] = var

    def on_select_all_agents(self):
        val = self.var_select_all.get()
        for var in self.agent_checkboxes.values():
            var.set(val)

    def run_tb_fast_thread(self):
        self._run_tb_optimizer(mode="fast")

    def run_tb_deep_thread(self):
        self._run_tb_optimizer(mode="deep")

    def _run_tb_optimizer(self, mode='deep'):
        import threading
        def logic_thread():
            params = {}
            params['fct_path'] = getattr(self, 'fct_path').get() if hasattr(self, 'fct_path') else None
            params['opt_tb_start'] = getattr(self, 'opt_tb_start').get() if hasattr(self, 'opt_tb_start') else None
            params['opt_tb_end'] = getattr(self, 'opt_tb_end').get() if hasattr(self, 'opt_tb_end') else None
            params['df_sch_raw'] = getattr(self, 'df_sch_raw').copy() if hasattr(self, 'df_sch_raw') and getattr(self, 'df_sch_raw') is not None else None
            params['market_vars'] = getattr(self, 'market_vars') if hasattr(self, 'market_vars') else None
            params['agent_checkboxes'] = getattr(self, 'agent_checkboxes') if hasattr(self, 'agent_checkboxes') else None
            def cb(msg):
                if hasattr(self, 'lbl_progress'): self.lbl_progress.configure(text=msg)
            res = self.engine._run_tb_optimizer_logic(params, progress_callback=cb, mode=mode)
            if res: self.render_tb_results(res)
        threading.Thread(target=logic_thread, daemon=True).start()
    def run_nh_thread(self, mode='deep'):
        import threading
        def logic_thread():
            params = {}
            params['opt_nh_end'] = getattr(self, 'opt_nh_end').get() if hasattr(self, 'opt_nh_end') else None
            params['fct_path'] = getattr(self, 'fct_path').get() if hasattr(self, 'fct_path') else None
            params['entry_nh_count'] = getattr(self, 'entry_nh_count').get() if hasattr(self, 'entry_nh_count') else None
            params['opt_nh_start'] = getattr(self, 'opt_nh_start').get() if hasattr(self, 'opt_nh_start') else None
            params['opt_nh_market'] = getattr(self, 'opt_nh_market').get() if hasattr(self, 'opt_nh_market') else None
            params['df_sch_raw'] = getattr(self, 'df_sch_raw').copy() if hasattr(self, 'df_sch_raw') and getattr(self, 'df_sch_raw') is not None else None
            params['market_vars'] = getattr(self, 'market_vars') if hasattr(self, 'market_vars') else None
            def cb(msg):
                if hasattr(self, 'lbl_nh_progress'): self.lbl_nh_progress.configure(text=msg)
            res = self.engine.run_nh_thread_logic(params, progress_callback=cb, mode=mode)
            if res: self.render_nh_results(*res)
        threading.Thread(target=logic_thread, daemon=True).start()
    def run_simulation(self, *args, **kwargs):
        import threading
        def logic_thread():
            params = {}
            params['fct_path'] = getattr(self, 'fct_path').get() if hasattr(self, 'fct_path') else None
            params['opt_date_start'] = getattr(self, 'opt_date_start').get() if hasattr(self, 'opt_date_start') else None
            params['opt_date_end'] = getattr(self, 'opt_date_end').get() if hasattr(self, 'opt_date_end') else None
            params['df_sch_raw'] = getattr(self, 'df_sch_raw').copy() if hasattr(self, 'df_sch_raw') and getattr(self, 'df_sch_raw') is not None else None
            params['market_vars'] = getattr(self, 'market_vars') if hasattr(self, 'market_vars') else None
            params['market_checkboxes'] = getattr(self, 'market_checkboxes') if hasattr(self, 'market_checkboxes') else None
            def cb(msg):
                if hasattr(self, 'lbl_sim_result'): self.lbl_sim_result.configure(text=msg)
            res = self.engine.run_simulation_logic(params, progress_callback=cb)
            self.render_heatmap(res['df_sim'], self.sim_result_frame)
        if res.get('overall_sla') is not None: self.lbl_sim_result.configure(text=f"Total Sim SLA: {res['overall_sla']*100:.2f}% | Deficit Hours: {res['tot_def_hrs']:.1f}")
        threading.Thread(target=logic_thread, daemon=True).start()
    def render_heatmap(self, df, parent_frame=None):
        if parent_frame is None:
            parent_frame = self.plot_frame
            
        for widget in parent_frame.winfo_children(): widget.destroy()

        if df.empty:
            ctk.CTkLabel(parent_frame, text="No Data to display.").pack(fill="both")
            return
            
        df_plot = df[df['Channel'].isin(['Phone', 'Chat'])].copy()
        if df_plot.empty:
            ctk.CTkLabel(parent_frame, text="No Phone or Chat Data to display.").pack(fill="both")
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

        canvas = FigureCanvasTkAgg(fig, master=parent_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=ctk.BOTH, expand=True)

    def setup_opt_tab(self):
        self.tab_opt.grid_columnconfigure(0, weight=1)
        self.tab_opt.grid_columnconfigure(1, weight=3)
        self.tab_opt.grid_rowconfigure(1, weight=1)

        # Controls Frame
        controls_frame = ctk.CTkFrame(self.tab_opt, width=300)
        controls_frame.grid(row=0, column=0, rowspan=2, sticky="nsew", padx=10, pady=10)
        controls_frame.grid_propagate(False)

        ctk.CTkLabel(controls_frame, text="Shift Optimization Engine", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)

        ctk.CTkLabel(controls_frame, text="Target Market:").pack(anchor="w", padx=10)
        self.opt_opt_market = ctk.CTkOptionMenu(controls_frame, values=["None"])
        self.opt_opt_market.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(controls_frame, text="Date Range (7 days):").pack(anchor="w", padx=10, pady=(10, 0))
        self.opt_opt_start = ctk.CTkOptionMenu(controls_frame, values=["-"], command=self.on_opt_start_change)
        self.opt_opt_start.pack(fill="x", padx=10, pady=5)
        self.opt_opt_end = ctk.CTkEntry(controls_frame, state="disabled")
        self.opt_opt_end.pack(fill="x", padx=10, pady=5)

        self.btn_opt_run_fast = ctk.CTkButton(controls_frame, text="Fast Optimization", command=lambda: threading.Thread(target=self.run_opt_thread, kwargs={'mode': 'fast'}).start(), fg_color="blue", hover_color="darkblue")
        self.btn_opt_run_fast.pack(fill="x", padx=10, pady=(10, 5))

        self.btn_opt_run_deep = ctk.CTkButton(controls_frame, text="Deep Optimization", command=lambda: threading.Thread(target=self.run_opt_thread, kwargs={'mode': 'deep'}).start(), fg_color="green", hover_color="darkgreen")
        self.btn_opt_run_deep.pack(fill="x", padx=10, pady=(5, 20))

        self.lbl_opt_progress = ctk.CTkLabel(controls_frame, text="", text_color="gray")
        self.lbl_opt_progress.pack(pady=5)

        # Content Frame
        self.opt_content_frame = ctk.CTkScrollableFrame(self.tab_opt)
        self.opt_content_frame.grid(row=0, column=1, rowspan=2, sticky="nsew", padx=10, pady=10)

        # Titles for content areas
        ctk.CTkLabel(self.opt_content_frame, text="Recommended Actions", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=5)
        self.opt_actions_frame = ctk.CTkFrame(self.opt_content_frame, fg_color="transparent")
        self.opt_actions_frame.pack(fill="x", pady=5)
        
        ctk.CTkLabel(self.opt_content_frame, text="Daily SLA Impact", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=(15, 5))
        self.opt_sla_frame = ctk.CTkFrame(self.opt_content_frame, fg_color="transparent")
        self.opt_sla_frame.pack(fill="x", pady=5)
        
        ctk.CTkLabel(self.opt_content_frame, text="Interval Heatmap (Optimized FTE Variance)", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=(15, 5))
        self.opt_heatmap_frame = ctk.CTkScrollableFrame(self.opt_content_frame, height=400, fg_color="transparent")
        self.opt_heatmap_frame.pack(fill="both", expand=True, pady=5)

    def on_opt_start_change(self, start_date_str):
        try:
            start_dt = datetime.strptime(start_date_str, "%Y-%m-%d")
            end_dt = start_dt + timedelta(days=6)
            self.opt_opt_end.configure(state="normal")
            self.opt_opt_end.delete(0, "end")
            self.opt_opt_end.insert(0, end_dt.strftime("%Y-%m-%d"))
            self.opt_opt_end.configure(state="disabled")
        except:
            pass




    def run_opt_thread(self, mode='deep'):
        import threading
        def logic_thread():
            params = {}
            params['fct_path'] = getattr(self, 'fct_path').get() if hasattr(self, 'fct_path') else None
            params['opt_opt_end'] = getattr(self, 'opt_opt_end').get() if hasattr(self, 'opt_opt_end') else None
            params['opt_opt_start'] = getattr(self, 'opt_opt_start').get() if hasattr(self, 'opt_opt_start') else None
            params['opt_opt_market'] = getattr(self, 'opt_opt_market').get() if hasattr(self, 'opt_opt_market') else None
            params['df_sch_raw'] = getattr(self, 'df_sch_raw').copy() if hasattr(self, 'df_sch_raw') and getattr(self, 'df_sch_raw') is not None else None
            params['market_vars'] = getattr(self, 'market_vars') if hasattr(self, 'market_vars') else None
            def cb(msg):
                if hasattr(self, 'lbl_opt_progress'): self.lbl_opt_progress.configure(text=msg)
            res = self.engine.run_opt_thread_logic(params, progress_callback=cb, mode=mode)
            if res: self.render_opt_results(*res)
        threading.Thread(target=logic_thread, daemon=True).start()
    def render_opt_results(self, moves_log, base_df, opt_df, tb_dates):
        for w in self.opt_actions_frame.winfo_children(): w.destroy()
        
        headers = ["Original Shift Profile", "Recommended Shift Profile", "FTEs to Move"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(self.opt_actions_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)
            
        row_idx = 1
        day_names = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
        date_objs = [datetime.strptime(d, "%Y-%m-%d") for d in tb_dates]
        day_of_week_idx = [d.weekday() for d in date_objs]
        
        def get_profile_str(key):
            off_days, start, _ = key
            if not off_days: return f"{start} | Off: None"
            off_str = ",".join([day_names[day_of_week_idx[i]] for i in off_days])
            return f"{start} | Off: {off_str}"
            
        for (s_prof, t_prof), count in moves_log.items():
            if count > 0:
                old_str = get_profile_str(s_prof)
                new_str = get_profile_str(t_prof)
                
                ctk.CTkLabel(self.opt_actions_frame, text=old_str, text_color="gray").grid(row=row_idx, column=0, padx=10, pady=2, sticky="w")
                ctk.CTkLabel(self.opt_actions_frame, text=new_str, text_color="green").grid(row=row_idx, column=1, padx=10, pady=2, sticky="w")
                ctk.CTkLabel(self.opt_actions_frame, text=f"{count} FTEs", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=2, padx=10, pady=2)
                row_idx += 1
                
        if row_idx == 1:
            ctk.CTkLabel(self.opt_actions_frame, text="No schedule changes were recommended (already optimal).").grid(row=row_idx, column=0, columnspan=3, pady=10)
            
        for w in self.opt_sla_frame.winfo_children(): w.destroy()
        headers = ["Date", "Baseline SLA", "Optimized SLA"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(self.opt_sla_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)
            
        def get_daily_sla(df, date_str):
            if df.empty: return 0.0
            day_df = df[df['Interval'].dt.strftime('%Y-%m-%d') == date_str]
            if day_df.empty or day_df['Volume'].sum() == 0: return 0.0
            return np.average(day_df['SLA'], weights=day_df['Volume'])
            
        for i, d_str in enumerate(tb_dates):
            b_sla = get_daily_sla(base_df, d_str)
            o_sla = get_daily_sla(opt_df, d_str)
            
            ctk.CTkLabel(self.opt_sla_frame, text=d_str).grid(row=i+1, column=0, padx=10, pady=5)
            ctk.CTkLabel(self.opt_sla_frame, text=f"{b_sla*100:.2f}%").grid(row=i+1, column=1, padx=10, pady=5)
            color = "green" if o_sla >= 0.8 else "red"
            ctk.CTkLabel(self.opt_sla_frame, text=f"{o_sla*100:.2f}%", text_color=color).grid(row=i+1, column=2, padx=10, pady=5)
            
        b_sla_tot = np.average(base_df['SLA'], weights=base_df['Volume']) if base_df['Volume'].sum() > 0 else 0
        o_sla_tot = np.average(opt_df['SLA'], weights=opt_df['Volume']) if opt_df['Volume'].sum() > 0 else 0
        
        row_idx = len(tb_dates) + 1
        ctk.CTkLabel(self.opt_sla_frame, text="Total Period", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=0, padx=10, pady=5)
        ctk.CTkLabel(self.opt_sla_frame, text=f"{b_sla_tot*100:.2f}%", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=1, padx=10, pady=5)
        ctk.CTkLabel(self.opt_sla_frame, text=f"{o_sla_tot*100:.2f}%", text_color="green" if o_sla_tot >= 0.8 else "red", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=2, padx=10, pady=5)
        
        for w in self.opt_heatmap_frame.winfo_children(): w.destroy()
        self.render_heatmap(opt_df, parent_frame=self.opt_heatmap_frame)





    def setup_ot_tab(self):
        self.tab_ot.grid_columnconfigure(0, weight=1)
        self.tab_ot.grid_columnconfigure(1, weight=3)
        self.tab_ot.grid_rowconfigure(0, weight=1)

        controls_frame = ctk.CTkFrame(self.tab_ot, width=300)
        controls_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        controls_frame.grid_propagate(False)

        ctk.CTkLabel(controls_frame, text="Overtime Recommender", font=ctk.CTkFont(size=16, weight="bold")).pack(pady=10)

        ctk.CTkLabel(controls_frame, text="Target Market:").pack(anchor="w", padx=10)
        self.ot_market = ctk.CTkOptionMenu(controls_frame, values=["None"])
        self.ot_market.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(controls_frame, text="Select Start Date:").pack(anchor="w", padx=10, pady=(10, 0))
        self.ot_start = ctk.CTkOptionMenu(controls_frame, values=["-"])
        self.ot_start.pack(fill="x", padx=10, pady=5)
        
        ctk.CTkLabel(controls_frame, text="Select End Date:").pack(anchor="w", padx=10, pady=(10, 0))
        self.ot_end = ctk.CTkOptionMenu(controls_frame, values=["-"])
        self.ot_end.pack(fill="x", padx=10, pady=5)

        self.btn_ot_run = ctk.CTkButton(controls_frame, text="Generate OT Plan", command=lambda: threading.Thread(target=self.run_ot_thread).start(), fg_color="purple", hover_color="darkmagenta")
        self.btn_ot_run.pack(fill="x", padx=10, pady=(20, 5))

        self.lbl_ot_progress = ctk.CTkLabel(controls_frame, text="", text_color="gray")
        self.lbl_ot_progress.pack(pady=5)

        self.ot_content_frame = ctk.CTkScrollableFrame(self.tab_ot)
        self.ot_content_frame.grid(row=0, column=1, sticky="nsew", padx=10, pady=10)

        ctk.CTkLabel(self.ot_content_frame, text="Recommended Overtime (1-Hour Blocks)", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=10)
        self.ot_actions_frame = ctk.CTkFrame(self.ot_content_frame)
        self.ot_actions_frame.pack(fill="x", padx=10, pady=5)

        ctk.CTkLabel(self.ot_content_frame, text="Daily SLA Impact", font=ctk.CTkFont(size=14, weight="bold")).pack(pady=(20, 10))
        self.ot_sla_frame = ctk.CTkFrame(self.ot_content_frame)
        self.ot_sla_frame.pack(fill="x", padx=10, pady=5)

    def run_ot_thread(self, *args, **kwargs):
        import threading
        def logic_thread():
            params = {}
            params['fct_path'] = getattr(self, 'fct_path').get() if hasattr(self, 'fct_path') else None
            params['ot_start'] = getattr(self, 'ot_start').get() if hasattr(self, 'ot_start') else None
            params['ot_end'] = getattr(self, 'ot_end').get() if hasattr(self, 'ot_end') else None
            params['ot_market'] = getattr(self, 'ot_market').get() if hasattr(self, 'ot_market') else None
            params['df_sch_raw'] = getattr(self, 'df_sch_raw').copy() if hasattr(self, 'df_sch_raw') and getattr(self, 'df_sch_raw') is not None else None
            params['market_vars'] = getattr(self, 'market_vars') if hasattr(self, 'market_vars') else None
            def cb(msg):
                if hasattr(self, 'lbl_ot_progress'): self.lbl_ot_progress.configure(text=msg)
            res = self.engine.run_ot_thread_logic(params, progress_callback=cb)
            if res: self.render_ot_results(*res)
        threading.Thread(target=logic_thread, daemon=True).start()
    def render_ot_results(self, recommended_ot, baseline_slas, optimized_slas, failing_days, tb_dates):
        for w in self.ot_actions_frame.winfo_children(): w.destroy()
        
        # Build set of all unique blocks
        all_blocks = list(set(k[1] for k in recommended_ot.keys() if recommended_ot[k] > 0))
        # Sort chronologically, "HH:MM - HH:MM"
        all_blocks.sort()
        
        if not all_blocks:
            ctk.CTkLabel(self.ot_actions_frame, text="No overtime recommendations made.").grid(row=1, column=0, pady=10)
        else:
            # Table headers
            ctk.CTkLabel(self.ot_actions_frame, text="Time Block", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, padx=10, pady=5)
            for col, date_str in enumerate(tb_dates, start=1):
                ctk.CTkLabel(self.ot_actions_frame, text=date_str, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)
                
            # Rows
            for row_idx, block in enumerate(all_blocks, start=1):
                ctk.CTkLabel(self.ot_actions_frame, text=block, font=ctk.CTkFont(weight="bold"), text_color="purple").grid(row=row_idx, column=0, padx=10, pady=2)
                for col, date_str in enumerate(tb_dates, start=1):
                    # Skill is always "Phone & Chat"
                    key = (date_str, block, "Phone & Chat")
                    hours = recommended_ot.get(key, 0.0)
                    if hours > 0:
                        val_str = f"{hours:.1f}"
                    else:
                        val_str = "-"
                    ctk.CTkLabel(self.ot_actions_frame, text=val_str).grid(row=row_idx, column=col, padx=10, pady=2)
            
        for w in self.ot_sla_frame.winfo_children(): w.destroy()
        headers = ["Date", "SLA Before", "SLA After"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(self.ot_sla_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)
            
        for i, d_str in enumerate(failing_days):
            b_sla = baseline_slas.get(d_str, 0.0)
            o_sla = optimized_slas.get(d_str, b_sla)
            
            ctk.CTkLabel(self.ot_sla_frame, text=d_str).grid(row=i+1, column=0, padx=10, pady=5)
            ctk.CTkLabel(self.ot_sla_frame, text=f"{b_sla*100:.2f}%").grid(row=i+1, column=1, padx=10, pady=5)
            color = "green" if o_sla >= 0.8 else "red"
            ctk.CTkLabel(self.ot_sla_frame, text=f"{o_sla*100:.2f}%", text_color=color).grid(row=i+1, column=2, padx=10, pady=5)

if __name__ == "__main__":
    app = WFMApp()
    app.mainloop()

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

        self.btn_opt_run = ctk.CTkButton(controls_frame, text="Run Optimization Engine", command=lambda: threading.Thread(target=self.run_opt_thread).start(), fg_color="green", hover_color="darkgreen")
        self.btn_opt_run.pack(fill="x", padx=10, pady=(20, 5))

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

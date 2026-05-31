import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import re
import math
import customtkinter as ctk

# Optimization algorithm logic for run_opt_thread
def build_run_opt_thread():
    # this will be injected into the class
    code = """
    def run_opt_thread(self):
        self.lbl_opt_progress.configure(text="Running Automated Shift Optimization...")
        self.btn_opt_run.configure(state="disabled")
        try:
            target_mkt = self.opt_opt_market.get()
            start_date = self.opt_opt_start.get()
            end_date = self.opt_opt_end.get()
            fct = self.fct_path.get()
            
            if not hasattr(self, 'df_sch_raw') or getattr(self, 'df_sch_raw', None) is None or getattr(self, 'df_sch_raw').empty:
                self.lbl_opt_progress.configure(text="Error: Schedule not loaded")
                self.btn_opt_run.configure(state="normal")
                return
                
            market_hours = {}
            for mkt, vars in self.market_vars.items():
                market_hours[mkt] = {
                    "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                    "weekend": (vars["we_o"].get(), vars["we_c"].get())
                }
                
            df_forecast = self.parse_fct(fct)
            df_sch_current = self.df_sch_raw.copy()
            target_markets = [target_mkt]
            
            tb_dates = []
            try:
                d1 = datetime.strptime(start_date, "%Y-%m-%d")
                d2 = datetime.strptime(end_date, "%Y-%m-%d")
            except:
                self.lbl_opt_progress.configure(text="Error: Invalid date range")
                self.btn_opt_run.configure(state="normal")
                return
                
            curr = d1
            while curr <= d2:
                tb_dates.append(curr.strftime("%Y-%m-%d"))
                curr += timedelta(days=1)
                
            # Filter schedule for target market and dates active
            m_pattern = "|".join(target_markets) if target_markets else "XYZ_NO_MATCH"
            df_sch_mod = df_sch_current[df_sch_current['Scheduling Period'].str.contains(m_pattern, na=False, case=False)]
            agents = list(df_sch_mod[self.emp_col].dropna().unique())
            
            # Create a simplified internal representation of schedules
            agent_schedules = {}
            
            for agent in agents:
                agent_day_data = {}
                for idx, d_str in enumerate(tb_dates):
                    dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
                    base_date_str = dt_obj.strftime("%m/%d/%Y")
                    a_day = df_sch_current[(df_sch_current['Date'] == base_date_str) & (df_sch_current[self.emp_col] == agent)]
                    if a_day.empty: 
                        agent_day_data[idx] = None
                        continue
                        
                    shift_ass = str(a_day.iloc[0].get('Shift Assignment', ''))
                    if "Off" in shift_ass or "Time" in shift_ass:
                        agent_day_data[idx] = "Off"
                        continue
                        
                    times = re.findall(r'\d{2}/\d{2}/\d{4} \d{1,2}:\d{2} [AP]M', shift_ass)
                    if len(times) == 2:
                        try:
                            st_dt = datetime.strptime(times[0], '%m/%d/%Y %I:%M %p')
                            skill_lower = shift_ass.lower()
                            skill = "Phone & Chat"
                            if "phone" in skill_lower and "chat" not in skill_lower: skill = "Phone"
                            elif "chat" in skill_lower and "phone" not in skill_lower: skill = "Chat"
                            elif "email" in skill_lower: skill = "Email"
                            agent_day_data[idx] = {"start": st_dt.strftime("%H:%M"), "skill": skill, "orig": shift_ass}
                        except:
                            agent_day_data[idx] = None
                    else:
                        agent_day_data[idx] = None
                
                agent_schedules[agent] = agent_day_data
                
            def get_valid_starts(open_str, close_str):
                if open_str == "Closed" or close_str == "Closed": return []
                o_h, o_m = map(int, open_str.split(':'))
                c_h, c_m = map(int, close_str.split(':'))
                o_mins = o_h * 60 + o_m
                c_mins = c_h * 60 + c_m
                max_start_mins = c_mins - 9 * 60
                valid_starts = []
                for h in range(0, 24):
                    for m in [0, 30]:
                        mins = h * 60 + m
                        if o_mins <= mins <= max_start_mins:
                            valid_starts.append(f"{h:02d}:{m:02d}")
                return valid_starts
                
            wd_starts = get_valid_starts(market_hours[target_mkt]["weekday"][0], market_hours[target_mkt]["weekday"][1])
            we_starts = get_valid_starts(market_hours[target_mkt]["weekend"][0], market_hours[target_mkt]["weekend"][1])

            def build_dataframe_from_schedules(agent_sch_dict):
                df_test = df_sch_current.copy()
                mapped_dates = [datetime.strptime(d_str, "%Y-%m-%d").strftime("%m/%d/%Y") for d_str in tb_dates]
                
                # Remove agents from current week
                cond = (df_test['Date'].isin(mapped_dates)) & (df_test[self.emp_col].isin(agent_sch_dict.keys()))
                df_test = df_test[~cond]
                
                new_rows = []
                for agent, sch in agent_sch_dict.items():
                    for idx, day_info in sch.items():
                        base_date_str = mapped_dates[idx]
                        if day_info is None: continue
                        if day_info == "Off":
                            new_rows.append({
                                self.emp_col: agent,
                                'Date': base_date_str,
                                'Scheduling Period': target_mkt,
                                'Shift Assignment': 'Off',
                                'Shift Events': ''
                            })
                            continue
                            
                        # Work day
                        st_dt = datetime.strptime(day_info["start"], "%H:%M")
                        end_dt = st_dt + timedelta(hours=9)
                        
                        b1_s = st_dt + timedelta(hours=1.5)
                        b1_e = b1_s + timedelta(minutes=15)
                        l_s = st_dt + timedelta(hours=3.5)
                        l_e = l_s + timedelta(hours=1)
                        b2_s = st_dt + timedelta(hours=7.5)
                        b2_e = b2_s + timedelta(minutes=15)
                        
                        start_str = f"{base_date_str} {st_dt.strftime('%I:%M %p')}"
                        end_str = f"{base_date_str} {end_dt.strftime('%I:%M %p')}"
                        
                        shift_ass = f"{start_str} - {end_str} {day_info['skill']}"
                        
                        evts = []
                        evts.append(f"Break {base_date_str} {b1_s.strftime('%I:%M %p')} - {base_date_str} {b1_e.strftime('%I:%M %p')}")
                        evts.append(f"Lunch {base_date_str} {l_s.strftime('%I:%M %p')} - {base_date_str} {l_e.strftime('%I:%M %p')}")
                        evts.append(f"Break {base_date_str} {b2_s.strftime('%I:%M %p')} - {base_date_str} {b2_e.strftime('%I:%M %p')}")
                        
                        new_rows.append({
                            self.emp_col: agent,
                            'Date': base_date_str,
                            'Scheduling Period': target_mkt,
                            'Shift Assignment': shift_ass,
                            'Shift Events': " | ".join(evts)
                        })
                        
                if new_rows:
                    df_new = pd.DataFrame(new_rows)
                    for col in df_test.columns:
                        if col not in df_new.columns:
                            df_new[col] = ""
                    df_test = pd.concat([df_test, df_new], ignore_index=True)
                return df_test

            # Base baseline
            self.lbl_opt_progress.configure(text="Calculating baseline...")
            base_df = build_dataframe_from_schedules(agent_schedules)
            
            res_base_df = self.core_math_engine(df_forecast, base_df, target_markets, market_hours, tb_dates[0], tb_dates[-1])
            if res_base_df.empty:
                self.lbl_opt_progress.configure(text="No baseline data.")
                self.btn_opt_run.configure(state="normal")
                return
                
            def get_overall_sla(res_df):
                if res_df.empty or res_df['Volume'].sum() == 0: return 0.0
                return np.average(res_df['SLA'], weights=res_df['Volume'])

            best_sla = get_overall_sla(res_base_df)
            best_schedules = agent_schedules
            best_res_df = res_base_df
            
            # Find optimization moves
            moves_made = 0
            MAX_MOVES = 30 # Cap to keep it within 2-3 mins 30 moves is still significant
            
            # Map of agent's original sch format
            orig_agent_configs = {}
            for agent, sch in agent_schedules.items():
                orig_agent_configs[agent] = {i: (sch[i]["start"] if isinstance(sch[i], dict) else sch[i]) for i in range(7)}
            
            for iteration in range(MAX_MOVES):
                self.lbl_opt_progress.configure(text=f"Optimization Iteration {iteration+1} (Current SLA: {best_sla*100:.2f}%)")
                
                # Analyze intervals to find max surplus and max deficit days
                # Aggregate by day
                best_move = None
                best_move_sla = best_sla
                best_test_schedules = None
                
                # Check top 5 surplus points and bottom 5 deficit points
                daily_vars = []
                for _, row in best_res_df.iterrows():
                    daily_vars.append({
                        "date_idx": tb_dates.index(row['Date']),
                        "time": row['Interval'].strftime("%H:%M"),
                        "var": row['Head_Variance']
                    })
                    
                sorted_vars = sorted(daily_vars, key=lambda x: x["var"])
                deficits = [x for x in sorted_vars if x["var"] < 0][:15] # Top 15 deficit intervals
                surpluses = [x for x in sorted_vars if x["var"] > 0][-15:] # Top 15 surplus intervals
                surpluses.reverse()
                
                # To reduce brute force space:
                # Find an agent working in a surplus interval, and shift them to start earlier/later 
                # to catch the deficit interval on the same day OR swap their day off.
                
                tested_agents = set()
                found_improvement = False
                
                for surp in surpluses:
                    s_day = surp["date_idx"]
                    s_time = surp["time"]
                    s_time_mins = int(s_time.split(":")[0])*60 + int(s_time.split(":")[1])
                    if found_improvement: break
                    
                    for def_int in deficits:
                        d_day = def_int["date_idx"]
                        d_time = def_int["time"]
                        
                        if s_day == d_day:
                            # Try to shift start time
                            for agent in agents:
                                if agent in tested_agents: continue
                                sch = best_schedules[agent]
                                if isinstance(sch[s_day], dict):
                                    a_start = sch[s_day]["start"]
                                    a_start_mins = int(a_start.split(":")[0])*60 + int(a_start.split(":")[1])
                                    
                                    # If agent is working during surplus (start <= s_time < start + 9h)
                                    if a_start_mins <= s_time_mins <= a_start_mins + 9*60:
                                        # Try changing their start time to cover deficit
                                        valid_starts = wd_starts if datetime.strptime(tb_dates[s_day], "%Y-%m-%d").weekday() < 5 else we_starts
                                        
                                        for test_start in valid_starts:
                                            if test_start == a_start: continue
                                            
                                            # Create test schedule
                                            test_sch = {a: best_schedules[a].copy() for a in agents}
                                            test_sch[agent][s_day] = test_sch[agent][s_day].copy()
                                            test_sch[agent][s_day]["start"] = test_start
                                            
                                            df_test = build_dataframe_from_schedules(test_sch)
                                            res_test = self.core_math_engine(df_forecast, df_test, target_markets, market_hours, tb_dates[0], tb_dates[-1])
                                            test_sla = get_overall_sla(res_test)
                                            
                                            if test_sla > best_move_sla + (0.0001): # strictly better
                                                best_move_sla = test_sla
                                                best_test_schedules = test_sch
                                                best_res_df = res_test
                                                found_improvement = True
                                                tested_agents.add(agent)
                                                break # found one improvement on this agent
                                if found_improvement: break
                        if found_improvement: break
                        
                if found_improvement:
                    best_sla = best_move_sla
                    best_schedules = best_test_schedules
                    moves_made += 1
                else:
                    # No improvement found with simple shifts, try days off swaps
                    for surp in surpluses:
                        if found_improvement: break
                        s_day = surp["date_idx"]
                        
                        for def_int in deficits:
                            if found_improvement: break
                            d_day = def_int["date_idx"]
                            if s_day == d_day: continue
                            
                            for agent in agents:
                                if agent in tested_agents: continue
                                sch = best_schedules[agent]
                                
                                # If agent works on s_day but is off on d_day
                                if isinstance(sch[s_day], dict) and sch[d_day] == "Off":
                                    # Swap!
                                    test_sch = {a: best_schedules[a].copy() for a in agents}
                                    test_sch[agent][d_day] = test_sch[agent][s_day].copy()
                                    # Fallback start time for d_day
                                    valid_starts = wd_starts if datetime.strptime(tb_dates[d_day], "%Y-%m-%d").weekday() < 5 else we_starts
                                    if not valid_starts: continue
                                    if test_sch[agent][d_day]["start"] not in valid_starts:
                                        test_sch[agent][d_day]["start"] = valid_starts[0]
                                    test_sch[agent][s_day] = "Off"
                                    
                                    df_test = build_dataframe_from_schedules(test_sch)
                                    res_test = self.core_math_engine(df_forecast, df_test, target_markets, market_hours, tb_dates[0], tb_dates[-1])
                                    test_sla = get_overall_sla(res_test)
                                    
                                    if test_sla > best_move_sla + (0.0001):
                                        best_move_sla = test_sla
                                        best_test_schedules = test_sch
                                        best_res_df = res_test
                                        found_improvement = True
                                        tested_agents.add(agent)
                                        break
                                        
                    if found_improvement:
                        best_sla = best_move_sla
                        best_schedules = best_test_schedules
                        moves_made += 1
                    else:
                        break # No improvements found at all
                        
            self.lbl_opt_progress.configure(text=f"Optimization Complete! Made {moves_made} optimal moves.")
            
            # Post-processing UI updates
            self.render_opt_results(orig_agent_configs, best_schedules, res_base_df, best_res_df, tb_dates)
            
        except Exception as e:
            self.lbl_opt_progress.configure(text=f"Error: {e}")
            import traceback
            traceback.print_exc()
        finally:
            self.btn_opt_run.configure(state="normal")
            
    def render_opt_results(self, orig_configs, best_schedules, base_df, opt_df, tb_dates):
        # 1. Recommended Actions Table
        for w in self.opt_actions_frame.winfo_children(): w.destroy()
        
        headers = ["Agent Name", "Old Shift & Days Off", "Recommended Shift & Days Off"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(self.opt_actions_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)
            
        row_idx = 1
        days_map = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
        for agent in orig_configs.keys():
            old = orig_configs[agent]
            new = {i: (best_schedules[agent][i]["start"] if isinstance(best_schedules[agent][i], dict) else best_schedules[agent][i]) for i in range(7)}
            
            if old != new:
                # Format to string
                old_off = [days_map[i] for i in range(7) if old[i] == "Off"]
                old_starts = set([old[i] for i in range(7) if old[i] != "Off"])
                
                new_off = [days_map[i] for i in range(7) if new[i] == "Off"]
                new_starts = set([new[i] for i in range(7) if new[i] != "Off"])
                
                old_str = f"Starts: {','.join(old_starts) if old_starts else 'N/A'} | Off: {','.join(old_off)}"
                new_str = f"Starts: {','.join(new_starts) if new_starts else 'N/A'} | Off: {','.join(new_off)}"
                
                ctk.CTkLabel(self.opt_actions_frame, text=agent).grid(row=row_idx, column=0, padx=10, pady=2, sticky="w")
                ctk.CTkLabel(self.opt_actions_frame, text=old_str, text_color="gray").grid(row=row_idx, column=1, padx=10, pady=2, sticky="w")
                ctk.CTkLabel(self.opt_actions_frame, text=new_str, text_color="green").grid(row=row_idx, column=2, padx=10, pady=2, sticky="w")
                row_idx += 1
                
        if row_idx == 1:
            ctk.CTkLabel(self.opt_actions_frame, text="No schedule changes were recommended (already optimal).").grid(row=row_idx, column=0, columnspan=3, pady=10)
            
        # 2. Daily SLA Table
        for w in self.opt_sla_frame.winfo_children(): w.destroy()
        headers = ["Date", "Baseline SLA", "Optimized SLA"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(self.opt_sla_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)
            
        def get_daily_sla(df, date_str):
            day_df = df[df['Date'] == date_str]
            if day_df.empty or day_df['Volume'].sum() == 0: return 0.0
            return np.average(day_df['SLA'], weights=day_df['Volume'])
            
        for i, d_str in enumerate(tb_dates):
            b_sla = get_daily_sla(base_df, d_str)
            o_sla = get_daily_sla(opt_df, d_str)
            
            ctk.CTkLabel(self.opt_sla_frame, text=d_str).grid(row=i+1, column=0, padx=10, pady=5)
            ctk.CTkLabel(self.opt_sla_frame, text=f"{b_sla*100:.2f}%").grid(row=i+1, column=1, padx=10, pady=5)
            color = "green" if o_sla >= 0.8 else "red"
            ctk.CTkLabel(self.opt_sla_frame, text=f"{o_sla*100:.2f}%", text_color=color).grid(row=i+1, column=2, padx=10, pady=5)
            
        # Total
        b_sla_tot = np.average(base_df['SLA'], weights=base_df['Volume']) if base_df['Volume'].sum() > 0 else 0
        o_sla_tot = np.average(opt_df['SLA'], weights=opt_df['Volume']) if opt_df['Volume'].sum() > 0 else 0
        
        row_idx = len(tb_dates) + 1
        ctk.CTkLabel(self.opt_sla_frame, text="Total Period", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=0, padx=10, pady=5)
        ctk.CTkLabel(self.opt_sla_frame, text=f"{b_sla_tot*100:.2f}%", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=1, padx=10, pady=5)
        ctk.CTkLabel(self.opt_sla_frame, text=f"{o_sla_tot*100:.2f}%", text_color="green" if o_sla_tot >= 0.8 else "red", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=2, padx=10, pady=5)
        
        # 3. Interval Heatmap
        for w in self.opt_heatmap_frame.winfo_children(): w.destroy()
        self.render_heatmap(opt_df, parent_frame=self.opt_heatmap_frame)
"""
    return code

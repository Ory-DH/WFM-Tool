import pandas as pd
import numpy as np
import math
from datetime import datetime, timedelta
import re
import itertools
from collections import Counter
import copy

class CoreMathEngine:
    def __init__(self, emp_col="Employee Name"):
        self.emp_col = emp_col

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
            
            is_phone = "phone" in shift_assign_lower
            is_chat = "chat" in shift_assign_lower
            is_email = "email" in shift_assign_lower
            
            if not (is_phone or is_chat or is_email):
                continue
            
            if is_phone and is_chat: primary_chn = "Dual"
            elif is_phone: primary_chn = "Phone"
            elif is_chat: primary_chn = "Chat"
            elif is_email: primary_chn = "Email"
                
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

    def core_math_engine(self, df_forecast, df_sch_raw, target_markets, market_hours, start_d, end_d):
        m_pattern = "|".join(target_markets) if target_markets else "XYZ_NO_MATCH"
        df_sch_mod = df_sch_raw[df_sch_raw['Scheduling Period'].str.contains(m_pattern, na=False, case=False)]
        df_forecast_mod = df_forecast[df_forecast['Market'].isin(target_markets)]

        df_supply = self.process_supply_fte(df_sch_mod)

        if not df_supply.empty and not df_forecast_mod.empty:
            df_supply['Date_Str'] = df_supply['Interval'].dt.strftime('%Y-%m-%d')
            valid_dt = set(df_supply['Date_Str'].unique())
            df_supply.drop(columns=['Date_Str'], inplace=True)
            
            df_forecast_mod = df_forecast_mod.copy()
            df_forecast_mod['Date_Str'] = df_forecast_mod['Interval'].dt.strftime('%Y-%m-%d')
            df_forecast_mod = df_forecast_mod[df_forecast_mod['Date_Str'].isin(valid_dt)]
            df_forecast_mod.drop(columns=['Date_Str'], inplace=True)

            df_supply_pivot = df_supply.pivot_table(index=['Interval', 'Market'], columns='Channel', values='FTE', aggfunc='sum').fillna(0).reset_index()
            for c in ['Phone', 'Chat', 'Email', 'Dual']:
                if c not in df_supply_pivot.columns: df_supply_pivot[c] = 0.0

            df_forecast_pivot = df_forecast_mod.pivot_table(index=['Interval', 'Market'], columns='Channel', values=['Volume', 'AHT'], aggfunc='sum').fillna(0).reset_index()
            df_forecast_pivot.columns = [f"{col[0]}_{col[1]}" if col[1] else col[0] for col in df_forecast_pivot.columns]
            for c in ['Volume_Phone', 'Volume_Chat', 'Volume_Email', 'AHT_Phone', 'AHT_Chat', 'AHT_Email']:
                if c not in df_forecast_pivot.columns: df_forecast_pivot[c] = 0.0

            df_sim = pd.merge(df_forecast_pivot, df_supply_pivot, on=['Interval', 'Market'], how='outer').fillna(0)
            
            df_sim['Date_Str'] = df_sim['Interval'].dt.strftime('%Y-%m-%d')
            df_sim = df_sim[(df_sim['Date_Str'] >= start_d) & (df_sim['Date_Str'] <= end_d)]
            df_sim.drop(columns=['Date_Str'], inplace=True)
        else:
            return pd.DataFrame()

        records = []
        for _, row in df_sim.iterrows():
            mkt = row['Market']
            dt = row['Interval']
            
            phone_aht = row['AHT_Phone']
            chat_aht = row['AHT_Chat']
            vol_mod = 0.0
            abs_mod = 0.0
            
            if mkt in self.market_vars:
                mvars = self.market_vars[mkt]
                val = mvars["ph_aht"].get()
                if val.strip(): phone_aht = float(val) * 60.0
                val = mvars["ch_aht"].get()
                if val.strip(): chat_aht = float(val) * 60.0
                
                try: chat_conc = float(mvars["ch_conc"].get())
                except: chat_conc = 2.0
                try: occ = float(mvars["occ"].get()) / 100.0
                except: occ = 0.85
                try: vol_mod = float(mvars["vol_mod"].get()) / 100.0
                except: vol_mod = 0.0
                try: abs_mod = float(mvars["abs_mod"].get()) / 100.0
                except: abs_mod = 0.0
            else:
                chat_conc = 2.0
                occ = 0.85

            phone_vol = row['Volume_Phone'] * (1 + vol_mod)
            chat_vol = row['Volume_Chat'] * (1 + vol_mod)
            phone_fte_dedicated = row['Phone'] * (1 - abs_mod)
            chat_fte_dedicated = row['Chat'] * (1 - abs_mod)
            dual_fte = row['Dual'] * (1 - abs_mod)

            req_phone = self.calc_req_agents(phone_vol, phone_aht, target_time=60, target_sla=0.80, interval_sec=900)
            req_chat_scaled = self.calc_req_agents(chat_vol, chat_aht, target_time=30, target_sla=0.80, interval_sec=900)
            req_chat = req_chat_scaled / chat_conc if chat_conc > 0 else 0

            alloc_phone = 0.0
            alloc_chat = 0.0
            remaining_dual = dual_fte
            
            step = 0.1
            while remaining_dual > 0:
                chunk = min(step, remaining_dual)
                curr_sla_p = self.erlang_c_sla(phone_fte_dedicated + alloc_phone, phone_vol, phone_aht, 60, 900)
                curr_sla_c = self.erlang_c_sla((chat_fte_dedicated + alloc_chat) * chat_conc, chat_vol, chat_aht, 30, 900)
                
                if curr_sla_p <= curr_sla_c: alloc_phone += chunk
                else: alloc_chat += chunk
                remaining_dual -= chunk
                    
            final_phone_fte = phone_fte_dedicated + alloc_phone
            final_chat_fte = chat_fte_dedicated + alloc_chat

            if final_phone_fte <= 0 and phone_vol <= 0: sla_phone = 1.0
            elif final_phone_fte <= 0 and phone_vol > 0: sla_phone = 0.0
            else:
                sla_phone = self.erlang_c_sla(final_phone_fte, phone_vol, phone_aht, target_time=60, interval_sec=900)
                max_occ_fte = final_phone_fte * occ
                req_p_occ = (phone_vol * phone_aht) / 900.0
                if req_p_occ > max_occ_fte and max_occ_fte > 0:
                    sla_phone = min(sla_phone, max_occ_fte / req_p_occ)
            
            head_variance_phone = final_phone_fte - req_phone
            records.append({'Interval': dt, 'Market': mkt, 'Channel': 'Phone', 'Volume': phone_vol, 'AHT': phone_aht, 'FTE': final_phone_fte, 'SLA': sla_phone, 'Head_Variance': head_variance_phone})

            if final_chat_fte <= 0 and chat_vol <= 0: sla_chat = 1.0
            elif final_chat_fte <= 0 and chat_vol > 0: sla_chat = 0.0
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
        
        if df_merged.empty:
            return df_merged
        return df_merged[valid_rows]

    def run_simulation_logic(self, params, progress_callback=None):
        
        fct = params.get("fct_path")
        if not fct or not self.sch_paths:
            pass
            return
            
        try:
            target_markets = [m for m, var in params.get('market_checkboxes').items() if var.get()]

            market_hours = {}
            for mkt, vars in params.get('market_vars').items():
                market_hours[mkt] = {
                    "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                    "weekend": (vars["we_o"].get(), vars["we_c"].get())
                }

            # Execute Core Parsers
            start_d = params.get("opt_date_start").strip()
            end_d = params.get("opt_date_end").strip()
            if start_d == "Select Schedule" or end_d == "Select Schedule" or not start_d or not end_d:
                pass
                return
            
            start_dt = datetime.strptime(start_d, "%Y-%m-%d")
            end_dt = datetime.strptime(end_d, "%Y-%m-%d")
            
            if (end_dt - start_dt).days < 0:
                pass
                return
            if (end_dt - start_dt).days >= 7:
                pass
                return

            df_forecast = self.parse_fct(fct)
            
            # Parse all schedules
            dfs_sch = []
            for sp in self.sch_paths:
                dfs_sch.append(self.parse_verint_schedule(sp))
            df_sch_raw = pd.concat(dfs_sch, ignore_index=True)

            # Filter Schedule by Target Market
            df_merged = self.core_math_engine(df_forecast, df_sch_raw, target_markets, market_hours, start_d, end_d)
            if df_merged.empty:
                pass
                return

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


        except Exception as e:
            pass

        return locals()
    def _run_tb_optimizer_logic(self, params, progress_callback=None, mode="deep"):
        if progress_callback: progress_callback(f"Starting {mode.upper()} simulation...")
        fct = params.get("fct_path")
        if params.get('df_sch_raw') is None or params.get('df_sch_raw', pd.DataFrame()).empty:
            if progress_callback: progress_callback("")
            pass
            return
            
        start_tb = params.get("opt_tb_start")
        end_tb = params.get("opt_tb_end")
        if start_tb == "-" or end_tb == "-":
            if progress_callback: progress_callback("")
            pass
            return

        start_dt = datetime.strptime(start_tb, "%Y-%m-%d")
        end_dt = datetime.strptime(end_tb, "%Y-%m-%d")
        if (end_dt - start_dt).days < 0:
            if progress_callback: progress_callback("")
            pass
            return

        selected_agents = [ag for ag, var in params.get('agent_checkboxes').items() if var.get()]
        if not selected_agents:
            if progress_callback: progress_callback("")
            pass
            return
            
        emp_col = self.emp_col
        df_sch_raw = params.get('df_sch_raw').copy()
        agent_schedules = df_sch_raw[df_sch_raw[emp_col].isin(selected_agents)]
        target_markets = []
        for m in params.get('market_vars').keys():
            if agent_schedules['Scheduling Period'].str.contains(m, na=False, case=False).any():
                target_markets.append(m)
                
        if not target_markets:
            if progress_callback: progress_callback("")
            pass
            return

        market_hours = {}
        for mkt, vars in params.get('market_vars').items():
            market_hours[mkt] = {
                "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                "weekend": (vars["we_o"].get(), vars["we_c"].get())
            }

        df_forecast = self.parse_fct(fct)

        tb_dates = []
        curr = start_dt
        while curr <= end_dt:
            tb_dates.append(curr.strftime("%Y-%m-%d"))
            curr += timedelta(days=1)

        results = []
        
        # Calculate daily baselines to avoid repeated full calculation
        for i, d_str in enumerate(tb_dates):
            if progress_callback: progress_callback(f"Analyzing {d_str} ({i+1}/{len(tb_dates)})...")
            df_merged_init = self.core_math_engine(df_forecast, df_sch_raw, target_markets, market_hours, d_str, d_str)
            if df_merged_init.empty:
                continue

            init_sla = np.average(df_merged_init['SLA'], weights=df_merged_init['Volume']) if df_merged_init['Volume'].sum() > 0 else df_merged_init['SLA'].mean()

            # Now modify schedule: check selected agents
            try:
                emp_col = self.emp_col
                date_mask = df_sch_raw['Date'].apply(lambda x: datetime.strptime(str(x), '%m/%d/%Y').strftime('%Y-%m-%d') if pd.notna(x) else "") == d_str
                agent_mask = df_sch_raw[emp_col].isin(selected_agents)
                
                # Count scheduled
                active_mask = date_mask & agent_mask & df_sch_raw['Shift Assignment'].notna() & (~df_sch_raw['Shift Assignment'].str.lower().isin(['off', '']))
                scheduled_count = active_mask.sum()

                # Simulate pulling offline
                df_sch_mod = df_sch_raw.copy()
                df_sch_mod.loc[active_mask, 'Shift Assignment'] = 'OFF'

                df_merged_mod = self.core_math_engine(df_forecast, df_sch_mod, target_markets, market_hours, d_str, d_str)
                mod_sla = np.average(df_merged_mod['SLA'], weights=df_merged_mod['Volume']) if df_merged_mod['Volume'].sum() > 0 else df_merged_mod['SLA'].mean()
                
                backfill_shifts = []
                target_sla = 0.80

                # Iterative Greedy Backfill Solver
                if mod_sla < target_sla:
                    df_sch_current = df_sch_mod.copy()
                    current_sla = mod_sla
                    
                    dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
                    base_date_str = dt_obj.strftime("%m/%d/%Y")
                    is_weekend = dt_obj.weekday() >= 5
                    open_str, close_str = market_hours[target_markets[0]]["weekend"] if is_weekend else market_hours[target_markets[0]]["weekday"]
                    
                    def parse_mnts(t_str):
                        parts = t_str.split(':')
                        return int(parts[0]) * 60 + int(parts[1])
                        
                    open_mins = parse_mnts(open_str)
                    close_mins = parse_mnts(close_str)
                    if close_mins <= open_mins: close_mins += 24*60
                    
                    if mode == "deep":
                        shift_starts = []
                        for h in range(6, 18):  # Business hours 06:00 to 17:30
                            shift_starts.append(f"{h:02d}:00")
                            shift_starts.append(f"{h:02d}:30")
                            
                        for _ in range(50):
                            if current_sla >= target_sla:
                                break
                                
                            best_sla = -1
                            best_start = None
                            best_dummy_row = None
                            
                            for st_time in shift_starts:
                                st_dt = datetime.strptime(st_time, "%H:%M")
                                end_dt = st_dt + timedelta(hours=9)
                                
                                st_mins = st_dt.hour * 60 + st_dt.minute
                                end_mins = st_mins + 9 * 60
                                if st_mins < open_mins or end_mins > close_mins:
                                    continue
                                
                                start_str = f"{base_date_str} {st_dt.strftime('%I:%M %p')}"
                                end_str = f"{base_date_str} {end_dt.strftime('%I:%M %p')}"
                                
                                shift_assign_str = f"{start_str} - {end_str} Phone & Chat"
                                
                                b1_s = st_dt + timedelta(hours=1.5)
                                b1_e = b1_s + timedelta(minutes=15)
                                l_s = st_dt + timedelta(hours=3.5)
                                l_e = l_s + timedelta(hours=1)
                                b2_s = st_dt + timedelta(hours=7.5)
                                b2_e = b2_s + timedelta(minutes=15)
                                
                                events_str = f"Break {base_date_str} {b1_s.strftime('%I:%M %p')} - {base_date_str} {b1_e.strftime('%I:%M %p')} ; Lunch {base_date_str} {l_s.strftime('%I:%M %p')} - {base_date_str} {l_e.strftime('%I:%M %p')} ; Break {base_date_str} {b2_s.strftime('%I:%M %p')} - {base_date_str} {b2_e.strftime('%I:%M %p')}"
                                
                                dummy_row = pd.DataFrame([{
                                    "Date": base_date_str,
                                    "Scheduling Period": target_markets[0],
                                    "Shift Assignment": shift_assign_str,
                                    "Shift Events": events_str,
                                    self.emp_col: f"Backfill_{len(backfill_shifts)}"
                                }])
                                
                                df_test = pd.concat([df_sch_current, dummy_row], ignore_index=True)
                                df_test_merged = self.core_math_engine(df_forecast, df_test, target_markets, market_hours, d_str, d_str)
                                test_sla = np.average(df_test_merged['SLA'], weights=df_test_merged['Volume']) if df_test_merged['Volume'].sum() > 0 else df_test_merged['SLA'].mean()
                                
                                if test_sla > best_sla:
                                    best_sla = test_sla
                                    best_start = st_time
                                    best_dummy_row = dummy_row
                                    
                            if best_start is None or best_sla <= current_sla + 0.0001:
                                break
                                
                            df_sch_current = pd.concat([df_sch_current, best_dummy_row], ignore_index=True)
                            end_time_str = (datetime.strptime(best_start, "%H:%M") + timedelta(hours=9)).strftime("%H:%M")
                            backfill_shifts.append(f"{best_start}-{end_time_str} (Phone & Chat)")
                            current_sla = best_sla
                    elif mode == "fast":
                        df_deficit = df_merged_mod.groupby('Interval')['Head_Variance'].sum()
                        if not df_deficit.empty:
                            intervals = df_deficit.index
                            deficit_array = df_deficit.values.copy()
                            
                            shift_len = 36
                            shift_profile = np.ones(shift_len)
                            shift_profile[6] = 0
                            shift_profile[14:18] = 0
                            shift_profile[30] = 0
                            
                            if len(intervals) > shift_len:
                                for _ in range(50):
                                    if current_sla >= target_sla:
                                        break
                                        
                                    best_reduction = 0
                                    best_start_idx = 0
                                    best_start = None
                                    
                                    for start_idx in range(len(intervals) - shift_len + 1):
                                        st_time_obj = intervals[start_idx]
                                        if st_time_obj.minute not in [0, 30]:
                                            continue
                                            
                                        st_mins = st_time_obj.hour * 60 + st_time_obj.minute
                                        end_mins = st_mins + 9 * 60
                                        if st_mins < open_mins or end_mins > close_mins:
                                            continue
                                            
                                        slice_def = deficit_array[start_idx:start_idx+shift_len]
                                        covered = np.minimum(np.maximum(-slice_def, 0), shift_profile)
                                        reduction = covered.sum()
                                        
                                        if reduction > best_reduction:
                                            best_reduction = reduction
                                            best_start_idx = start_idx
                                            best_start = intervals[start_idx].strftime("%H:%M")
                                            
                                    if best_reduction > 1.0:
                                        deficit_array[best_start_idx:best_start_idx+shift_len] += shift_profile
                                        
                                        st_dt = datetime.strptime(best_start, "%H:%M")
                                        end_dt = st_dt + timedelta(hours=9)
                                        start_str = f"{base_date_str} {st_dt.strftime('%I:%M %p')}"
                                        end_str = f"{base_date_str} {end_dt.strftime('%I:%M %p')}"
                                        shift_assign_str = f"{start_str} - {end_str} Phone & Chat"
                                        
                                        b1_s = st_dt + timedelta(hours=1.5)
                                        b1_e = b1_s + timedelta(minutes=15)
                                        l_s = st_dt + timedelta(hours=3.5)
                                        l_e = l_s + timedelta(hours=1)
                                        b2_s = st_dt + timedelta(hours=7.5)
                                        b2_e = b2_s + timedelta(minutes=15)
                                        events_str = f"Break {base_date_str} {b1_s.strftime('%I:%M %p')} - {base_date_str} {b1_e.strftime('%I:%M %p')} ; Lunch {base_date_str} {l_s.strftime('%I:%M %p')} - {base_date_str} {l_e.strftime('%I:%M %p')} ; Break {base_date_str} {b2_s.strftime('%I:%M %p')} - {base_date_str} {b2_e.strftime('%I:%M %p')}"
                                        
                                        dummy_row = pd.DataFrame([{
                                            "Date": base_date_str,
                                            "Scheduling Period": target_markets[0],
                                            "Shift Assignment": shift_assign_str,
                                            "Shift Events": events_str,
                                            self.emp_col: f"Backfill_{len(backfill_shifts)}"
                                        }])
                                        df_sch_current = pd.concat([df_sch_current, dummy_row], ignore_index=True)
                                        backfill_shifts.append(f"{best_start}-{end_dt.strftime('%H:%M')} (Phone & Chat)")
                                        
                                        df_test_merged = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, d_str, d_str)
                                        current_sla = np.average(df_test_merged['SLA'], weights=df_test_merged['Volume']) if df_test_merged['Volume'].sum() > 0 else df_test_merged['SLA'].mean()
                                    else:
                                        break
                        
                    from collections import Counter
                    counts = Counter(backfill_shifts)
                    backfill_shifts = [f"{v}x {k}" for k, v in counts.items()]
                
                results.append({
                    "Date": d_str,
                    "Scheduled": scheduled_count,
                    "Init SLA": init_sla,
                    "Post-TB SLA": current_sla if mod_sla < target_sla else mod_sla,
                    "Backfills": ", ".join(backfill_shifts) if backfill_shifts else "None Required"
                })

            except Exception as e:
                print("Error processing", d_str, ":", e)

        # Sort by Post-TB SLA descending (least impact)
        results.sort(key=lambda x: x["Post-TB SLA"], reverse=True)
        top_3 = results[:3]

        # Update table
        for widget in self.tb_table_frame.winfo_children():
            widget.destroy()

        if not top_3:
            ctk.CTkLabel(self.tb_table_frame, text="No data available for selected range.", text_color="gray").pack(pady=20)
            return

        headers = ["Recommended Date", "Agents Scheduled", "Initial SLA", "Post-TB SLA", "Recommended Backfill Shifts"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(self.tb_table_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)

        for row, res in enumerate(top_3):
            ctk.CTkLabel(self.tb_table_frame, text=res["Date"]).grid(row=row+1, column=0, padx=10, pady=5)
            ctk.CTkLabel(self.tb_table_frame, text=str(res["Scheduled"])).grid(row=row+1, column=1, padx=10, pady=5)
            ctk.CTkLabel(self.tb_table_frame, text=f"{res['Init SLA']*100:.1f}%").grid(row=row+1, column=2, padx=10, pady=5)
            
            post_color = "green" if res["Post-TB SLA"] >= 0.8 else "red"
            ctk.CTkLabel(self.tb_table_frame, text=f"{res['Post-TB SLA']*100:.1f}%", text_color=post_color).grid(row=row+1, column=3, padx=10, pady=5)
            
            ctk.CTkLabel(self.tb_table_frame, text=res["Backfills"]).grid(row=row+1, column=4, padx=10, pady=5)
            
        if progress_callback: progress_callback(f"Optimization completed ({mode.upper()}).")

    def run_nh_thread_logic(self, params, progress_callback=None, mode="deep"):
        if progress_callback: progress_callback(f"Starting New Hire Recommender ({mode.upper()})...")
        try:
            num_hires = int(params.get("entry_nh_count"))
        except ValueError:
            pass
            if progress_callback: progress_callback("")
            return

        target_mkt = params.get("opt_nh_market")
        if target_mkt == "None":
            pass
            if progress_callback: progress_callback("")
            return

        start_nh = params.get("opt_nh_start")
        end_nh = params.get("opt_nh_end")
        if start_nh == "-" or end_nh == "-":
            pass
            if progress_callback: progress_callback("")
            return

        fct = params.get("fct_path")
        if params.get('df_sch_raw') is None or params.get('df_sch_raw', pd.DataFrame()).empty:
            pass
            if progress_callback: progress_callback("")
            return

        market_hours = {}
        for mkt, vars in params.get('market_vars').items():
            market_hours[mkt] = {
                "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                "weekend": (vars["we_o"].get(), vars["we_c"].get())
            }
            
        df_forecast = self.parse_fct(fct)
        df_sch_current = params.get('df_sch_raw').copy()
        
        target_markets = [target_mkt]
        nh_results = []
        
        tb_dates = []
        start_dt = datetime.strptime(start_nh, "%Y-%m-%d")
        curr = start_dt
        for _ in range(7):
            tb_dates.append(curr.strftime("%Y-%m-%d"))
            curr += timedelta(days=1)
            
        # Initial baseline
        init_slas = []
        init_vols = []
        for d_str in tb_dates:
            df_merged = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, d_str, d_str)
            if not df_merged.empty:
                init_slas.append(np.average(df_merged['SLA'], weights=df_merged['Volume']) if df_merged['Volume'].sum() > 0 else df_merged['SLA'].mean())
                init_vols.append(df_merged['Volume'].sum())
                
        if sum(init_vols) > 0:
            init_overall_sla = np.average(init_slas, weights=init_vols)
        else:
            init_overall_sla = np.mean(init_slas) if init_slas else 0
            
        original_overall_sla = init_overall_sla
        original_daily_slas = init_slas.copy()
            
        shift_starts = []
        for h in range(6, 18):
            shift_starts.append(f"{h:02d}:00")
            shift_starts.append(f"{h:02d}:30")
            
        off_pairs = [(0,1), (1,2), (2,3), (3,4), (4,5), (5,6), (6,0)] # 0 is Monday
        
        for nh_idx in range(num_hires):
            if progress_callback: progress_callback(f"Evaluating NH {nh_idx + 1} / {num_hires}...")
            best_lift = -float('inf')
            best_dummy_rows = None
            best_desc = None
            best_overall_sla = init_overall_sla
            
            # Pre-calculate deficit for Fast mode
            if mode == "fast":
                deficit_map = {}
                for d_str in tb_dates:
                    df_merged = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, d_str, d_str)
                    if not df_merged.empty:
                        for _, row in df_merged.iterrows():
                            time_str = row['Interval'].strftime("%H:%M")
                            deficit_map[(d_str, time_str)] = deficit_map.get((d_str, time_str), 0) + row['Head_Variance']
                            
            for st_time in shift_starts:
                st_dt = datetime.strptime(st_time, "%H:%M")
                open_str_wk, close_str_wk = market_hours[target_mkt]["weekday"]
                open_str_we, close_str_we = market_hours[target_mkt]["weekend"]
                
                def parse_mnts(t_str):
                    parts = t_str.split(':')
                    return int(parts[0]) * 60 + int(parts[1])
                    
                st_mins = st_dt.hour * 60 + st_dt.minute
                end_mins = st_mins + 9 * 60
                
                o_wk, c_wk = parse_mnts(open_str_wk), parse_mnts(close_str_wk)
                if c_wk <= o_wk: c_wk += 24*60
                o_we, c_we = parse_mnts(open_str_we), parse_mnts(close_str_we)
                if c_we <= o_we: c_we += 24*60
                
                end_dt = st_dt + timedelta(hours=9)
                b1_s = st_dt + timedelta(hours=1.5)
                b1_e = b1_s + timedelta(minutes=15)
                l_s = st_dt + timedelta(hours=3.5)
                l_e = l_s + timedelta(hours=1)
                b2_s = st_dt + timedelta(hours=7.5)
                b2_e = b2_s + timedelta(minutes=15)
                
                for off_pair in off_pairs:
                    dummy_rows_for_nh = []
                    desc_off_days = []
                    valid_shift = True
                    
                    for d_str in tb_dates:
                        dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
                        wd = dt_obj.weekday()
                        
                        if wd in off_pair:
                            if desc_off_days.count(dt_obj.strftime("%A")) == 0:
                                desc_off_days.append(dt_obj.strftime("%A"))
                            continue
                            
                        # Validate shift against this specific working day
                        if wd >= 5: # Weekend
                            if st_mins < o_we or end_mins > c_we:
                                valid_shift = False
                                break
                        else: # Weekday
                            if st_mins < o_wk or end_mins > c_wk:
                                valid_shift = False
                                break
                                
                    if not valid_shift: continue
                    
                    for d_str in tb_dates:
                        dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
                        base_date_str = dt_obj.strftime("%m/%d/%Y")
                        wd = dt_obj.weekday()
                        
                        if wd in off_pair:
                            continue
                            
                        start_str = f"{base_date_str} {st_dt.strftime('%I:%M %p')}"
                        end_str = f"{base_date_str} {end_dt.strftime('%I:%M %p')}"
                        shift_assign_str = f"{start_str} - {end_str} Phone & Chat"
                        events_str = f"Break {base_date_str} {b1_s.strftime('%I:%M %p')} - {base_date_str} {b1_e.strftime('%I:%M %p')} ; Lunch {base_date_str} {l_s.strftime('%I:%M %p')} - {base_date_str} {l_e.strftime('%I:%M %p')} ; Break {base_date_str} {b2_s.strftime('%I:%M %p')} - {base_date_str} {b2_e.strftime('%I:%M %p')}"
                        
                        dummy_rows_for_nh.append({
                            "Date": base_date_str,
                            "Scheduling Period": target_mkt,
                            "Shift Assignment": shift_assign_str,
                            "Shift Events": events_str,
                            self.emp_col: f"NewHire_{nh_idx+1}"
                        })
                        
                    if not dummy_rows_for_nh: continue
                    
                    if mode == "fast":
                        coverage_score = 0
                        for d_str in tb_dates:
                            dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
                            if dt_obj.weekday() in off_pair: continue
                            
                            curr_dt = st_dt
                            for i in range(36):
                                time_str = curr_dt.strftime("%H:%M")
                                head_val = 0 if i == 6 or (14 <= i <= 17) or i == 30 else 1
                                variance = deficit_map.get((d_str, time_str), 0)
                                if variance < 0:
                                    coverage_score += min(-variance, head_val)
                                curr_dt += timedelta(minutes=15)
                                
                        if coverage_score > best_lift:
                            best_lift = coverage_score
                            best_dummy_rows = dummy_rows_for_nh
                            best_desc = {
                                "Shift": f"{st_time}-{end_dt.strftime('%H:%M')}",
                                "Days Off": ", ".join(desc_off_days),
                                "Skill": "Phone & Chat"
                            }
                    else:
                        df_test = pd.concat([df_sch_current, pd.DataFrame(dummy_rows_for_nh)], ignore_index=True)
                        
                        test_slas = []
                        test_vols = []
                        for d_str in tb_dates:
                            dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
                            if dt_obj.weekday() in off_pair:
                                # Use initial SLA for off days to save calculation time
                                idx = tb_dates.index(d_str)
                                test_slas.append(init_slas[idx])
                                test_vols.append(init_vols[idx])
                            else:
                                df_merged = self.core_math_engine(df_forecast, df_test, target_markets, market_hours, d_str, d_str)
                                if not df_merged.empty:
                                    test_slas.append(np.average(df_merged['SLA'], weights=df_merged['Volume']) if df_merged['Volume'].sum() > 0 else df_merged['SLA'].mean())
                                    test_vols.append(df_merged['Volume'].sum())
                                    
                        if sum(test_vols) > 0:
                            test_overall_sla = np.average(test_slas, weights=test_vols)
                        else:
                            test_overall_sla = np.mean(test_slas) if test_slas else 0
                            
                        lift = test_overall_sla - init_overall_sla
                        
                        if lift > best_lift:
                            best_lift = lift
                            best_dummy_rows = dummy_rows_for_nh
                            best_overall_sla = test_overall_sla
                            best_desc = {
                                "Shift": f"{st_time}-{end_dt.strftime('%H:%M')}",
                                "Days Off": ", ".join(desc_off_days),
                                "Skill": "Phone & Chat"
                            }
                        
            if best_desc:
                df_sch_current = pd.concat([df_sch_current, pd.DataFrame(best_dummy_rows)], ignore_index=True)
                
                # Recalculate daily init array to be accurate for next NH and output SLA lift in both modes
                init_slas = []
                init_vols = []
                for d_str in tb_dates:
                    df_merged = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, d_str, d_str)
                    if not df_merged.empty:
                        init_slas.append(np.average(df_merged['SLA'], weights=df_merged['Volume']) if df_merged['Volume'].sum() > 0 else df_merged['SLA'].mean())
                        init_vols.append(df_merged['Volume'].sum())
                    else:
                        init_slas.append(0.0)
                        init_vols.append(0)
                        
                if sum(init_vols) > 0:
                    best_overall_sla = np.average(init_slas, weights=init_vols)
                else:
                    best_overall_sla = np.mean(init_slas) if init_slas else 0
                    
                init_overall_sla = best_overall_sla
                        
                nh_results.append({
                    "NH": f"NH {nh_idx+1}",
                    "Skill": best_desc["Skill"],
                    "Shift": best_desc["Shift"],
                    "Days Off": best_desc["Days Off"],
                    "Lift": best_lift,
                    "New SLA": best_overall_sla,
                    "Daily SLAs": init_slas.copy()
                })
                
        # Calculate Final Data for Heatmap and Daily Stats
        all_merged_dfs = []
        for d_str in tb_dates:
            df_merged = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, d_str, d_str)
            if not df_merged.empty:
                df_merged['Date_Str'] = d_str
                # Add a 30min bucket string
                df_merged['30min'] = df_merged['Interval'].dt.floor('30min').dt.strftime('%H:%M')
                all_merged_dfs.append(df_merged)
                
        final_merged_df = pd.concat(all_merged_dfs, ignore_index=True) if all_merged_dfs else pd.DataFrame()
                
        # Update UI
        for widget in self.nh_table_frame.winfo_children():
            widget.destroy()
            
        if not nh_results:
            ctk.CTkLabel(self.nh_table_frame, text="No new hires required to hit targets or no valid shifts found.", text_color="gray").pack(pady=20)
            if progress_callback: progress_callback("Optimization completed.")
            return

        headers = ["New Hire", "Recommended Skill", "Shift Time (9h)", "Recommended Days Off"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(self.nh_table_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)

        for row, res in enumerate(nh_results):
            ctk.CTkLabel(self.nh_table_frame, text=res["NH"]).grid(row=row+1, column=0, padx=10, pady=5)
            ctk.CTkLabel(self.nh_table_frame, text=res["Skill"]).grid(row=row+1, column=1, padx=10, pady=5)
            ctk.CTkLabel(self.nh_table_frame, text=res["Shift"]).grid(row=row+1, column=2, padx=10, pady=5)
            ctk.CTkLabel(self.nh_table_frame, text=res["Days Off"]).grid(row=row+1, column=3, padx=10, pady=5)
            
        # Daily SLA rendering
        for widget in self.nh_daily_frame.winfo_children():
            widget.destroy()
            
        final_daily_slas = nh_results[-1]["Daily SLAs"] if nh_results else original_daily_slas
        
        headers_daily = ["Date", "SLA Before (Base)", "SLA After (New Hires)"]
        for col, text in enumerate(headers_daily):
            ctk.CTkLabel(self.nh_daily_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)
            
        for i, d_str in enumerate(tb_dates):
            ctk.CTkLabel(self.nh_daily_frame, text=d_str).grid(row=i+1, column=0, padx=10, pady=5)
            ctk.CTkLabel(self.nh_daily_frame, text=f"{original_daily_slas[i] * 100:.2f}%").grid(row=i+1, column=1, padx=10, pady=5)
            
            post_sla = final_daily_slas[i]
            post_color = "green" if post_sla >= 0.8 else "red"
            ctk.CTkLabel(self.nh_daily_frame, text=f"{post_sla * 100:.2f}%", text_color=post_color).grid(row=i+1, column=2, padx=10, pady=5)
            
        # Total Period SLA row
        row_idx = len(tb_dates) + 1
        ctk.CTkLabel(self.nh_daily_frame, text="Total Period", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=0, padx=10, pady=5)
        ctk.CTkLabel(self.nh_daily_frame, text=f"{original_overall_sla * 100:.2f}%", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=1, padx=10, pady=5)
        
        final_sla = nh_results[-1]["New SLA"]
        ctk.CTkLabel(self.nh_daily_frame, text=f"{final_sla * 100:.2f}%", font=ctk.CTkFont(weight="bold"), text_color="green" if final_sla >= 0.8 else "red").grid(row=row_idx, column=2, padx=10, pady=5)

        # Interval Heatmap Rendering


        if progress_callback: progress_callback(f"Aggregate Weekly SLA: {original_overall_sla * 100:.2f}% (Before) ➔ {final_sla * 100:.2f}% (After)")
        if progress_callback: progress_callback(f"Optimization completed ({mode.upper()}).")

    # ---------------- MATHEMATICS ---------------- #
    def run_sc_thread_logic(self, params, progress_callback=None):
        if progress_callback: progress_callback("Starting SLA Simulation...")
        
        target_mkt = params.get("opt_sc_market")
        start_date = params.get("opt_sc_start")
        fct = params.get("fct_path")
        
        if params.get('df_sch_raw') is None or params.get('df_sch_raw', pd.DataFrame()).empty:
            if progress_callback: progress_callback("Error: Schedule not loaded")
            return
            
        if not hasattr(self, 'sc_agent_vars') or not self.sc_agent_vars:
            if progress_callback: progress_callback("Error: No agents loaded")
            return
            
        market_hours = {}
        for mkt, vars in params.get('market_vars').items():
            market_hours[mkt] = {
                "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                "weekend": (vars["we_o"].get(), vars["we_c"].get())
            }
            
        df_forecast = self.parse_fct(fct)
        df_sch_current = params.get('df_sch_raw').copy()
        target_markets = [target_mkt]
        
        tb_dates = []
        start_dt = datetime.strptime(start_date, "%Y-%m-%d")
        curr = start_dt
        for _ in range(7):
            tb_dates.append(curr.strftime("%Y-%m-%d"))
            curr += timedelta(days=1)
            
        # 1) Calculate baseline SLA
        init_slas = []
        init_vols = []
        for d_str in tb_dates:
            df_merged = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, d_str, d_str)
            if not df_merged.empty:
                init_slas.append(np.average(df_merged['SLA'], weights=df_merged['Volume']) if df_merged['Volume'].sum() > 0 else df_merged['SLA'].mean())
                init_vols.append(df_merged['Volume'].sum())
            else:
                init_slas.append(0.0)
                init_vols.append(0)
                
        if sum(init_vols) > 0:
            init_overall_sla = np.average(init_slas, weights=init_vols)
        else:
            init_overall_sla = np.mean(init_slas) if init_slas else 0
            
        # 2) Process modified agents
        modified_agents = []
        for agent, vars in self.sc_agent_vars.items():
            s = vars["skill"].get()
            st_wd = vars["start_wd"].get()
            st_sa = vars["start_sat"].get()
            st_su = vars["start_sun"].get()
            do_list = [i for i, v in enumerate(vars["days_off"]) if v.get() == 1]
            if s != "Unchanged" or st_wd != "Unchanged" or st_sa != "Unchanged" or st_su != "Unchanged" or len(do_list) > 0:
                modified_agents.append((agent, s, st_wd, st_sa, st_su, do_list))
                
        emp_col = self.emp_col
        mod_agent_names = [x[0] for x in modified_agents]
        
        # Remove modified agents entirely from current copy
        df_sch_sim = df_sch_current[~df_sch_current[emp_col].isin(mod_agent_names)].copy()
        
        new_rows = []
        # Fallback values from original schedule
        for agent, skill_opt, st_wd, st_sa, st_su, do_list in modified_agents:
            agent_original = df_sch_current[df_sch_current[emp_col] == agent]
            
            # Find an original start time & skill if unmodified
            fallback_st = None
            fallback_skill = "Phone & Chat"
            orig_off_days = []
            
            for d_str in tb_dates:
                dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
                base_date_str = dt_obj.strftime("%m/%d/%Y")
                wd = dt_obj.weekday()
                
                # Check original schedule on this day
                orig_day = agent_original[agent_original['Date'] == base_date_str]
                if not orig_day.empty:
                    shift_ass = str(orig_day.iloc[0].get('Shift Assignment', ''))
                    # Match time
                    time_match = re.search(r'(\d{2}:\d{2}\s*[AP]M)\s*-', shift_ass)
                    if time_match and not fallback_st:
                        time_str = time_match.group(1)
                        try:
                            fallback_st = datetime.strptime(time_str, "%I:%M %p").strftime("%H:%M")
                        except: pass
                    
                    if "Phone & Chat" in shift_ass: fallback_skill = "Phone & Chat"
                    elif "Phone" in shift_ass: fallback_skill = "Phone"
                    elif "Chat" in shift_ass: fallback_skill = "Chat"
                else:
                    orig_off_days.append(wd)
                    
            final_skill = skill_opt if skill_opt != "Unchanged" else fallback_skill
            final_off_pair = do_list if len(do_list) == 2 else (orig_off_days if len(orig_off_days) >= 2 else [5, 6])
            
            # Generate 7 days for this agent
            for d_str in tb_dates:
                dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
                base_date_str = dt_obj.strftime("%m/%d/%Y")
                wd = dt_obj.weekday()
                
                if wd in final_off_pair:
                    continue
                    
                if wd < 5:
                    day_start_opt = st_wd
                elif wd == 5:
                    day_start_opt = st_sa
                else:
                    day_start_opt = st_su
                    
                final_start = day_start_opt if day_start_opt != "Unchanged" else (fallback_st if fallback_st else "08:00")
                if final_start in ["Closed", "No Valid Shift"]: continue
                
                st_dt = datetime.strptime(final_start, "%H:%M")
                end_dt = st_dt + timedelta(hours=9)
                b1_s = st_dt + timedelta(hours=1.5)
                b1_e = b1_s + timedelta(minutes=15)
                l_s = st_dt + timedelta(hours=3.5)
                l_e = l_s + timedelta(hours=1)
                b2_s = st_dt + timedelta(hours=7.5)
                b2_e = b2_s + timedelta(minutes=15)
                
                start_str = f"{base_date_str} {st_dt.strftime('%I:%M %p')}"
                end_str = f"{base_date_str} {end_dt.strftime('%I:%M %p')}"
                shift_assign_str = f"{start_str} - {end_str} {final_skill}"
                events_str = f"Break {base_date_str} {b1_s.strftime('%I:%M %p')} - {base_date_str} {b1_e.strftime('%I:%M %p')} ; Lunch {base_date_str} {l_s.strftime('%I:%M %p')} - {base_date_str} {l_e.strftime('%I:%M %p')} ; Break {base_date_str} {b2_s.strftime('%I:%M %p')} - {base_date_str} {b2_e.strftime('%I:%M %p')}"
                
                new_rows.append({
                    "Date": base_date_str,
                    "Scheduling Period": target_mkt,
                    "Shift Assignment": shift_assign_str,
                    "Shift Events": events_str,
                    emp_col: agent
                })
                
        if new_rows:
            df_sch_sim = pd.concat([df_sch_sim, pd.DataFrame(new_rows)], ignore_index=True)
            
        # 3) Calculate Simulated SLA
        sim_slas = []
        sim_vols = []
        for d_str in tb_dates:
            df_merged = self.core_math_engine(df_forecast, df_sch_sim, target_markets, market_hours, d_str, d_str)
            if not df_merged.empty:
                sim_slas.append(np.average(df_merged['SLA'], weights=df_merged['Volume']) if df_merged['Volume'].sum() > 0 else df_merged['SLA'].mean())
                sim_vols.append(df_merged['Volume'].sum())
            else:
                sim_slas.append(0.0)
                sim_vols.append(0)
                
        if sum(sim_vols) > 0:
            sim_overall_sla = np.average(sim_slas, weights=sim_vols)
        else:
            sim_overall_sla = np.mean(sim_slas) if sim_slas else 0
            
        # Update UI Table
        for widget in self.sc_daily_frame.winfo_children():
            widget.destroy()
            
        headers_daily = ["Date", "SLA Before (Base)", "SLA After (Simulated)"]
        for col, text in enumerate(headers_daily):
            ctk.CTkLabel(self.sc_daily_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)
            
        for i, d_str in enumerate(tb_dates):
            ctk.CTkLabel(self.sc_daily_frame, text=d_str).grid(row=i+1, column=0, padx=10, pady=5)
            ctk.CTkLabel(self.sc_daily_frame, text=f"{init_slas[i] * 100:.2f}%").grid(row=i+1, column=1, padx=10, pady=5)
            
            post_sla = sim_slas[i]
            post_color = "green" if post_sla >= 0.8 else "red"
            ctk.CTkLabel(self.sc_daily_frame, text=f"{post_sla * 100:.2f}%", text_color=post_color).grid(row=i+1, column=2, padx=10, pady=5)
            
        row_idx = len(tb_dates) + 1
        ctk.CTkLabel(self.sc_daily_frame, text="Total Period", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=0, padx=10, pady=5)
        ctk.CTkLabel(self.sc_daily_frame, text=f"{init_overall_sla * 100:.2f}%", font=ctk.CTkFont(weight="bold")).grid(row=row_idx, column=1, padx=10, pady=5)
        ctk.CTkLabel(self.sc_daily_frame, text=f"{sim_overall_sla * 100:.2f}%", font=ctk.CTkFont(weight="bold"), text_color="green" if sim_overall_sla >= 0.8 else "red").grid(row=row_idx, column=2, padx=10, pady=5)
        
        if progress_callback: progress_callback("Simulation completed.")

    def run_to_macro_logic(self, params, progress_callback=None):
        if progress_callback: progress_callback("Running Macro Capacity Planner...")
        target_mkt = params.get("opt_to_market")
        start_date = params.get("opt_to_start")
        end_date = params.get("opt_to_end")
        fct = params.get("fct_path")
        
        if params.get('df_sch_raw') is None or params.get('df_sch_raw', pd.DataFrame()).empty:
            if progress_callback: progress_callback("Error: Schedule not loaded")
            return
            
        market_hours = {}
        for mkt, vars in params.get('market_vars').items():
            market_hours[mkt] = {
                "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                "weekend": (vars["we_o"].get(), vars["we_c"].get())
            }
            
        df_forecast = self.parse_fct(fct)
        df_sch_current = params.get('df_sch_raw').copy()
        target_markets = [target_mkt]
        
        tb_dates = []
        d1 = datetime.strptime(start_date, "%Y-%m-%d")
        d2 = datetime.strptime(end_date, "%Y-%m-%d")
        curr = d1
        while curr <= d2:
            tb_dates.append(curr.strftime("%Y-%m-%d"))
            curr += timedelta(days=1)
            
        results = []
        
        for d_str in tb_dates:
            dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
            base_date_str = dt_obj.strftime("%m/%d/%Y")
            df_merged = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, d_str, d_str)
            if df_merged.empty: continue
            
            # Map of internal 15min variances:
            variance_map = {}
            for _, row in df_merged.iterrows():
                variance_map[row['Interval'].strftime("%H:%M")] = row['Head_Variance']
                
            init_sla = np.average(df_merged['SLA'], weights=df_merged['Volume']) if df_merged['Volume'].sum() > 0 else df_merged['SLA'].mean()
            
            # Parse agents scheduled for this day
            df_day = df_sch_current[df_sch_current['Date'] == base_date_str]
            df_mkt = df_day[df_day['Scheduling Period'].str.contains(target_mkt, na=False, case=False)]
            
            shift_profiles = set()
            for _, row in df_mkt.iterrows():
                shift_ass = str(row.get('Shift Assignment', ''))
                if "Off" in shift_ass or "Time" in shift_ass: continue
                m = re.search(r'(\d{2}:\d{2}\s*[AP]M)\s*-', shift_ass)
                if not m: continue
                try:
                    st_str = datetime.strptime(m.group(1), "%I:%M %p").strftime("%H:%M")
                except: continue
                
                skill = "Phone & Chat"
                if "Phone" in shift_ass and "Chat" not in shift_ass: skill = "Phone"
                elif "Chat" in shift_ass and "Phone" not in shift_ass: skill = "Chat"
                
                shift_profiles.add((st_str, skill))
                
            for st_str, skill in shift_profiles:
                matching_agents = df_mkt[df_mkt['Shift Assignment'].astype(str).str.contains(st_str) & df_mkt['Shift Assignment'].astype(str).str.contains(skill.replace("&", ".*"))]
                max_agents = len(matching_agents)
                if max_agents == 0: continue
                
                allowable = 0
                after_sla = init_sla
                
                for attempt in range(1, max_agents + 1):
                    test_sch = df_sch_current.copy()
                    agents_to_remove = matching_agents.head(attempt)[self.emp_col].tolist()
                    test_sch = test_sch[~((test_sch['Date'] == base_date_str) & (test_sch[self.emp_col].isin(agents_to_remove)))]
                    
                    res_merged = self.core_math_engine(df_forecast, test_sch, target_markets, market_hours, d_str, d_str)
                    if not res_merged.empty:
                        sim_sla = np.average(res_merged['SLA'], weights=res_merged['Volume']) if res_merged['Volume'].sum() > 0 else res_merged['SLA'].mean()
                        if sim_sla >= 0.8:
                            allowable = attempt
                            after_sla = sim_sla
                        else:
                            break
                    else:
                        break
                        
                if allowable > 0:
                    results.append({
                        "Date": d_str,
                        "Shift Start Time": st_str,
                        "Skill": skill,
                        "Allowable Time Off (FTEs)": allowable,
                        "SLA Before": init_sla,
                        "SLA After": after_sla
                    })
                    
        for widget in self.to_output_frame.winfo_children():
            widget.destroy()
            
        if not results:
            ctk.CTkLabel(self.to_output_frame, text="No allowable time off (0 FTE) found for the selected dates.", text_color="gray").pack(pady=20)
        else:
            headers = ["Date", "Shift Start Time", "Skill", "Allowable Time Off (FTEs)", "SLA Before", "SLA After (if taken)"]
            for col, text in enumerate(headers):
                ctk.CTkLabel(self.to_output_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=5, pady=5)
                
            for i, r in enumerate(results):
                ctk.CTkLabel(self.to_output_frame, text=r["Date"]).grid(row=i+1, column=0, padx=5, pady=5)
                ctk.CTkLabel(self.to_output_frame, text=r["Shift Start Time"]).grid(row=i+1, column=1, padx=5, pady=5)
                ctk.CTkLabel(self.to_output_frame, text=r["Skill"]).grid(row=i+1, column=2, padx=5, pady=5)
                ctk.CTkLabel(self.to_output_frame, text=str(r["Allowable Time Off (FTEs)"])).grid(row=i+1, column=3, padx=5, pady=5)
                ctk.CTkLabel(self.to_output_frame, text=f"{r['SLA Before'] * 100:.2f}%").grid(row=i+1, column=4, padx=5, pady=5)
                ctk.CTkLabel(self.to_output_frame, text=f"{r['SLA After'] * 100:.2f}%", text_color="orange").grid(row=i+1, column=5, padx=5, pady=5)
                
        if progress_callback: progress_callback("Macro Capacity Planner completed.")

    def run_to_micro_logic(self, params, progress_callback=None):
        if progress_callback: progress_callback("Running Agent Request Simulator...")
        target_mkt = params.get("opt_to_market")
        start_date = params.get("opt_to_start")
        end_date = params.get("opt_to_end")
        fct = params.get("fct_path")
        agent = params.get("opt_to_agent")
        
        if params.get('df_sch_raw') is None or params.get('df_sch_raw', pd.DataFrame()).empty:
            if progress_callback: progress_callback("Error: Schedule not loaded")
            return
            
        if agent == "None":
            if progress_callback: progress_callback("Error: No agent selected")
            return
            
        market_hours = {}
        for mkt, vars in params.get('market_vars').items():
            market_hours[mkt] = {
                "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                "weekend": (vars["we_o"].get(), vars["we_c"].get())
            }
            
        df_forecast = self.parse_fct(fct)
        df_sch_current = params.get('df_sch_raw').copy()
        target_markets = [target_mkt]
        
        tb_dates = []
        d1 = datetime.strptime(start_date, "%Y-%m-%d")
        d2 = datetime.strptime(end_date, "%Y-%m-%d")
        curr = d1
        while curr <= d2:
            tb_dates.append(curr.strftime("%Y-%m-%d"))
            curr += timedelta(days=1)
            
        sim_results = []
        emp_col = self.emp_col
        
        df_sch_sim = df_sch_current.copy()
        
        for d_str in tb_dates:
            dt_obj = datetime.strptime(d_str, "%Y-%m-%d")
            base_date_str = dt_obj.strftime("%m/%d/%Y")
            
            to_type = self.micro_grid_vars[d_str].get() if d_str in getattr(self, 'micro_grid_vars', {}) else "Working (No Time Off)"
            if to_type == "Working (No Time Off)": continue
            
            agent_day = df_sch_sim[(df_sch_sim['Date'] == base_date_str) & (df_sch_sim[emp_col] == agent)]
            if agent_day.empty: continue
            
            shift_ass = str(agent_day.iloc[0].get('Shift Assignment', ''))
            if "Off" in shift_ass or "Time" in shift_ass: continue
            
            times = re.findall(r'\d{2}/\d{2}/\d{4} \d{1,2}:\d{2} [AP]M', shift_ass)
            if len(times) != 2: continue
            
            try:
                st_dt = datetime.strptime(times[0], '%m/%d/%Y %I:%M %p')
                end_dt = datetime.strptime(times[1], '%m/%d/%Y %I:%M %p')
            except: continue
            
            skill_lower = shift_ass.lower()
            skill = "Phone & Chat"
            if "phone" in skill_lower and "chat" not in skill_lower: skill = "Phone"
            elif "chat" in skill_lower and "phone" not in skill_lower: skill = "Chat"
            elif "email" in skill_lower: skill = "Email"
            
            if to_type == "Full Day":
                df_sch_sim = df_sch_sim[~((df_sch_sim['Date'] == base_date_str) & (df_sch_sim[emp_col] == agent))]
            elif to_type == "1st Half":
                new_st = st_dt + timedelta(hours=5)
                b2_s = st_dt + timedelta(hours=7.5)
                b2_e = b2_s + timedelta(minutes=15)
                
                start_str = f"{base_date_str} {new_st.strftime('%I:%M %p')}"
                end_str = f"{base_date_str} {end_dt.strftime('%I:%M %p')}"
                new_shift = f"{start_str} - {end_str} {skill}"
                new_events = f"Break {base_date_str} {b2_s.strftime('%I:%M %p')} - {base_date_str} {b2_e.strftime('%I:%M %p')}"
                
                idx = df_sch_sim.index[(df_sch_sim['Date'] == base_date_str) & (df_sch_sim[emp_col] == agent)][0]
                df_sch_sim.at[idx, 'Shift Assignment'] = new_shift
                df_sch_sim.at[idx, 'Shift Events'] = new_events
            elif to_type == "2nd Half":
                new_end = st_dt + timedelta(hours=4)
                b1_s = st_dt + timedelta(hours=1.5)
                b1_e = b1_s + timedelta(minutes=15)
                
                start_str = f"{base_date_str} {st_dt.strftime('%I:%M %p')}"
                end_str = f"{base_date_str} {new_end.strftime('%I:%M %p')}"
                new_shift = f"{start_str} - {end_str} {skill}"
                new_events = f"Break {base_date_str} {b1_s.strftime('%I:%M %p')} - {base_date_str} {b1_e.strftime('%I:%M %p')}"
                
                idx = df_sch_sim.index[(df_sch_sim['Date'] == base_date_str) & (df_sch_sim[emp_col] == agent)][0]
                df_sch_sim.at[idx, 'Shift Assignment'] = new_shift
                df_sch_sim.at[idx, 'Shift Events'] = new_events

        for widget in self.to_output_frame.winfo_children():
            widget.destroy()
            
        headers = ["Date", "Original SLA", "Simulated SLA"]
        for col, text in enumerate(headers):
            ctk.CTkLabel(self.to_output_frame, text=text, font=ctk.CTkFont(weight="bold")).grid(row=0, column=col, padx=10, pady=5)
            
        for i, d_str in enumerate(tb_dates):
            df_base = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, d_str, d_str)
            df_sim = self.core_math_engine(df_forecast, df_sch_sim, target_markets, market_hours, d_str, d_str)
            
            base_sla = 0.0
            if not df_base.empty:
                base_sla = np.average(df_base['SLA'], weights=df_base['Volume']) if df_base['Volume'].sum() > 0 else df_base['SLA'].mean()
                
            sim_sla = 0.0
            if not df_sim.empty:
                sim_sla = np.average(df_sim['SLA'], weights=df_sim['Volume']) if df_sim['Volume'].sum() > 0 else df_sim['SLA'].mean()
                
            ctk.CTkLabel(self.to_output_frame, text=d_str).grid(row=i+1, column=0, padx=10, pady=5)
            ctk.CTkLabel(self.to_output_frame, text=f"{base_sla * 100:.2f}%").grid(row=i+1, column=1, padx=10, pady=5)
            
            color = "green" if sim_sla >= 0.8 else "red"
            ctk.CTkLabel(self.to_output_frame, text=f"{sim_sla * 100:.2f}%", text_color=color).grid(row=i+1, column=2, padx=10, pady=5)

        if progress_callback: progress_callback("Agent Request Simulator completed.")

    def run_opt_thread_logic(self, params, progress_callback=None, mode="deep"):
        if progress_callback: progress_callback(f"Running Automated Shift Optimization ({mode.title()} Mode)...")
        pass
        pass
        try:
            target_mkt = params.get("opt_opt_market")
            start_date = params.get("opt_opt_start")
            end_date = params.get("opt_opt_end")
            fct = params.get("fct_path")
            
            if params.get('df_sch_raw') is None or params.get('df_sch_raw', pd.DataFrame()).empty:
                if progress_callback: progress_callback("Error: Schedule not loaded")
                pass
                pass
                return
                
            market_hours = {}
            for mkt, vars in params.get('market_vars').items():
                market_hours[mkt] = {
                    "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                    "weekend": (vars["we_o"].get(), vars["we_c"].get())
                }
                
            df_forecast = self.parse_fct(fct)
            df_sch_current = params.get('df_sch_raw').copy()
            target_markets = [target_mkt]
            
            tb_dates = []
            try:
                d1 = datetime.strptime(start_date, "%Y-%m-%d")
                d2 = datetime.strptime(end_date, "%Y-%m-%d")
            except:
                if progress_callback: progress_callback("Error: Invalid date range")
                pass
                pass
                return
                
            curr = d1
            while curr <= d2:
                tb_dates.append(curr.strftime("%Y-%m-%d"))
                curr += timedelta(days=1)
                
            m_pattern = "|".join(target_markets) if target_markets else "XYZ_NO_MATCH"
            
            # Step 1: Base SLA on raw unmodified data
            if progress_callback: progress_callback("Calculating pure baseline...")
            res_base_df = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, tb_dates[0], tb_dates[-1])
            if res_base_df.empty:
                if progress_callback: progress_callback("No baseline data.")
                pass
                pass
                return
                
            def get_overall_sla(res_df):
                if res_df.empty or res_df['Volume'].sum() == 0: return 0.0
                return np.average(res_df['SLA'], weights=res_df['Volume'])
                
            best_sla = get_overall_sla(res_base_df)
            best_res_df = res_base_df
            
            # Extract target market's agents to find profiles
            df_sch_mod = df_sch_current[df_sch_current['Scheduling Period'].str.contains(m_pattern, na=False, case=False)]
            agents = list(df_sch_mod[self.emp_col].dropna().unique())
            
            day_names = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
            date_objs = [datetime.strptime(d, "%Y-%m-%d") for d in tb_dates]
            day_of_week_idx = [d.weekday() for d in date_objs]
            mapped_dates = [d.strftime("%m/%d/%Y") for d in date_objs]
            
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
                
            day_valid_starts = []
            for d in day_of_week_idx:
                if d < 5:
                    day_valid_starts.append(get_valid_starts(market_hours[target_mkt]["weekday"][0], market_hours[target_mkt]["weekday"][1]))
                else:
                    day_valid_starts.append(get_valid_starts(market_hours[target_mkt]["weekend"][0], market_hours[target_mkt]["weekend"][1]))
            
            profiles = {}
            profile_agents = {}
            for agent in agents:
                off_days = []
                starts = []
                skills = []
                
                for idx, base_date_str in enumerate(mapped_dates):
                    a_day = df_sch_current[(df_sch_current['Date'] == base_date_str) & (df_sch_current[self.emp_col] == agent)]
                    if a_day.empty:
                        off_days.append(idx)
                        continue
                    shift_ass = str(a_day.iloc[0].get('Shift Assignment', ''))
                    if "Off" in shift_ass or "Time" in shift_ass:
                        off_days.append(idx)
                        continue
                        
                    times = re.findall(r'\d{2}/\d{2}/\d{4} \d{1,2}:\d{2} [AP]M', shift_ass)
                    if len(times) >= 1:
                        try:
                            st_dt = datetime.strptime(times[0], '%m/%d/%Y %I:%M %p')
                            skill = "Phone & Chat"
                            skill_lower = shift_ass.lower()
                            if "phone" in skill_lower and "chat" not in skill_lower: skill = "Phone"
                            elif "chat" in skill_lower and "phone" not in skill_lower: skill = "Chat"
                            elif "email" in skill_lower: skill = "Email"
                            
                            starts.append(st_dt.strftime("%H:%M"))
                            skills.append(skill)
                        except:
                            off_days.append(idx)
                    else:
                        off_days.append(idx)
                        
                if not starts: continue
                
                from collections import Counter
                maj_start = Counter(starts).most_common(1)[0][0]
                maj_skill = Counter(skills).most_common(1)[0][0]
                
                profile_key = (tuple(sorted(off_days)), maj_start, maj_skill)
                if profile_key not in profiles:
                    profiles[profile_key] = 0
                    profile_agents[profile_key] = []
                profiles[profile_key] += 1
                profile_agents[profile_key].append(agent)

            valid_target_profiles = []
            possible_off_pairs = [(0, 1), (1, 2), (2, 3), (3, 4), (4, 5), (5, 6), (0, 6)]
            all_skills = set(k[2] for k in profiles.keys())
            
            for off_pair in possible_off_pairs:
                working_days = [i for i in range(7) if i not in off_pair]
                val_starts = None
                for wd in working_days:
                    if val_starts is None: val_starts = set(day_valid_starts[wd])
                    else: val_starts = val_starts.intersection(set(day_valid_starts[wd]))
                for st in sorted(list(val_starts)):
                    for sk in all_skills:
                        valid_target_profiles.append((tuple(off_pair), st, sk))
                        
            def get_profile_active_ints(prof_key):
                off_days, start, skill = prof_key
                st_dt = datetime.strptime(start, "%H:%M")
                b1_s = st_dt + timedelta(hours=1.5)
                b1_e = b1_s + timedelta(minutes=15)
                l_s = st_dt + timedelta(hours=3.5)
                l_e = l_s + timedelta(hours=1)
                b2_s = st_dt + timedelta(hours=7.5)
                b2_e = b2_s + timedelta(minutes=15)
                
                ints = []
                curr = st_dt
                end_dt = st_dt + timedelta(hours=9)
                while curr < end_dt:
                    if not ((b1_s <= curr < b1_e) or (l_s <= curr < l_e) or (b2_s <= curr < b2_e)):
                        ints.append(curr.strftime("%H:%M"))
                    curr += timedelta(minutes=15)
                    
                active = []
                for i in range(7):
                    if i not in off_days:
                        for t in ints:
                            active.append((i, t))
                return active
                
            profile_active_cache = {}
            
            def build_shifted_df(df_base, agent_to_remove, t_prof):
                # Drops all rows for agent_to_remove from df_base and appends the new t_prof
                df_new = df_base[df_base[self.emp_col] != agent_to_remove].copy()
                off_days, start, skill = t_prof
                
                new_rows = []
                for idx, base_date_str in enumerate(mapped_dates):
                    if idx in off_days:
                        new_rows.append({
                            self.emp_col: agent_to_remove,
                            'Date': base_date_str,
                            'Scheduling Period': target_mkt,
                            'Shift Assignment': 'Off',
                            'Shift Events': ''
                        })
                    else:
                        st_dt = datetime.strptime(start, "%H:%M")
                        end_dt = st_dt + timedelta(hours=9)
                        b1_s = st_dt + timedelta(hours=1.5)
                        b1_e = b1_s + timedelta(minutes=15)
                        l_s = st_dt + timedelta(hours=3.5)
                        l_e = l_s + timedelta(hours=1)
                        b2_s = st_dt + timedelta(hours=7.5)
                        b2_e = b2_s + timedelta(minutes=15)
                        
                        start_str = f"{base_date_str} {st_dt.strftime('%I:%M %p')}"
                        end_str = f"{base_date_str} {end_dt.strftime('%I:%M %p')}"
                        shift_ass = f"{start_str} - {end_str} {skill}"
                        
                        # Fix: use ; delimiter for standard breaks
                        evts = []
                        evts.append(f"Break {base_date_str} {b1_s.strftime('%I:%M %p')} - {base_date_str} {b1_e.strftime('%I:%M %p')}")
                        evts.append(f"Lunch {base_date_str} {l_s.strftime('%I:%M %p')} - {base_date_str} {l_e.strftime('%I:%M %p')}")
                        evts.append(f"Break {base_date_str} {b2_s.strftime('%I:%M %p')} - {base_date_str} {b2_e.strftime('%I:%M %p')}")
                        
                        new_rows.append({
                            self.emp_col: agent_to_remove,
                            'Date': base_date_str,
                            'Scheduling Period': target_mkt,
                            'Shift Assignment': shift_ass,
                            'Shift Events': "; ".join(evts)
                        })
                df_append = pd.DataFrame(new_rows)
                for col in df_new.columns:
                    if col not in df_append.columns:
                        df_append[col] = ""
                # Match column order
                df_append = df_append[df_new.columns.intersection(df_append.columns)]
                df_new = pd.concat([df_new, df_append], ignore_index=True)
                return df_new
                
            current_df = df_sch_current.copy()
            current_profiles = profiles.copy()
            current_profile_agents = {k: list(v) for k, v in profile_agents.items()}
            
            MAX_MOVES = 30
            moves_made = 0
            moves_log = {}
            
            for iteration in range(MAX_MOVES):
                if progress_callback: progress_callback(f"Optimization Iteration {iteration+1} (Current SLA: {best_sla*100:.2f}%)")
                
                daily_vars = []
                for _, row in best_res_df.iterrows():
                    d_str = row['Interval'].strftime("%Y-%m-%d")
                    d_idx = tb_dates.index(d_str) if d_str in tb_dates else -1
                    if d_idx != -1:
                        daily_vars.append({
                            "date_idx": d_idx,
                            "time": row['Interval'].strftime("%H:%M"),
                            "var": row['Head_Variance']
                        })
                        
                var_map = {(d["date_idx"], d["time"]): d["var"] for d in daily_vars}
                sorted_vars = sorted(daily_vars, key=lambda x: x["var"])
                surpluses = [x for x in sorted_vars if x["var"] > 0][-30:]
                
                surplus_profiles = []
                for p_key, count in current_profiles.items():
                    if count <= 0: continue
                    if p_key not in profile_active_cache: profile_active_cache[p_key] = get_profile_active_ints(p_key)
                    p_active = profile_active_cache[p_key]
                    for surp in surpluses:
                        if (surp["date_idx"], surp["time"]) in p_active:
                            surplus_profiles.append(p_key)
                            break
                            
                candidates = []
                for s_prof in surplus_profiles:
                    for t_prof in valid_target_profiles:
                        if t_prof[2] != s_prof[2]: continue
                        if t_prof == s_prof: continue
                        if t_prof not in profile_active_cache: profile_active_cache[t_prof] = get_profile_active_ints(t_prof)
                        
                        s_active = profile_active_cache[s_prof]
                        t_active = profile_active_cache[t_prof]
                        
                        score = 0
                        all_ints = set(s_active + t_active)
                        for dt in all_ints:
                            v = var_map.get(dt, 0)
                            new_v = v
                            if dt in s_active: new_v -= 1
                            if dt in t_active: new_v += 1
                            score += abs(v) - abs(new_v)
                        if score > 0:
                            candidates.append((score, s_prof, t_prof))
                            
                candidates.sort(key=lambda x: x[0], reverse=True)
                
                if mode == "fast":
                    if candidates:
                        _, s_prof, t_prof = candidates[0]
                        agent_to_move = current_profile_agents[s_prof].pop()
                        current_profiles[s_prof] -= 1
                        
                        if t_prof not in current_profiles: 
                            current_profiles[t_prof] = 0
                            current_profile_agents[t_prof] = []
                        current_profiles[t_prof] += 1
                        current_profile_agents[t_prof].append(agent_to_move)
                        
                        df_test = build_shifted_df(current_df, agent_to_move, t_prof)
                        res_test = self.core_math_engine(df_forecast, df_test, target_markets, market_hours, tb_dates[0], tb_dates[-1])
                        best_sla = get_overall_sla(res_test)
                        best_res_df = res_test
                        current_df = df_test
                        
                        moves_log[(s_prof, t_prof)] = moves_log.get((s_prof, t_prof), 0) + 1
                        moves_made += 1
                    else:
                        break
                else: 
                    found_improvement = False
                    best_move_sla = best_sla
                    best_s_prof, best_t_prof = None, None
                    best_agent = None
                    best_df_test = None
                    
                    for _, s_prof, t_prof in candidates[:50]:
                        if not current_profile_agents[s_prof]: continue
                        agent_to_move = current_profile_agents[s_prof][-1] # Peek
                        
                        df_test = build_shifted_df(current_df, agent_to_move, t_prof)
                        res_test = self.core_math_engine(df_forecast, df_test, target_markets, market_hours, tb_dates[0], tb_dates[-1])
                        test_sla = get_overall_sla(res_test)
                        
                        if test_sla > best_move_sla + 0.0001:
                            best_move_sla = test_sla
                            best_res_df = res_test
                            found_improvement = True
                            best_s_prof = s_prof
                            best_t_prof = t_prof
                            best_agent = agent_to_move
                            best_df_test = df_test
                            break
                            
                    if found_improvement:
                        current_profile_agents[best_s_prof].remove(best_agent)
                        current_profiles[best_s_prof] -= 1
                        if best_t_prof not in current_profiles: 
                            current_profiles[best_t_prof] = 0
                            current_profile_agents[best_t_prof] = []
                        current_profiles[best_t_prof] += 1
                        current_profile_agents[best_t_prof].append(best_agent)
                        
                        current_df = best_df_test
                        best_sla = best_move_sla
                        moves_log[(best_s_prof, best_t_prof)] = moves_log.get((best_s_prof, best_t_prof), 0) + 1
                        moves_made += 1
                    else:
                        break
                        
            if progress_callback: progress_callback(f"Optimization Complete! Made {moves_made} optimal moves.")
            return (moves_log, res_base_df, best_res_df, tb_dates)
            
        except Exception as e:
            if progress_callback: progress_callback(f"Error: {e}")
            import traceback
            traceback.print_exc()
        finally:
            pass
            if hasattr(self, 'btn_opt_run_deep'): self.btn_opt_run_deep.configure(state="normal")
    def run_ot_thread_logic(self, params, progress_callback=None):
        if progress_callback: progress_callback("Generating OT Plan...")
        pass
        try:
            target_mkt = params.get("ot_market")
            start_date = params.get("ot_start")
            end_date = params.get("ot_end")
            
            d1 = datetime.strptime(start_date, "%Y-%m-%d")
            d2 = datetime.strptime(end_date, "%Y-%m-%d")
            if d1 > d2:
                if progress_callback: progress_callback("Error: Start > End Date")
                pass
                return

            fct = params.get("fct_path")
            
            if params.get('df_sch_raw') is None or params.get('df_sch_raw', pd.DataFrame()).empty:
                if progress_callback: progress_callback("Error: Schedule not loaded")
                pass
                return

            market_hours = {}
            for mkt, vars in params.get('market_vars').items():
                market_hours[mkt] = {
                    "weekday": (vars["wd_o"].get(), vars["wd_c"].get()),
                    "weekend": (vars["we_o"].get(), vars["we_c"].get())
                }
                
            df_forecast = self.parse_fct(fct)
            df_sch_current = params.get('df_sch_raw').copy()
            target_markets = [target_mkt]
            
            tb_dates = []
            curr = d1
            while curr <= d2:
                tb_dates.append(curr.strftime("%Y-%m-%d"))
                curr += timedelta(days=1)
                
            if progress_callback: progress_callback("Calculating baseline SLA...")
            res_base_df = self.core_math_engine(df_forecast, df_sch_current, target_markets, market_hours, tb_dates[0], tb_dates[-1])
            if res_base_df.empty:
                if progress_callback: progress_callback("No baseline data.")
                pass
                return
                
            # Filter failing days
            failing_days = []
            baseline_slas = {}
            for d_str in tb_dates:
                day_df = res_base_df[res_base_df['Interval'].dt.strftime('%Y-%m-%d') == d_str]
                if not day_df.empty and day_df['Volume'].sum() > 0:
                    d_sla = np.average(day_df['SLA'], weights=day_df['Volume'])
                else:
                    d_sla = 0.0
                baseline_slas[d_str] = d_sla
                if d_sla < 0.8:
                    failing_days.append(d_str)

            if not failing_days:
                if progress_callback: progress_callback("No failing days detected. Target SLA met!")
                return ({}, baseline_slas, baseline_slas, failing_days, tb_dates)
                pass
                return
            
            m_pattern = "|".join(target_markets) if target_markets else "XYZ_NO_MATCH"
            df_sch_mod = df_sch_current[df_sch_current['Scheduling Period'].str.contains(m_pattern, na=False, case=False)].copy()
            
            def get_valid_starts(open_str, close_str):
                if open_str == "Closed" or close_str == "Closed": return []
                o_h, o_m = map(int, open_str.split(':'))
                c_h, c_m = map(int, close_str.split(':'))
                return (o_h*60 + o_m, c_h*60 + c_m)

            recommended_ot = {} 
            optimized_slas = baseline_slas.copy()
            current_df = df_sch_current.copy()
            
            for failing_date in failing_days:
                if progress_callback: progress_callback(f"Optimizing {failing_date}...")
                d_obj = datetime.strptime(failing_date, "%Y-%m-%d")
                mapped_date = d_obj.strftime("%m/%d/%Y")
                is_weekend = d_obj.weekday() >= 5
                mkt_h = market_hours[target_mkt]
                open_str, close_str = mkt_h['weekend'] if is_weekend else mkt_h['weekday']
                
                if open_str == "Closed" or close_str == "Closed": continue
                o_mins, c_mins = get_valid_starts(open_str, close_str)
                
                day_agents_df = df_sch_mod[(df_sch_mod['Date'] == mapped_date) & 
                                           (~df_sch_mod['Shift Assignment'].str.contains('Off', na=False, case=False)) &
                                           (~df_sch_mod['Shift Assignment'].str.contains('Time', na=False, case=False))]
                
                candidates = []
                for idx, row in day_agents_df.iterrows():
                    emp_id = row[self.emp_col]
                    shift_ass = str(row['Shift Assignment'])
                    times = re.findall(r'(\d{2}/\d{2}/\d{4} \d{1,2}:\d{2} [AP]M)', shift_ass)
                    if len(times) >= 2:
                        try:
                            st_dt = datetime.strptime(times[0], '%m/%d/%Y %I:%M %p')
                            en_dt = datetime.strptime(times[1], '%m/%d/%Y %I:%M %p')
                            skill = "Phone & Chat"
                            st_mins = st_dt.hour*60 + st_dt.minute
                            en_mins = en_dt.hour*60 + en_dt.minute
                            if st_mins >= o_mins and en_mins <= c_mins:
                                candidates.append({
                                    "emp": emp_id,
                                    "st": st_dt,
                                    "en": en_dt,
                                    "st_mins": st_mins,
                                    "en_mins": en_mins,
                                    "ot_pre": 0,
                                    "ot_post": 0,
                                    "skill": skill,
                                    "shift_ass": shift_ass
                                })
                        except:
                            pass
                            
                for step in range(100): # max 100 extensions per day
                    day_res = self.core_math_engine(df_forecast, current_df, target_markets, market_hours, failing_date, failing_date)
                    if day_res.empty: break
                    current_sla = np.average(day_res['SLA'], weights=day_res['Volume']) if day_res['Volume'].sum() > 0 else 0.0
                    
                    if current_sla >= 0.80:
                        optimized_slas[failing_date] = current_sla
                        break
                        
                    vars_col = day_res['Head_Variance']
                    max_deficit_idx = vars_col.idxmax()
                    val = vars_col.at[max_deficit_idx]
                    if val <= 0:
                        optimized_slas[failing_date] = current_sla
                        break
                        
                    int_time = day_res.at[max_deficit_idx, 'Interval']
                    int_mins = int_time.hour*60 + int_time.minute
                    
                    best_move = None
                    for cand in candidates:
                        # PRE-SHIFT OT
                        if cand['st_mins'] > o_mins:
                            increment = 60 if cand['ot_pre'] == 0 else 30
                            test_st_mins = cand['st_mins'] - increment
                            if test_st_mins >= o_mins and test_st_mins <= int_mins:
                                best_move = ("PRE", cand, test_st_mins, increment)
                                break
                        # POST-SHIFT OT
                        if cand['en_mins'] < c_mins:
                            increment = 60 if cand['ot_post'] == 0 else 30
                            test_en_mins = cand['en_mins'] + increment
                            if test_en_mins <= c_mins and test_en_mins > int_mins:
                                best_move = ("POST", cand, test_en_mins, increment)
                                break
                                
                    if best_move:
                        move_type, cand, new_val, added_mins = best_move
                        added_hours = added_mins / 60.0
                        
                        if move_type == "PRE":
                            ot_start_mins = new_val
                            ot_end_mins = cand['st_mins']
                            cand['ot_pre'] += added_mins
                            cand['st_mins'] = new_val
                            cand['st'] = cand['st'].replace(hour=new_val//60, minute=new_val%60)
                        else:
                            ot_start_mins = cand['en_mins']
                            ot_end_mins = new_val
                            cand['ot_post'] += added_mins
                            cand['en_mins'] = new_val
                            cand['en'] = cand['en'].replace(hour=new_val//60, minute=new_val%60)
                            
                        block_s = (ot_start_mins // 60) * 60
                        
                        while block_s < ot_end_mins:
                            block_e = block_s + 60
                            overlap_start = max(block_s, ot_start_mins)
                            overlap_end = min(block_e, ot_end_mins)
                            overlap_hours = (overlap_end - overlap_start) / 60.0
                            
                            blk_s_str = f"{block_s//60:02d}:{block_s%60:02d}"
                            blk_e_str = f"{block_e//60:02d}:{block_e%60:02d}"
                            block_str = f"{blk_s_str} - {blk_e_str}"
                            
                            key = (failing_date, block_str, cand['skill'])
                            if key not in recommended_ot:
                                recommended_ot[key] = 0.0
                            recommended_ot[key] += overlap_hours
                            block_s += 60

                        s_str = f"{mapped_date} {cand['st'].strftime('%I:%M %p')}"
                        e_str = f"{mapped_date} {cand['en'].strftime('%I:%M %p')}"
                        new_ass = f"{s_str} - {e_str} {cand['skill']}"
                        
                        idx_to_replace = current_df[(current_df['Date'] == mapped_date) & (current_df[self.emp_col] == cand['emp'])].index
                        current_df.loc[idx_to_replace, 'Shift Assignment'] = new_ass
                    else:
                        # try candidates that don't cover int_mins but still add OT, strictly optional, but might help
                        # actually if no one can cover it, we can't solve this int. breaking the day loop.
                        break
                
                # final SLA record
                day_res = self.core_math_engine(df_forecast, current_df, target_markets, market_hours, failing_date, failing_date)
                if not day_res.empty:
                    current_sla = np.average(day_res['SLA'], weights=day_res['Volume']) if day_res['Volume'].sum() > 0 else 0.0
                    optimized_slas[failing_date] = current_sla

            if progress_callback: progress_callback(f"Optimization Complete!")
            return (recommended_ot, baseline_slas, optimized_slas, failing_days, tb_dates)

        except Exception as e:
            if progress_callback: progress_callback(f"Error: {e}")
            import traceback
            traceback.print_exc()
        finally:
            pass
            

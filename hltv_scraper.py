#!/usr/bin/env python3
"""
HLTV Scraper & PrizePicks Integration

A comprehensive tool for scraping CS2 player statistics from HLTV.org 
and performing Monte Carlo analysis for betting predictions on PrizePicks.

Author: HLTV Scraper Team
License: MIT
Version: 2.0.0
"""

import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
import threading
import time
import re
import os
import sys
import pandas as pd
import numpy as np
import openpyxl
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import *
from datetime import datetime, timedelta
import warnings
import undetected_chromedriver as uc
import queue
import random
import statistics
from dataclasses import dataclass

warnings.filterwarnings('ignore')

# --- This is a SILENT updater for backend functions ---
class SilentStatusUpdater:
    def log(self, message): pass
    def update(self, status_text, progress_value=None): pass
    def display_stats(self, player_name, stats_data): pass

# ==============================================================================
#  PART 1: MONTE CARLO ANALYSIS LOGIC
# ==============================================================================

SIMULATIONS = 10000
VARIANCE_FLOOR = 0.85
VARIANCE_CEILING = 1.15
STOMP_THRESHOLD = 5
AVG_ROUNDS_PER_MAP = 22

@dataclass
class Player:
    name: str
    role: str
    kpr: float
    opening_ratio: float
    simulated_kills: list = None

    def __post_init__(self):
        self.simulated_kills = []

    def calculate_contextual_kpr(self, team_won: bool, is_stomp: bool) -> float:
        adj_kpr = self.kpr
        if team_won:
            if is_stomp:
                if self.role == 'Entry': adj_kpr *= 0.85
                elif self.role == 'Support' or self.role == 'IGL': adj_kpr *= 0.80
                elif self.role == 'Star': adj_kpr *= 1.25
                elif self.role == 'AWP': adj_kpr *= 1.10
            else: adj_kpr *= 1.05 
        else: 
            if is_stomp:
                if self.role == 'AWP': adj_kpr *= 0.70
                elif self.role == 'Support': adj_kpr *= 0.75
                elif self.role == 'Entry': adj_kpr *= 1.05
                elif self.opening_ratio > 1.10: adj_kpr *= 1.10
            else:
                if self.role == 'Star': adj_kpr *= 1.15
        return adj_kpr

def simulate_mr12_score(fav_win_prob: float):
    if random.random() < fav_win_prob:
        winner_score = 13
        loser_score = int(random.triangular(0, 11, 6))
        winner_name = "FAV"
    else:
        winner_score = 13
        loser_score = int(random.triangular(4, 11, 9))
        winner_name = "DOG"
    score_diff = winner_score - loser_score
    is_stomp = score_diff >= STOMP_THRESHOLD
    return winner_score, loser_score, is_stomp, winner_name

def run_monte_carlo_simulation(player_obj, prop_line, fav_win_prob=0.5):
    player_obj.simulated_kills = []
    for _ in range(SIMULATIONS):
        total_rounds = 0; fav_wins = 0
        for map_idx in range(2):
            w, l, stomp, winner = simulate_mr12_score(fav_win_prob)
            total_rounds += (w + l)
            if winner == "FAV": fav_wins += 1
        fav_won_series = fav_wins >= 1
        is_series_stomp = (total_rounds < 40) 
        daily_variance = random.uniform(VARIANCE_FLOOR, VARIANCE_CEILING)
        context_kpr = player_obj.calculate_contextual_kpr(fav_won_series, is_series_stomp)
        simulated_k = int(total_rounds * context_kpr * daily_variance)
        player_obj.simulated_kills.append(simulated_k)

    avg_proj = statistics.mean(player_obj.simulated_kills)
    hits = sum(1 for k in player_obj.simulated_kills if k > prop_line)
    prob = (hits / SIMULATIONS) * 100

    if prob >= 57.0: decision = "BET OVER"; confidence = prob
    elif prob <= 43.0: decision = "BET UNDER"; confidence = 100 - prob
    else: decision = "PASS"; confidence = 0.0
    suffix = " 💎" if confidence > 65 else ""
    
    return {
        "Player": player_obj.name,
        "Assigned Role": player_obj.role,
        "Base KPR": round(player_obj.kpr, 2),
        "Prop Line": prop_line,
        "Avg Projection": round(avg_proj, 2),
        "Win %": f"{prob:.1f}%",
        "Decision": f"{decision}{suffix}"
    }

def load_and_clean_data(file_path, sheet_name, log_func):
    try: df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
    except Exception as e: log_func(f"⚠ Analysis Load Error (Sheet: {sheet_name}): {e}"); return None

    match_title_pattern = r'\s*vs\.\s*'
    match_title_rows = df[df.iloc[:, 0].astype(str).str.contains(match_title_pattern, na=False)]
    temp_col_index = len(df.columns)
    df[temp_col_index] = np.nan
    df.loc[match_title_rows.index, temp_col_index] = match_title_rows.iloc[:, 0]
    df['Match_ID'] = df[temp_col_index].ffill()
    df.drop(columns=[temp_col_index], inplace=True)

    map_stats_header_row = df[df.iloc[:, 0].astype(str) == 'Map'].index.max()
    if map_stats_header_row is not np.nan and map_stats_header_row is not None:
        new_columns = df.iloc[map_stats_header_row, :-1].tolist()
        df_data = df.iloc[map_stats_header_row + 1:].copy()
        current_cols = len(df_data.columns); expected_cols = len(new_columns) + 1 
        if current_cols == expected_cols: df_data.columns = new_columns + ['Match_ID']
        else:
            df_data.columns = [f'Col_{i}' for i in range(current_cols)]
            df_data.rename(columns={df_data.columns[-1]: 'Match_ID'}, inplace=True)
            if current_cols >= 1: df_data.rename(columns={df_data.columns[0]: 'Map'}, inplace=True)
            if current_cols >= 4: df_data.rename(columns={df_data.columns[3]: 'Kills'}, inplace=True) 
            try:
                for col_name in ['Team', 'Kills', 'ADR', 'OpK-D']:
                     if col_name in new_columns:
                        df_data.rename(columns={df_data.columns[new_columns.index(col_name)]: col_name}, inplace=True)
            except: pass
    else: return None

    if 'Map' not in df_data.columns: return None
    df_clean = df_data[df_data['Map'].astype(str).str.contains(r'^Map \d+:', na=False)].copy()
    if df_clean.empty: return None

    numeric_cols = ['Kills', 'ADR']
    for col in numeric_cols:
        if col in df_clean.columns: df_clean[col] = pd.to_numeric(df_clean[col], errors='coerce')
            
    df_clean = df_clean.dropna(subset=['Kills', 'Match_ID']).copy()
    return df_clean

def derive_player_attributes(df_history):
    total_kills = df_history['Kills'].sum()
    total_maps = len(df_history)
    estimated_total_rounds = total_maps * AVG_ROUNDS_PER_MAP
    calculated_kpr = total_kills / estimated_total_rounds if estimated_total_rounds > 0 else 0.65
    role = "Rifle"; opening_ratio = 1.0
    
    if 'OpK-D' in df_history.columns:
        try:
            opk_diff = df_history['OpK-D'].astype(str).replace('nan', '0').apply(lambda x: int(x) if x.replace('+','').replace('-','').isdigit() else 0).sum()
            if opk_diff > 5: role = "Entry"; opening_ratio = 1.25
            elif opk_diff < -5: opening_ratio = 0.85
        except: pass

    if calculated_kpr > 0.82: role = "Star"; opening_ratio = 1.05
    elif calculated_kpr < 0.58: role = "Support"; opening_ratio = 0.80
        
    if 'ADR' in df_history.columns:
        avg_adr = df_history['ADR'].mean()
        if avg_adr < 70 and calculated_kpr > 0.65: role = "AWP"
            
    return calculated_kpr, role, opening_ratio

def save_predictions_to_excel(file_path, sheet_name, results_df, log_func):
    try:
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            results_df.to_excel(writer, sheet_name=sheet_name, index=False)
        wb = load_workbook(file_path); ws = wb[sheet_name]
        header_font = Font(bold=True, color="FFFFFF"); header_fill = PatternFill(start_color="4F81BD", fill_type="solid")
        for cell in ws[1]: cell.font = header_font; cell.fill = header_fill
        green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        decision_col_idx = None
        for cell in ws[1]:
            if cell.value == "Decision": decision_col_idx = cell.column_letter; break
        if decision_col_idx:
            for cell in ws[decision_col_idx][1:]:
                if "BET OVER" in str(cell.value): cell.fill = green_fill
                elif "BET UNDER" in str(cell.value): cell.fill = red_fill
        for col in ws.columns:
            max_len = 0; col_letter = get_column_letter(col[0].column)
            for cell in col:
                try: max_len = max(max_len, len(str(cell.value)))
                except: pass
            ws.column_dimensions[col_letter].width = max_len + 4
        wb.save(file_path)
    except Exception as e: log_func(f"Error writing prediction sheet: {e}")

def perform_post_scrape_analysis(file_path, player_name, prop_line, log_func):
    sheet_name_input = f"Summary ({player_name})"
    output_sheet_name = "Prediction Analysis"
    try: prop_line_val = float(prop_line)
    except ValueError: log_func("⚠ Error: Prop line is not a valid number."); return
    log_func(f"→ Starting Monte Carlo Analysis (Prop: {prop_line_val})...")
    df_history = load_and_clean_data(file_path, sheet_name_input, log_func)
    if df_history is not None and not df_history.empty:
        kpr, role, op_ratio = derive_player_attributes(df_history)
        p_obj = Player(name=player_name, role=role, kpr=kpr, opening_ratio=op_ratio)
        global_result = run_monte_carlo_simulation(p_obj, prop_line_val, fav_win_prob=0.5)
        res_df = pd.DataFrame([global_result])
        save_predictions_to_excel(file_path, output_sheet_name, res_df, log_func)
        log_func(f"✓ Prediction Analysis complete: {global_result['Decision']} ({global_result['Win %']})")
    else:
        log_func("⚠ Could not load data for analysis.")

# ==============================================================================
#  PART 2: SCRAPER HELPERS
# ==============================================================================

driver_init_lock = threading.Lock()

def get_driver(is_headless=True):
    with driver_init_lock:
        try:
            options = Options()
            if is_headless: options.add_argument('--headless=new')
            options.add_argument('--no-sandbox'); options.add_argument('--disable-dev-shm-usage'); options.add_argument('--disable-gpu')
            options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36')
            options.add_argument('--disable-blink-features=AutomationControlled')
            driver = uc.Chrome(options=options, use_subprocess=True) 
            return driver
        except Exception as e: print(f"Error in get_driver: {e}"); return None
def retry_action(action, status_updater, max_retries=3, delay=2, description="action", stop_event=None):
    last_exception = None
    for attempt in range(max_retries):
        if stop_event and stop_event.is_set(): raise Exception("Worker stopped by user")
        try: return action()
        except (TimeoutException, NoSuchElementException, StaleElementReferenceException, ElementClickInterceptedException, WebDriverException) as e:
            last_exception = e
            if attempt < max_retries - 1:
                status_updater.log(f"Attempt {attempt + 1}/{max_retries} failed for '{description}': {type(e).__name__}. Retrying...")
                for _ in range(delay * 2):
                    if stop_event and stop_event.is_set(): raise Exception("Worker stopped by user")
                    time.sleep(0.5)
            else: status_updater.log(f"Action '{description}' failed after {max_retries} attempts: {type(e).__name__}")
        except Exception as e:
            if "Worker stopped by user" in str(e): raise e
            last_exception = e
            status_updater.log(f"Attempt {attempt + 1}/{max_retries} failed '{description}' unexpected error: {type(e).__name__} - {e}. Retrying...")
            if attempt == max_retries - 1: raise e
            time.sleep(delay)
    if last_exception: raise last_exception
    else: raise Exception(f"Action '{description}' failed without a specific exception.")

def get_player(driver, name, team_name, status_updater, stop_event=None):
    try:
        search_url = f"https://www.hltv.org/search?query={name}"
        retry_action(lambda: driver.get(search_url), status_updater, description=f"Search {name}", stop_event=stop_event)
        time.sleep(1) 
        
        player_links = driver.find_elements(By.CSS_SELECTOR, "table.table tr td a[href^='/player/']")
        candidate_profiles = []
        
        for link in player_links:
            url = link.get_attribute('href')
            text_content = link.text.strip() 
            
            # Extract nickname from single quotes e.g. "Kai 'blood' Wagner"
            nickname_match = re.search(r"'([^']+)'", text_content)
            if nickname_match:
                extracted_nickname = nickname_match.group(1)
                if extracted_nickname == name: # Exact Case Sensitive
                    candidate_profiles.append(url)
            else:
                # Fallback if no quotes found
                if text_content == name: candidate_profiles.append(url)
        
        candidate_profiles = list(dict.fromkeys(candidate_profiles))
        
        if not candidate_profiles:
            status_updater.log(f"   -> No players found matching nickname '{name}' exactly")
            return None

        # OPTIMIZATION: If only one match, accept it and skip team check
        if len(candidate_profiles) == 1:
            url = candidate_profiles[0]
            pid = re.search(r'/player/(\d+)/', url)
            if pid:
                return {'name': name, 'id': pid.group(1), 'href': url, 'team': "Single Result"}

        # If multiple matches, verify team
        for url in candidate_profiles:
            if stop_event and stop_event.is_set(): raise Exception("Worker stopped by user")
            retry_action(lambda: driver.get(url), status_updater, description=f"Check profile {url.split('/')[-1]}", stop_event=stop_event)
            
            try:
                team_elem_container = driver.find_element(By.CSS_SELECTOR, "div.playerInfoRow.playerTeam span.listRight")
                hltv_team_name = team_elem_container.text.strip()
            except NoSuchElementException: hltv_team_name = "No Team"
            except Exception: hltv_team_name = ""

            pp_team = team_name.lower().strip()
            hltv_team = hltv_team_name.lower().strip()
            
            # Soft match for team names
            if pp_team and hltv_team and (pp_team in hltv_team or hltv_team in pp_team):
                pid = re.search(r'/player/(\d+)/', url)
                if pid:
                    return {'name': name, 'id': pid.group(1), 'href': url, 'team': hltv_team_name}
            elif not pp_team and not hltv_team:
                 # Both teams missing/unknown, take the chance
                 pid = re.search(r'/player/(\d+)/', url)
                 if pid:
                    return {'name': name, 'id': pid.group(1), 'href': url, 'team': "Unknown"}
            else:
                status_updater.log(f"   -> Name matched, but team '{hltv_team_name}' != '{team_name}'. Checking next...")

        status_updater.log(f"   -> Could not find player '{name}' on team '{team_name}'")
        return None

    except Exception as e:
        if "Worker stopped by user" in str(e): raise e
        status_updater.log(f"   -> Error finding player: {e}")
        return None

def scrape_individual_stats(driver, log_func, stop_event=None):
    stats_data = {}
    try: 
        wait = WebDriverWait(driver, 12)
        retry_action(lambda: wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, "div.stats-rows"))), SilentStatusUpdater(), description="Wait for stats rows", stop_event=stop_event)
        headline_elements = driver.find_elements(By.CSS_SELECTOR, "span.standard-headline")
        for headline_element in headline_elements:
            if stop_event and stop_event.is_set(): raise Exception("Worker stopped by user")
            try: 
                if not headline_element.is_displayed(): continue
                headline_text = headline_element.text.strip()
                if not headline_text: continue
                try: 
                    data_box = headline_element.find_element(By.XPATH, "./../following-sibling::div[@class='standard-box']")
                    table_data = []
                    rows = data_box.find_elements(By.CSS_SELECTOR, "div.stats-row")
                    for row in rows:
                        spans = row.find_elements(By.TAG_NAME, "span")
                        if len(spans) == 2:
                            label = spans[0].get_attribute("textContent").strip()
                            value = spans[1].get_attribute("textContent").strip()
                            table_data.append({"Stat": label, "Value": value})
                    if table_data: stats_data[headline_text] = pd.DataFrame(table_data)
                except NoSuchElementException: log_func(f"   -> No data box for: {headline_text}")
            except StaleElementReferenceException: log_func("   -> Stale headline, skipping."); continue
    except TimeoutException: log_func("   -> Timed out waiting stats rows.")
    except Exception as e: 
        if "Worker stopped by user" in str(e): raise e 
        log_func(f"   -> Error scraping individual stats: {type(e).__name__} - {e}")
    return stats_data
def scrape_detailed_stats_from_view(driver, log_func, map_name, stop_event=None):
    map_stats = {}
    try:
        wait = WebDriverWait(driver, 12)
        retry_action(lambda: wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "div.stats-content table.stats-table"))), SilentStatusUpdater(), description="Wait for stats table", stop_event=stop_event)
        time.sleep(1.0) 
        def is_visible(el):
            try: return el.is_displayed()
            except StaleElementReferenceException: return False
        all_tables = driver.find_elements(By.CSS_SELECTOR, "div.stats-content table.stats-table")
        visible_tables = [t for t in all_tables if is_visible(t)]
        if not visible_tables: log_func(f"   -> No visible stats tables map '{map_name}'."); return {}
        desired_columns = ['Player', 'OpK-D', 'MKs', 'KAST', '1vsX', 'K (hs)', 'A (f)', 'D (t)', 'ADR', 'Swing', 'Rating']
        for table in visible_tables:
            if stop_event and stop_event.is_set(): raise Exception("Worker stopped by user")
            try:
                team_data = []; team_name = table.find_element(By.CSS_SELECTOR, "th.st-teamname").text.strip()
                header_elements = table.find_elements(By.CSS_SELECTOR, "thead th"); headers = [th.text.strip().replace('\n', ' ') for th in header_elements[1:]]; headers.insert(0, "Player")
                if 'Rating 3.0' in headers: headers[headers.index('Rating 3.0')] = 'Rating'
                rows = table.find_elements(By.CSS_SELECTOR, "tbody tr")
                for row in rows:
                    cells = [cell.text.strip().replace('\n', '') for cell in row.find_elements(By.TAG_NAME, 'td')]
                    if any(cells): row_data = dict(zip(headers, cells)); team_data.append(row_data)
                if team_data:
                    df = pd.DataFrame(team_data)
                    final_cols = [col for col in desired_columns if col in df.columns]
                    if not final_cols: final_cols = df.columns 
                    map_stats[team_name] = df[final_cols]
            except StaleElementReferenceException: log_func(f"   -> Stale table map '{map_name}'. Skip table.")
    except TimeoutException: log_func(f"   -> Timed out stats table presence map '{map_name}'.")
    except Exception as e: 
        if "Worker stopped by user" in str(e): raise e
        log_func(f"   -> Error scraping view map '{map_name}': {type(e).__name__}")
    return map_stats

def save_individual_stats(writer, data, status_updater):
    sheet_name = "Individual Stats (Last Month)"; status_updater.log(f"Writing data to '{sheet_name}' sheet...")
    try: sheet = writer.book.create_sheet(sheet_name); writer.sheets[sheet_name] = sheet
    except Exception as e: status_updater.log(f"Error creating sheet '{sheet_name}': {e}"); return
    current_row = 1
    headline_font = Font(size=14, bold=True, color="FFFFFF"); headline_fill = PatternFill(start_color="4F81BD", fill_type="solid"); center_align = Alignment(horizontal='center', vertical='center')
    for table_name, df in data.items():
        if df.empty: continue
        try:
            cell = sheet.cell(row=current_row, column=1, value=table_name); cell.font = headline_font; cell.fill = headline_fill; cell.alignment = center_align
            sheet.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=len(df.columns)); current_row += 1
            df.to_excel(writer, sheet_name=sheet_name, startrow=current_row, index=False); current_row += len(df) + 2
        except Exception as e_write: status_updater.log(f"Error writing table '{table_name}' sheet '{sheet_name}': {e_write}")
    for i, col in enumerate(sheet.columns, 1):
        max_length = 0; col_letter = get_column_letter(i)
        try:
            for cell in col:
                try: max_length = max(max_length, len(str(cell.value))) if cell.value else max_length
                except: pass
            sheet.column_dimensions[col_letter].width = max_length + 4
        except Exception as e_width: status_updater.log(f"Error adjusting width col {i} '{sheet_name}': {e_width}")

def save_match_data(writer, full_player_name, matches_data, status_updater):
    sheet_name = "Match Stats"; status_updater.log(f"Writing data to '{sheet_name}' sheet...")
    try: sheet = writer.book.create_sheet(sheet_name); writer.sheets[sheet_name] = sheet
    except Exception as e: status_updater.log(f"Error creating sheet '{sheet_name}': {e}"); return
    current_row = 0
    player_font = Font(size=16, bold=True, color="FFFFFF"); player_fill = PatternFill(start_color="4F81BD", fill_type="solid"); match_font = Font(size=14, bold=True); match_fill = PatternFill(start_color="E4B43C", fill_type="solid"); map_font = Font(size=12, bold=True, color="FFFFFF"); map_fill = PatternFill(start_color="76933C", fill_type="solid"); team_font = Font(size=11, bold=True); center_align = Alignment(horizontal='center', vertical='center')
    num_cols = 11 
    try:
        max_df_cols = 0
        for m in matches_data:
                for teams in m.get('maps', {}).values():
                    for df in teams.values():
                        if len(df.columns) > max_df_cols: max_df_cols = len(df.columns)
        if max_df_cols > num_cols: num_cols = max_df_cols
        cell = sheet.cell(row=current_row + 1, column=1, value=f"Match Statistics for Player: {full_player_name.upper()}"); cell.font = player_font; cell.fill = player_fill; cell.alignment = center_align
        sheet.merge_cells(start_row=current_row + 1, start_column=1, end_row=current_row + 1, end_column=num_cols); current_row += 2
        for match_idx, match in enumerate(matches_data):
            try:
                cell = sheet.cell(row=current_row + 1, column=1, value=match['title']); cell.font = match_font; cell.fill = match_fill; cell.alignment = center_align
                sheet.merge_cells(start_row=current_row + 1, start_column=1, end_row=current_row + 1, end_column=num_cols); current_row += 1
                for map_name, teams in match.get('maps', {}).items():
                    cell = sheet.cell(row=current_row + 1, column=1, value=f"Map: {map_name}"); cell.font = map_font; cell.fill = map_fill; cell.alignment = center_align
                    sheet.merge_cells(start_row=current_row + 1, start_column=1, end_row=current_row + 1, end_column=num_cols); current_row += 2
                    for team_name, df in teams.items():
                        cell = sheet.cell(row=current_row + 1, column=1, value=team_name); cell.font = team_font; cell.alignment = center_align
                        sheet.merge_cells(start_row=current_row + 1, start_column=1, end_row=current_row + 1, end_column=num_cols); current_row += 1
                        df.to_excel(writer, sheet_name=sheet_name, startrow=current_row, index=False); current_row += len(df) + 2
            except Exception as e_match_write: status_updater.log(f"Error writing match {match_idx+1} ('{match.get('title', 'N/A')}') '{sheet_name}': {e_match_write}"); current_row += 2
    except Exception as e_header_write: status_updater.log(f"Error writing header '{sheet_name}': {e_header_write}")
    for i, col in enumerate(sheet.columns, 1):
        max_length = 0; col_letter = get_column_letter(i)
        try:
            for cell in col:
                try: max_length = max(max_length, len(str(cell.value))) if cell.value else max_length
                except: pass
            sheet.column_dimensions[col_letter].width = max_length + 4
        except Exception as e_width: status_updater.log(f"Error adjusting width col {i} '{sheet_name}': {e_width}")
def save_player_summary(writer, exact_nickname_to_use, player_match_data, status_updater):
    sheet_name = f"Summary ({exact_nickname_to_use})"
    status_updater.log(f"Writing data to '{sheet_name}' sheet...")
    try: sheet = writer.book.create_sheet(sheet_name); writer.sheets[sheet_name] = sheet
    except Exception as e: status_updater.log(f"Error creating sheet '{sheet_name}': {e}"); return

    player_all_matches_data = []
    for match in player_match_data:
        match_title = match.get('title', 'Unknown Match')
        map_counter = 0 
        for map_name, teams in match.get('maps', {}).items():
            if map_counter >= 2: break 
            if "best of" in map_name.lower() and len(match.get('maps', {})) > 1:
                status_updater.log(f"Skipping summary map row: {map_name}"); continue

            for team_name, df in teams.items():
                if 'Player' not in df.columns: continue
                player_rows = df[df['Player'].str.contains(f'^{re.escape(exact_nickname_to_use)}$', case=False, na=False, regex=True)]
                if player_rows.empty: player_rows = df[df['Player'].str.contains(exact_nickname_to_use, case=False, na=False, regex=False)]
                
                if not player_rows.empty:
                    for _, row in player_rows.iterrows():
                        player_stats = row.to_dict()
                        k_hs_val = player_stats.pop('K (hs)', '').strip()
                        k_hs_match = re.search(r'(\d+)\s*\((\d+)\)', k_hs_val)
                        if k_hs_match:
                            player_stats['Kills'] = k_hs_match.group(1); player_stats['Headshots'] = k_hs_match.group(2)
                        elif k_hs_val.isdigit(): 
                            player_stats['Kills'] = k_hs_val; player_stats['Headshots'] = '0'
                        else:
                            player_stats['Kills'] = k_hs_val; player_stats['Headshots'] = k_hs_val 

                        player_stats['Match'] = match_title; player_stats['Map'] = f"Map {map_counter + 1}: {map_name}"
                        player_stats['Team'] = team_name
                        player_all_matches_data.append(player_stats)
                        map_counter += 1; break 

    if not player_all_matches_data:
        status_updater.log(f"No match data for '{exact_nickname_to_use}' in Summary.")
        try: cell = sheet.cell(row=1, column=1, value=f"No data for '{exact_nickname_to_use}'."); cell.font = Font(size=12, bold=True, color="FF0000")
        except Exception as e_msg: status_updater.log(f"Error writing 'no data' msg: {e_msg}")
        return

    try:
        summary_df = pd.DataFrame(player_all_matches_data)
        context_cols = ['Match', 'Map', 'Team', 'Player']
        all_cols = summary_df.columns.tolist()
        stats_cols = [col for col in all_cols if col not in context_cols]
        if 'Kills' in stats_cols:
            stats_cols.remove('Kills')
            if 'Headshots' in stats_cols: stats_cols.remove('Headshots')
            stats_cols.insert(0, 'Kills'); stats_cols.insert(1, 'Headshots')
        
        final_cols_order = context_cols + stats_cols
        final_cols_in_df = [col for col in final_cols_order if col in summary_df.columns]
        summary_df = summary_df[final_cols_in_df]
    except Exception as e_df: status_updater.log(f"Error creating summary DataFrame: {e_df}"); return

    num_cols = 0
    try:
        header_font = Font(bold=True); match_font = Font(size=14, bold=True, color="FFFFFF")
        match_fill = PatternFill(start_color="4F81BD", fill_type="solid"); center_align = Alignment(horizontal='center', vertical='center')
        current_row = 1
        headers = summary_df.columns.tolist(); headers.remove('Match') 
        for col_idx, header in enumerate(headers, 1):
            cell = sheet.cell(row=current_row, column=col_idx, value=header); cell.font = header_font
        current_row += 1; num_cols = len(headers)

        grouped = summary_df.groupby('Match', sort=False) 
        for match_title, group_df in grouped:
            cell = sheet.cell(row=current_row, column=1, value=match_title); cell.font = match_font; cell.fill = match_fill; cell.alignment = center_align
            sheet.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=num_cols)
            current_row += 1
            group_df_no_match = group_df.drop(columns=['Match'])
            for _, row in group_df_no_match.iterrows():
                for col_idx, value in enumerate(row.values, 1):
                    sheet.cell(row=current_row, column=col_idx, value=value)
                current_row += 1
            current_row += 1 
    except Exception as e_write_hier: status_updater.log(f"Error writing hierarchical summary: {e_write_hier}"); return

    try:
        if num_cols == 0: num_cols = sheet.max_column
        for i in range(1, num_cols + 1):
            max_length = 0; col_letter = get_column_letter(i)
            for cell in sheet[col_letter]:
                try:
                    if cell.value:
                        cell_len = len(str(cell.value))
                        if cell_len > max_length: max_length = cell_len
                except: pass
            sheet.column_dimensions[col_letter].width = max_length + 4
    except Exception as e_width: status_updater.log(f"Error adjusting summary sheet widths: {e_width}")

def scrape_single_match(driver, url, status_updater, stop_event=None):
    try:
        if not url.startswith("http"): url = "https://www.hltv.org" + url
        retry_action(lambda: driver.get(url), status_updater, description=f"Nav match {url.split('/')[-1]}", stop_event=stop_event)
        match_title = driver.title.split('|')[0].strip()
        try: 
            date_text = driver.find_element(By.CSS_SELECTOR, "div.timeAndEvent .date").text
            match_title = f"{match_title} | Played on {date_text}"
        except: pass
        
        if stop_event and stop_event.is_set(): raise Exception("Worker stopped by user")

        detailed_stats_wait = WebDriverWait(driver, 10)
        detailed_stats_link_present = retry_action(lambda: detailed_stats_wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, "div.stats-detailed-stats > a"))), status_updater, description=f"Wait stats link presence {match_title}", stop_event=stop_event)
        detailed_stats_url = detailed_stats_link_present.get_attribute('href')
        retry_action(lambda: driver.get(detailed_stats_url), status_updater, description=f"Nav stats {match_title}", stop_event=stop_event)

        match_stats_by_map = {}
        map_wait = WebDriverWait(driver, 10)
        try:
            map_name_elements = retry_action(lambda: map_wait.until(EC.presence_of_all_elements_located((By.CSS_SELECTOR, "a.stats-match-map .dynamic-map-name-full"))), status_updater, description="Wait map tabs", max_retries=1, delay=0.2, stop_event=stop_event)
            map_names = [elem.text for elem in map_name_elements]
            for map_index, map_name in enumerate(map_names):
                if stop_event and stop_event.is_set(): raise Exception("Worker stopped by user")
                try:
                    all_map_tabs = retry_action(lambda: driver.find_elements(By.CSS_SELECTOR, "a.stats-match-map"), status_updater, description=f"Find tabs {map_name}", max_retries=2, delay=1, stop_event=stop_event)
                    if map_index < len(all_map_tabs):
                        retry_action(lambda: driver.execute_script("arguments[0].click();", all_map_tabs[map_index]), status_updater, description=f"Click map {map_name}", stop_event=stop_event)
                        map_data = scrape_detailed_stats_from_view(driver, status_updater.log, map_name, stop_event=stop_event)
                        if map_data: match_stats_by_map[map_name] = map_data
                except Exception as e_map_click: 
                    if "Worker stopped by user" in str(e_map_click): raise e_map_click
                    status_updater.log(f"Failed map tab '{map_name}': {e_map_click}")
        
        except TimeoutException:
            try:
                map_name = "Best of 1"
                try:
                    js_script = """
                    var box = document.querySelector("div.match-info-box");
                    if (!box) { return null; }
                    var nodes = box.childNodes;
                    var foundMapLabel = false;
                    for (var i = 0; i < nodes.length; i++) {
                        var node = nodes[i];
                        if (node.nodeType === 1 && node.classList.contains('small-text') && node.textContent.includes("Map")) { foundMapLabel = true; }
                        if (foundMapLabel && node.nodeType === 3) { var mapName = node.textContent.trim(); if (mapName) { return mapName; } }
                    }
                    return null;
                    """
                    extracted_name = driver.execute_script(js_script)
                    if extracted_name: map_name = extracted_name
                    else:
                        status_updater.log("JS extraction failed, trying original CSS...")
                        map_name = driver.find_element(By.CSS_SELECTOR, "div.match-info-box-con .map-name-holder .map-name").text
                except Exception as e_map_name:
                    status_updater.log(f"Could not extract Bo1 map name. Defaulting to 'Best of 1'.")
                    map_name = "Best of 1"
                map_data = scrape_detailed_stats_from_view(driver, status_updater.log, map_name, stop_event=stop_event)
                if map_data: match_stats_by_map[map_name] = map_data
            except Exception as e_bo1: 
                if "Worker stopped by user" in str(e_bo1): raise e_bo1
                status_updater.log(f"Failed Bo1 scrape: {e_bo1}")
        
        if match_stats_by_map: return {"title": match_title, "maps": match_stats_by_map}
        else: return None 
            
    except (TimeoutException, NoSuchElementException):
        status_updater.log(f"No stats available for match {url.split('/')[-1]}")
        return None
    except Exception as e_match:
        if "Worker stopped by user" in str(e_match): raise e_match 
        status_updater.log(f"Error processing match {url.split('/')[-1]}: {type(e_match).__name__}")
        return None
def process_single_player(driver, name, prop_line, team_name, idx, total_players, folder, log, num_m, worker_id, stop_event, analysis_enabled):
    def wlog(message): log(message, worker_id)
    silent_updater = SilentStatusUpdater()
    wlog(f"\n{'='*60}"); wlog(f"Player {idx+1}/{total_players}: {name} [{team_name}]")
    if analysis_enabled: wlog(f"Analysis Enabled. Prop Line: {prop_line}")
    wlog(f"{'='*60}")

    try:
        player = get_player(driver, name, team_name, silent_updater, stop_event=stop_event)
        if not player:
            if not (stop_event and stop_event.is_set()): wlog(f"✗ Not found on HLTV: {name} ({team_name})")
            return

        wlog(f"✓ Found: {player['name']} (Team: {player.get('team', 'N/A')})")
        today = datetime.now(); last_month = today - timedelta(days=30)
        end_date_str = today.strftime('%Y-%m-%d'); start_date_str = last_month.strftime('%Y-%m-%d')
        player_name_for_url = player['href'].split('/')[-1]
        
        stats_url = f"https://www.hltv.org/stats/players/individual/{player['id']}/{player_name_for_url}?startDate={start_date_str}&endDate={end_date_str}&csVersion=CS2"
        results_url = f"https://www.hltv.org/results?player={player['id']}"
        
        stats = {}; matches = []
        
        wlog(f"→ Fetching stats for {name}...")
        try:
            retry_action(lambda: driver.get(stats_url), silent_updater, description="Navigate direct stats page", stop_event=stop_event)
            retry_action(lambda: WebDriverWait(driver, 10).until(EC.visibility_of_element_located((By.CSS_SELECTOR,"div.stats-rows"))), silent_updater, description="Wait stats rows presence", stop_event=stop_event)
            stats = scrape_individual_stats(driver, silent_updater.log, stop_event=stop_event)
            wlog(f"✓ Retrieved {len(stats)} stat categories for {name}")
        except Exception as e_stats:
            if "Worker stopped by user" in str(e_stats): raise e_stats
            wlog(f"⚠ Could not fetch individual stats for {name}: {type(e_stats).__name__}")
            
        wlog(f"→ Fetching matches for {name}...")
        urls = []
        try:
            num_urls_to_fetch = num_m + 5 
            retry_action(lambda: driver.get(results_url), silent_updater, description="Navigate results page", stop_event=stop_event)
            match_elements = retry_action(lambda: WebDriverWait(driver, 10).until(EC.presence_of_all_elements_located((By.CSS_SELECTOR, ".results-holder .result-con > a"))), silent_updater, description="Wait match result links", stop_event=stop_event)
            all_urls = [elem.get_attribute('href') for elem in match_elements]
            urls = list(dict.fromkeys(all_urls))[:num_urls_to_fetch] 
            wlog(f"✓ Found {len(urls)} unique potential matches for {name}")
        except Exception as e_links:
            if "Worker stopped by user" in str(e_links): raise e_links
            wlog(f"⚠ Failed to find match links for {name}: {type(e_links).__name__}")

        if urls:
            for i, url in enumerate(urls):
                if stop_event and stop_event.is_set(): raise Exception("Worker stopped by user")
                if len(matches) >= num_m: wlog(f"  Target of {num_m} matches reached for {name}."); break
                wlog(f"  Match {len(matches) + 1}/{num_m} for {name}...")
                try:
                    match_data = scrape_single_match(driver, url, silent_updater, stop_event=stop_event)
                    if match_data:
                        matches.append(match_data); wlog(f"        ✓ Saved: {match_data['title'].split('|')[0].strip()}")
                    else: wlog(f"        ⚠ No stats found for match, trying next.")
                except Exception as e_match:
                    if "Worker stopped by user" in str(e_match): raise e_match
                    wlog(f"        ⚠ Error processing match: {type(e_match).__name__}")

            wlog(f"✓ Processed {len(matches)} successful matches for {name}")

        if stop_event and stop_event.is_set(): raise Exception("Worker stopped by user")
            
        if folder and (stats or matches):
            path = os.path.join(folder, f"{name}_stats.xlsx")
            wlog(f"→ Saving: {os.path.basename(path)}")
            try:
                with pd.ExcelWriter(path, engine='openpyxl') as writer:
                    if stats: save_individual_stats(writer, stats, silent_updater)
                    if matches:
                        save_match_data(writer, player['name'], matches, silent_updater)
                        save_player_summary(writer, player['name'], matches, silent_updater)
                    if 'Sheet1' in writer.book.sheetnames: writer.book.remove(writer.book['Sheet1'])
                wlog(f"✓ Saved successfully: {os.path.basename(path)}")
                
                # --- TRIGGER ANALYSIS IF ENABLED ---
                if analysis_enabled and prop_line: 
                    perform_post_scrape_analysis(path, player['name'], prop_line, wlog)

            except Exception as e_save: wlog(f"✗ Save failed for {name}: {e_save}")
        elif not folder: wlog(f"⚠ No folder selected. Data for {name} was not saved.")
        else: wlog(f"⚠ No data found for {name}. Nothing to save.")

    except Exception as e_player:
        if "Worker stopped by user" in str(e_player):
            wlog("Stop signal received. Halting player processing.")
            raise e_player
        else: wlog(f"✗ CRITICAL ERROR processing {name}: {e_player}")

def process_player_queue(ui_instance, player_queue, folder, log, num_m, progress_data, progress_lock, stop_event, worker_id, is_headless):
    def wlog(message): log(message, worker_id)
    wlog(f"[Worker {worker_id+1}] Starting...")
    driver = get_driver(is_headless)

    if not driver:
        wlog(f"[Worker {worker_id+1}] ERROR: Could not create driver. Exiting.")
        ui_instance.after(0, lambda: ui_instance.on_worker_stopped(worker_id)); return

    current_task = None
    try:
        while not stop_event.is_set():
            try:
                current_task = player_queue.get(timeout=1)
                idx, name, prop_line, team_name, do_analysis = current_task
                process_single_player(driver, name, prop_line, team_name, idx, progress_data['total'], folder, log, num_m, worker_id, stop_event, do_analysis)
                current_task = None 
                with progress_lock:
                    progress_data['completed'] += 1
                    pct = int((progress_data['completed'] / progress_data['total']) * 100)
                    log(f"\nProgress: {pct}% ({progress_data['completed']}/{progress_data['total']})", 0)
                player_queue.task_done()
            except queue.Empty:
                wlog(f"[Worker {worker_id+1}] No more players in queue."); break 
            except Exception as e:
                if "Worker stopped by user" in str(e):
                    wlog(f"[Worker {worker_id+1}] Stop signal acknowledged."); break 
                else:
                    wlog(f"!! Unhandled error in worker for player {name}: {e}"); current_task = None 
    finally:
        if stop_event.is_set() and current_task:
            with player_queue.mutex: player_queue.queue.insert(0, current_task)
            wlog(f"[Worker {worker_id+1}] Stopped. Task returned to queue.")
        elif current_task: player_queue.task_done()
        if driver:
            try: wlog(f"[Worker {worker_id+1}] Closing driver."); driver.quit()
            except Exception as e: wlog(f"[Worker {worker_id+1}] Error closing driver: {e}")
        ui_instance.after(0, lambda: ui_instance.on_worker_stopped(worker_id))

def run(ui_instance, players_data, folder, log, num_m, is_headless):
    analysis_enabled = bool(ui_instance.analysis_switch.get())
    ui_instance.player_queue = queue.Queue()
    total_players = 0
    
    # players_data is now a list of tuples: (name, prop, team)
    for idx, (name, prop, team) in enumerate(players_data):
        name = name.strip()
        if name:
            ui_instance.player_queue.put((idx, name, prop, team, analysis_enabled)); total_players += 1
            
    ui_instance.progress_data = {'completed': 0, 'total': total_players}
    ui_instance.progress_lock = threading.Lock()
    ui_instance.folder_path = folder; ui_instance.num_matches = num_m; ui_instance.is_headless = is_headless 
    num_workers = min(total_players, 3)
    log(f"Starting {num_workers} worker thread(s) to process {total_players} player(s)...", 0) 
    for i in range(num_workers): ui_instance.after(0, lambda i=i: ui_instance.launch_worker(i))
    ui_instance.after(1000, ui_instance.monitor_workers)

class UI(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")
        self.title("HLTV Scraper & Analyzer (PrizePicks Integration)")
        self.geometry("1250x750")
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        
        self.worker_threads = [None, None, None]
        self.worker_stop_events = [threading.Event(), threading.Event(), threading.Event()]
        self.player_queue = None
        self.progress_data = {'completed': 0, 'total': 0}
        self.progress_lock = threading.Lock()
        self.folder_path = ""; self.num_matches = 0; self.is_headless = True
        
        # Stores data from HTML parsing: [(name, prop, team), ...]
        self.extracted_data = [] 

        # --- Left Sidebar (Scrollable) ---
        left = ctk.CTkScrollableFrame(self, width=350, label_text="Input & Settings")
        left.grid(row=0, column=0, rowspan=2, sticky="nsew", padx=10, pady=10)
        left.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(left, text="HLTV SCRAPER", font=("Arial", 16, "bold")).grid(row=0, column=0, padx=10, pady=(10, 5))
        
        self.analysis_switch = ctk.CTkSwitch(left, text="Run Prediction Analysis")
        self.analysis_switch.grid(row=1, column=0, padx=10, pady=5, sticky="w")
        self.analysis_switch.select() 

        # --- HTML Input Section ---
        ctk.CTkLabel(left, text="Step 1: Paste PrizePicks HTML Snippet", font=("Arial", 12, "bold")).grid(row=2, column=0, padx=10, pady=(15, 5), sticky="w")
        self.html_input_box = ctk.CTkTextbox(left, height=150, width=300)
        self.html_input_box.grid(row=3, column=0, padx=10, pady=5, sticky="ew")
        
        self.extract_btn = ctk.CTkButton(left, text="Extract Players & Props", command=self.extract_players_from_html, fg_color="#E0A800", hover_color="#C69500")
        self.extract_btn.grid(row=4, column=0, padx=10, pady=5, sticky="ew")

        # --- Extracted Data Preview ---
        ctk.CTkLabel(left, text="Step 2: Extracted Players Preview", font=("Arial", 12, "bold")).grid(row=5, column=0, padx=10, pady=(15, 5), sticky="w")
        self.preview_frame = ctk.CTkScrollableFrame(left, height=200, label_text="Name | Prop | Team")
        self.preview_frame.grid(row=6, column=0, padx=10, pady=5, sticky="ew")
        self.preview_frame.grid_columnconfigure(0, weight=1)
        self.preview_frame.grid_columnconfigure(1, weight=0)
        # Initial placeholder
        ctk.CTkLabel(self.preview_frame, text="No data extracted yet.", text_color="gray").pack(pady=10)
        # --- Other Settings ---
        ctk.CTkLabel(left, text="\nMatches per Player:", font=("Arial", 11, "bold")).grid(row=7, column=0, padx=10, sticky="w")
        self.matches_combo = ctk.CTkOptionMenu(left, values=["5", "10", "15", "20", "30", "40", "50"])
        self.matches_combo.grid(row=8, column=0, padx=10, pady=5, sticky="ew")
        self.matches_combo.set("10")

        self.headless_switch = ctk.CTkSwitch(left, text="Run Headless (Faster)")
        self.headless_switch.grid(row=9, column=0, padx=10, pady=10, sticky="w")
        self.headless_switch.select() 
        
        ctk.CTkLabel(left, text="\nOutput Folder:", font=("Arial", 11, "bold")).grid(row=10, column=0, padx=10, sticky="w")
        self.folder_entry = ctk.CTkEntry(left, placeholder_text="Select folder")
        self.folder_entry.grid(row=11, column=0, padx=10, pady=5, sticky="ew")
        self.browse_btn = ctk.CTkButton(left, text="Browse Folder", command=self.browse_folder)
        self.browse_btn.grid(row=12, column=0, padx=10, pady=5, sticky="ew")
        
        self.start_btn = ctk.CTkButton(left, text="START SCRAPING", height=40, font=("Arial", 12, "bold"), command=self.start_scrape, fg_color="green", hover_color="darkgreen", state="disabled")
        self.start_btn.grid(row=13, column=0, padx=10, pady=(20, 5), sticky="ew")

        self.analyze_existing_btn = ctk.CTkButton(left, text="ANALYZE EXISTING FILE", height=30, font=("Arial", 11, "bold"), command=self.analyze_existing_file, fg_color="#5bc0de", hover_color="#46b8da")
        self.analyze_existing_btn.grid(row=14, column=0, padx=10, pady=(5, 10), sticky="ew")

        # Right panel (Logs) - Same as before
        main_log_frame = ctk.CTkFrame(self)
        main_log_frame.grid(row=0, column=1, sticky="nsew", padx=(0, 10), pady=10)
        main_log_frame.grid_columnconfigure(0, weight=1)
        main_log_frame.grid_rowconfigure(0, weight=1)
        main_log_frame.grid_rowconfigure(1, weight=1)
        main_log_frame.grid_rowconfigure(2, weight=1)

        self.log_boxes = []
        self.stop_btns = []
        self.restart_btns = []
        
        for i in range(3):
            frame = ctk.CTkFrame(main_log_frame)
            frame.grid(row=i, column=0, sticky="nsew", pady=(0 if i==0 else 5, 0 if i==2 else 0))
            frame.grid_rowconfigure(1, weight=1)
            frame.grid_columnconfigure(0, weight=1)
            
            lbl_frame = ctk.CTkFrame(frame, fg_color="transparent")
            lbl_frame.grid(row=0, column=0, sticky="ew", padx=5)
            lbl_frame.grid_columnconfigure(0, weight=1)
            title = "Worker 1 / General Log:" if i == 0 else f"Worker {i+1} Log:"
            ctk.CTkLabel(lbl_frame, text=title, font=("Arial", 12, "bold")).grid(row=0, column=0, sticky="w")
            
            stop_btn = ctk.CTkButton(lbl_frame, text="Stop", width=60, command=lambda x=i: self.stop_worker(x), state="disabled", fg_color="#D9534F", hover_color="#C9302C")
            stop_btn.grid(row=0, column=1, sticky="e", padx=5)
            self.stop_btns.append(stop_btn)
            
            restart_btn = ctk.CTkButton(lbl_frame, text="Restart", width=70, command=lambda x=i: self.restart_worker(x), state="disabled")
            restart_btn.grid(row=0, column=2, sticky="e")
            self.restart_btns.append(restart_btn)
            
            log_box = ctk.CTkTextbox(frame, font=("Courier", 10))
            log_box.grid(row=1, column=0, sticky="nsew", padx=5, pady=5)
            log_box.configure(state="disabled")
            self.log_boxes.append(log_box)

        bottom = ctk.CTkFrame(self)
        bottom.grid(row=1, column=1, sticky="ew", padx=(0, 10), pady=(0, 10))
        bottom.grid_columnconfigure(0, weight=1)
        self.progress = ctk.CTkProgressBar(bottom)
        self.progress.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.progress.set(0)
        self.status_label = ctk.CTkLabel(bottom, text="Ready", font=("Arial", 10))
        self.status_label.grid(row=0, column=1, sticky="e")

    def toggle_analysis_fields(self):
        pass

    def browse_folder(self):
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder: self.folder_entry.delete(0, "end"); self.folder_entry.insert(0, folder)

    def extract_players_from_html(self):
        """Parses the HTML content from the input box and populates the preview list."""
        html_content = self.html_input_box.get("1.0", "end").strip()
        if not html_content:
            messagebox.showwarning("Warning", "Please paste the HTML snippet first.")
            return

        self.extracted_data = []
        # Clear preview frame
        for widget in self.preview_frame.winfo_children():
            widget.destroy()

        try:
            soup = BeautifulSoup(html_content, 'html.parser')
            projections = soup.find_all('li', id='test-projection-li')

            if not projections:
                ctk.CTkLabel(self.preview_frame, text="No projections found in HTML.", text_color="red").pack(pady=10)
                self.start_btn.configure(state="disabled")
                return

            for i, proj in enumerate(projections):
                # 1. Name
                name_tag = proj.find(id='test-player-name')
                player_name = name_tag.get_text(strip=True) if name_tag else "Unknown"

                # 2. Team
                team_tag = proj.find(id='test-team-position')
                team_raw = team_tag.get_text(strip=True) if team_tag else "Unknown"
                
                if '-' in team_raw:
                    team_name = team_raw.split('-')[0].strip()
                else:
                    team_name = team_raw

                # 3. Prop Value
                value_tag = proj.find('div', class_='heading-md')
                prop_value = value_tag.get_text(strip=True) if value_tag else "0"

                self.extracted_data.append((player_name, prop_value, team_name))

                # Display in preview
                row_f = ctk.CTkFrame(self.preview_frame, fg_color="transparent")
                row_f.pack(fill="x", pady=1)
                ctk.CTkLabel(row_f, text=player_name, font=("Arial", 11)).pack(side="left", padx=5)
                
                right_info = ctk.CTkFrame(row_f, fg_color="transparent")
                right_info.pack(side="right", padx=5)
                
                ctk.CTkLabel(right_info, text=f"[{team_name}]", font=("Arial", 10), text_color="lightblue").pack(side="left", padx=5)
                ctk.CTkLabel(right_info, text=prop_value, font=("Arial", 11, "bold"), text_color="orange").pack(side="right", padx=5)

            self.log(f"Successfully extracted {len(self.extracted_data)} players from HTML.", 0)
            self.start_btn.configure(state="normal")

        except Exception as e:
            messagebox.showerror("Error", f"An error occurred during parsing:\n{e}")
            self.log(f"Error parsing HTML: {e}", 0)

    def analyze_existing_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if not file_path: return
        dialog = ctk.CTkInputDialog(text="Enter Prop Line for this file:", title="Prop Line")
        prop_line_str = dialog.get_input()
        if not prop_line_str: return
        try:
            filename = os.path.basename(file_path)
            player_name_guess = filename.split('_stats')[0] if '_stats' in filename else filename.split('.')[0]
            self.log(f"--- Manual Analysis Started ---", 0); self.log(f"File: {filename}", 0); self.log(f"Player: {player_name_guess}", 0)
            def run_manual():
                try:
                    perform_post_scrape_analysis(file_path, player_name_guess, prop_line_str, lambda msg: self.log(msg, 0))
                    self.log("Manual Analysis Complete.", 0)
                except Exception as e: self.log(f"Error: {e}", 0)
            threading.Thread(target=run_manual, daemon=True).start()
        except Exception as e: messagebox.showerror("Error", str(e))

    def start_scrape(self):
        # Use extracted data instead of entry fields
        if not self.extracted_data:
            messagebox.showerror("Error", "No players extracted. Please paste HTML and click Extract first."); return
        
        player_data = []
        analysis_on = bool(self.analysis_switch.get())
        
        for name, prop_val, team in self.extracted_data:
            name = name.strip()
            if name:
                if analysis_on:
                    if not prop_val: 
                        # Fallback if extraction failed for some reason
                        prop_val = "0" 
                    try: float(prop_val) 
                    except ValueError: 
                        self.log(f"Skipping {name}: Invalid prop '{prop_val}'", 0)
                        continue
                player_data.append((name, prop_val if analysis_on else None, team))

        if not player_data: messagebox.showerror("Error", "No valid player data to process."); return
        folder = self.folder_entry.get().strip()
        if not folder or not os.path.isdir(folder): messagebox.showerror("Error", "Please select a valid output folder"); return

        self.start_btn.configure(state="disabled"); self.analyze_existing_btn.configure(state="disabled"); self.extract_btn.configure(state="disabled")
        is_headless = bool(self.headless_switch.get()); self.num_matches = int(self.matches_combo.get())

        for box in self.log_boxes: box.configure(state="normal"); box.delete("1.0", "end"); box.configure(state="disabled")
        for btn in self.stop_btns + self.restart_btns: btn.configure(state="disabled")
        self.progress.set(0); self.status_label.configure(text="Starting...")

        self.worker_threads = [None, None, None]
        self.worker_stop_events = [threading.Event(), threading.Event(), threading.Event()]
        self.player_queue = queue.Queue()
        thread = threading.Thread(target=run, args=(self, player_data, folder, self.log, self.num_matches, is_headless), daemon=True)
        thread.start()

    def launch_worker(self, worker_id):
        if not (0 <= worker_id <= 2): return
        self.worker_stop_events[worker_id].clear()
        t = threading.Thread(target=process_player_queue, args=(self, self.player_queue, self.folder_path, self.log, self.num_matches, self.progress_data, self.progress_lock, self.worker_stop_events[worker_id], worker_id, self.is_headless), name=f"Worker-{worker_id+1}", daemon=True)
        self.worker_threads[worker_id] = t; t.start()
        self.stop_btns[worker_id].configure(state="normal"); self.restart_btns[worker_id].configure(state="disabled")
        self.log(f"Worker {worker_id+1} launched.", worker_id)

    def stop_worker(self, worker_id):
        if not (0 <= worker_id <= 2): return
        self.log(f"Stopping Worker {worker_id+1}...", worker_id)
        self.worker_stop_events[worker_id].set()
        self.stop_btns[worker_id].configure(state="disabled"); self.restart_btns[worker_id].configure(text="Stopping...", state="disabled")

    def restart_worker(self, worker_id):
        if not (0 <= worker_id <= 2): return
        if self.worker_threads[worker_id] and self.worker_threads[worker_id].is_alive(): return
        if self.player_queue.empty(): return
        self.log(f"Restarting Worker {worker_id+1}...", worker_id); self.launch_worker(worker_id)

    def on_worker_stopped(self, worker_id):
        if not (0 <= worker_id <= 2): return
        self.log(f"Worker {worker_id+1} stopped.", worker_id)
        self.stop_btns[worker_id].configure(state="disabled")
        self.worker_threads[worker_id] = None
        if not self.player_queue.empty(): self.restart_btns[worker_id].configure(text="Restart", state="normal")
        else: self.restart_btns[worker_id].configure(text="Restart", state="disabled")

    def monitor_workers(self):
        all_workers_done = all(t is None or not t.is_alive() for t in self.worker_threads)
        if self.player_queue and self.player_queue.empty() and all_workers_done:
            self.start_btn.configure(state="normal"); self.analyze_existing_btn.configure(state="normal"); self.extract_btn.configure(state="normal")
            self.status_label.configure(text="Complete!"); self.log("✓ ALL TASKS COMPLETE", 0)
        else: self.after(1000, self.monitor_workers)

    def log(self, message, worker_id=0):
        if "Progress:" in message: self.after(0, lambda: self._update_progress(message))
        target_box = self.log_boxes[worker_id] if worker_id < len(self.log_boxes) else self.log_boxes[0]
        self.after(0, lambda: self._log(str(message), target_box))

    def _update_progress(self, message):
        try: pct = int(message.split("Progress: ")[1].split("%")[0]); self.progress.set(pct / 100); self.status_label.configure(text=message.split("Progress: ")[1].strip())
        except: pass

    def _log(self, message, target_box):
        try: target_box.configure(state="normal"); target_box.insert("end", message + "\n"); target_box.see("end"); target_box.configure(state="disabled")
        except: print(message)

def main():
    """Main entry point for the application."""
    app = UI()
    app.mainloop()

if __name__ == "__main__":
    main()
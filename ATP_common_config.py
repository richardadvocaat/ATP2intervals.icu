import logging
import pandas as pd
import requests
from requests.auth import HTTPBasicAuth
import time as time_module
from datetime import datetime, timedelta
import xlwings as xw
import time
import random
from functools import wraps
import os


logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# --- Configuration ---
athlete_TLA = "TLA"  # Three letter Acronym of athlete.
ATP_year = "YYYY"    # Year of the ATP
parse_delay = .00
coach_name = "CozyCoach"

ATP_sheet_name = "ATP_Data"
ATP_sheet_Conditions = "ATP_Conditions"
ATP_file_path = rf"C:\TEMP\{athlete_TLA}\ATP2intervals_{athlete_TLA}_{ATP_year}.xlsm"
ATP_loadcheck_sheet_name = "WTL"  # "Weekly Type Loads"
ATP_loadcheck_compare_sheet_name = "WLC"  # "Weekly Load Compare"
ATP_loadcheck_file_path = ATP_file_path   # Now writing directly to the macro file!

compliance_treshold = 0.3
note_underline_ATP = f"\n---\n *made with the {os.path.basename(__file__)} script / From coach {coach_name}*"
note_underline_FEEDBACK = f"\n---\n *made with the {os.path.basename(__file__)} script / From coach {coach_name}*"
note_underline_PERIOD = f"\n---\n *made with the {os.path.basename(__file__)} script / From coach {coach_name}*"
note_name_prefix_ATP = "Weekly training and focus summary of your ATP"
note_name_PERIOD = 'Period:'
note_name_template_FEEDBACK = "Weekly feedback about your trainingload in week {last_week}"

change_whole_range = True  # Control whether to change the whole range or only upcoming targets

def read_user_data(ATP_file_path, sheet_name="User_Data"):
    df = pd.read_excel(ATP_file_path, sheet_name=sheet_name)
    user_data = df.set_index('Key').to_dict()['Value']
    return user_data

def parse_atp_date(date_str):
    for fmt in ("%d-%m-%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(date_str), fmt)
        except ValueError:
            continue
    raise ValueError(f"Date '{date_str}' is not in a recognized format.")

def read_ATP_period(ATP_file_path, sheet_name=ATP_sheet_Conditions):
    df_cond = pd.read_excel(ATP_file_path, sheet_name=sheet_name, usecols="B:C")
    cond_dict = dict(zip(df_cond.iloc[:, 0], df_cond.iloc[:, 1]))
    start_date = parse_atp_date(cond_dict.get("Start_ATP"))
    end_date = parse_atp_date(cond_dict.get("End_ATP"))
    return (
        start_date.strftime("%Y-%m-%dT00:00:00"),
        end_date.strftime("%Y-%m-%dT00:00:00"),
    )

user_data = read_user_data(ATP_file_path)
api_key = user_data.get('API_KEY', "yourapikey")
username = user_data.get('USERNAME', "API_KEY")
athlete_id = user_data.get('ATHLETE_ID', "athleteid")
unit_preference = user_data.get('DISTANCE_SYSTEM', "metric")
note_color_ATP = user_data.get('NOTE_ATP_COLOR', "red")
note_color_FEEDBACK = user_data.get('NOTE_FEEDBACK_COLOR', "blue")
do_at_rest = user_data.get('Do_At_Rest', "Do nothing!")

url_base = f"https://intervals.icu/api/v1/athlete/{athlete_id}"
url_profile = f"{url_base}/profile"
url_activities = f"{url_base}/activities"
API_headers = {"Content-Type": "application/json"}

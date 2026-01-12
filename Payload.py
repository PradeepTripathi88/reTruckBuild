import pandas as pd
import json
import os
import requests
import xlwings as xl
from datetime import datetime

# local imports
# import main

API_URL = "http://18.188.167.92/customapi/workbench/Workbench-Multiprocessing/process-pus"  # <---- CALLING FASTAPI ENDPOINT


def get_Authorization_Key(username, password):
    login_url = "https://pre.candsapp.com/auth/api/login_check"
    payload = {
        "username": username,
        "password": password
    }

    login_response = requests.post(login_url, json=payload)

    if login_response.status_code == 200:
        return login_response.json()['token']
    else:
        return "Incorrect user name and password"


def get_AWS_Authorization_Key(username, password):
    login_url = "http://18.188.167.92:8082/api/v1/auth/login"
    payload = {
        "email": username,
        "password": password
    }

    login_response = requests.post(login_url, json=payload)

    if login_response.status_code == 200:
        return login_response.json()['token']
    else:
        return "Incorrect user name and password"


def process_all_suppliers(user, password, aws_user, aws_password):
    """
    Reads Excel -> builds payload -> calls FastAPI endpoint -> writes output back to Excel.
    """

    macro_path = r"C:\Shares\Global SCORE Template\Workbench UAT 3.0.781.xlsb"

    if not os.path.exists(macro_path):
        print(f"[ERROR] File not found: {macro_path}")
        return

    print(f"[INFO] Reading Excel data from: {macro_path}")

    # ---------------------------------------------------------
    # 1) Generate shared token
    # ---------------------------------------------------------
    try:
        shared_token1 = get_Authorization_Key(user, password)
        shared_token2 = get_AWS_Authorization_Key(aws_user, aws_password)

    except Exception as e:
        return f"Token generation failed: {e}"

    # ---------------------------------------------------------
    # 2) Build Input Payload
    # ---------------------------------------------------------
    try:
        inp_payload = {}

        # Static Data
        inp_static_data = pd.read_excel(macro_path, sheet_name="Static Data", engine="pyxlsb")
        inp_payload['inp_static_data'] = json.loads(inp_static_data.to_json(orient='records'))

        # Json Settings
        inp_json_setting = pd.read_excel(macro_path, sheet_name="Json Settings", engine="pyxlsb")
        inp_payload['inp_json_setting'] = json.loads(inp_json_setting.to_json(orient='records'))

        # Template Prefix
        inp_template_prefix = pd.read_excel(macro_path, sheet_name="Template Prefix", engine="pyxlsb")
        inp_payload['inp_template_prefix'] = json.loads(inp_template_prefix.to_json(orient='records'))

        # Flags
        inp_payload['inp_include_full_truck'] = True
        inp_payload['inp_token1'] = shared_token1
        inp_payload['inp_token2'] = shared_token2


    except Exception as e:
        print(f"[ERROR] Failed to prepare input payload: {e}")
        return

    # ---------------------------------------------------------
    # 3) CALL FASTAPI ENDPOINT (instead of local python call)
    # ---------------------------------------------------------
    try:
        print("[INFO] Calling FastAPI endpoint...")
        '''
        input_payload = json.dumps(inp_payload, indent=2)
        response = main.process_pus_and_send_to_score(input_payload)

        '''
        response = requests.post(
            API_URL,
            json=inp_payload

        )

        if response.status_code != 200:
            print("[ERROR] API returned:", response.status_code, response.text)
            return

        #data = json.loads(response.body.decode())
        data = response.json()
        if hasattr(response, "body"):
            data = json.loads(response.body.decode())

        else:
            print(response)


    except Exception as e:
        print(f"[ERROR] Failed calling FastAPI API: {e}")
        return e

    # ---------------------------------------------------------
    # 4) Write Data back to Excel
    # ---------------------------------------------------------
    try:
        wb = xl.Book(macro_path)

        # --- Periods ---
        out_period = pd.DataFrame(data['period_data'])
        sheet = wb.sheets["Periods"]
        sheet.range("A1").value = out_period.columns.tolist()
        sheet.range("A2").value = out_period.values.tolist()

        # --- DBA ---
        out_dba = pd.DataFrame(data['dba'])
        sheet = wb.sheets["DBA"]
        sheet.range("A1").value = out_dba.columns.tolist()
        sheet.range("A2").value = out_dba.values.tolist()

        # --- Data Spread ---
        out_data_spread = pd.DataFrame(data['data_spread'])
        sheet = wb.sheets["Data_Spread"]
        sheet.range("A1").value = out_data_spread.columns.tolist()
        sheet.range("A2").value = out_data_spread.values.tolist()

        # --- Sequence ---
        out_sequence = pd.DataFrame(data['sequence'])
        sheet = wb.sheets["Sequence"]
        sheet.range("A1").value = out_sequence.columns.tolist()
        sheet.range("A2").value = out_sequence.values.tolist()

        # --- Sequence Pallets ---
        out_sequence_pallet = pd.DataFrame(data['sequence_pallet'])
        sheet = wb.sheets["Sequenced Pallets"]
        sheet.range("X5").value = out_sequence_pallet.columns.tolist()
        sheet.range("X6").value = out_sequence_pallet.values.tolist()

        # --- Truck Build ---
        out_final_tb = pd.DataFrame(data['final_tb'])
        sheet = wb.sheets["Truck Build"]
        sheet.range("I4").value = out_final_tb.columns.tolist()
        sheet.range("I5").value = out_final_tb.values.tolist()

        # --- Sheets Insert ---
        out_sheet_insert = pd.DataFrame(data['sheets_insert'])
        sheet = wb.sheets["Sheets Insert"]
        sheet.range("A1").value = out_sheet_insert.columns.tolist()
        sheet.range("A2").value = out_sheet_insert.values.tolist()

        # --- Log ---
        out_status = pd.DataFrame(data['status'])
        sheet = wb.sheets["Log"]
        sheet.range("A1").value = out_status.columns.tolist()
        sheet.range("A2").value = out_status.values.tolist()

        print("[INFO] Excel updated successfully.")

    except Exception as e:
        print(f"[ERROR] Failed writing data to Excel: {e}")


# ---------------------------------------------------------------------
# Run manually for testing
# ---------------------------------------------------------------------
if __name__ == "__main__":
    print(f"[INFO] Test started at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    process_all_suppliers('pradeep.tripathi', 'pradeeptripathi2024', 'david.mccarthy@candspoc.com', 'root')
    print(f"[INFO] Test completed at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

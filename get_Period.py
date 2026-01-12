import requests
import pandas as pd
# import json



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

def get_payload(input_payload):
    # C-Payload generation --Completed
    # Load Excel into DataFrame
    #read_payload = json.loads(input_payload)
    read_payload = input_payload

    df = pd.DataFrame(read_payload['inp_json_setting'])
    sd = pd.DataFrame(read_payload['inp_static_data'])

    # Prepare constants and string parts
    qt = '"'
    root_close = "]"
    node_open = "    {"
    close_node = "    }"
    leaf_space = "        "
    h = ["site", "po", "line"]

    jStr = "\n" + node_open + "\n"

    # Header generation (rows 2 to 16 = index 1 to 15)
    df = df.reset_index(drop=True)
    for i, row in df.iterrows():
        var_type = str(df.loc[i, "datatype"]).strip()
        key = df.loc[i, "header"]
        value = "" if pd.isna(df.loc[i, "value"]) else str(df.loc[i, "value"])  # df.loc[i, "value"]

        if var_type == "int":
            jStr += f"{leaf_space}{qt}{key}{qt}: {value},\n"

        elif var_type == "boolean":
            # normalize value
            if str(value).lower() in ["0", "false"]:
                bool_str = "false"
            elif str(value).lower() in ["1", "true"]:
                bool_str = "true"
            else:
                bool_str = str(value).lower()
            jStr += f"{leaf_space}{qt}{key}{qt}: {bool_str},\n"
            #jStr += f"{leaf_space}{qt}{key}{qt}: {str(value).lower()},\n"

        else:
            jStr += f"{leaf_space}{qt}{key}{qt}: {qt}{value}{qt},\n"

    # Start of RequestPoLin
    jStr += f'{leaf_space}{qt}RequestPoLin{qt}: [\n'
    jStr += node_open + "\n"

    # Find rows where column "D" == "Y"
    # Build JSON entries from those rows (start from row 3 = index 2)
    sd = sd.reset_index(drop=True)
    for i, row in sd.iterrows():  # range(2, end_row + 1):
        po_val = sd.loc[i, "PO"]
        line_val = sd.loc[i, "PO_Line_Item"]

        jStr += f"{leaf_space * 2}{qt}{h[1]}{qt}: {qt}{po_val}{qt},\n"
        jStr += f"{leaf_space * 2}{qt}{h[2]}{qt}: {line_val}\n"

        if i == len(sd) - 1:
            jStr += close_node + "\n"
            jStr += root_close
        else:
            jStr += close_node + ",\n"
            jStr += node_open + "\n"

    # Close final object
    jStr += "\n}"

    payload = jStr
    return payload

def get_period_data(token, payload, route):
    # Prepare request
    api_url = "https://pre.candsapp.com/sheet/api/periodsprogv2"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }

    response = requests.post(api_url, headers=headers, data=payload)
    df_final = pd.DataFrame()

    if response.status_code == 200:
        res = response.json()
        df_meta = pd.DataFrame(res)

        if not df_meta.empty:
            file_path = df_meta['filePath'][1]
            total_pages = df_meta['pages'][1]
            flattened_data = []

            for i in range(total_pages):
                page_url = f"{api_url}?ui={file_path}&page={i}"
                page_resp = requests.post(page_url, headers=headers, data=payload)

                if page_resp.status_code == 200:
                    entries = page_resp.json()
                    if "data" in entries:
                        for entry in entries["data"]:
                            head = {f"{k}_head": v for k, v in sorted(entry["head"].items())}
                            past_due = {f"{k}_pastDue": v for k, v in entry["pastDue"].items()}
                            rows = [{**period, **past_due, **head} for period in entry["periods"]]
                            flattened_data.extend(rows)

            if flattened_data:
                df_final = pd.DataFrame(flattened_data)
                # Drop unnecessary columns
                cols_to_drop = [
                    'rnpus', 'rntemp', 'rnpus_pastDue', 'rntemp_pastDue',
                    'so_head', 'soLine_head', 'soReleaseID_head', 'truckTemplate_head'
                ]
                df_final.drop(columns=[c for c in cols_to_drop if c in df_final.columns], inplace=True)
                if isinstance(df_final, pd.DataFrame):
                    df_final['Route_holder'] = route

                return df_final

        else:
            return "Failed - No data from API"

    else:
        return f"Failed - {response.text}"



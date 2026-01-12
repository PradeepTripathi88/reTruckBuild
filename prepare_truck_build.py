import pandas as pd
import numpy as np
import datetime as dt
import math
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from datetime import datetime, timedelta
import os
import json
import requests


## Truck build
base_path = "C:\Shares\Global SCORE Template"
start_time = dt.datetime.now()
username = os.environ.get("USERNAME")

#wb1 = xw.Book.caller()
wb_name = "Workbench UAT 3.0.778.xlsb" #wb1.name
macro_path = os.path.join(base_path, wb_name)


def convert_excel_time_to_str(x):
    if pd.isna(x):
        return None

    if isinstance(x, float) or isinstance(x, int):
        # Excel float time like 0.25 → '06:00'
        total_seconds = round(x * 86400)  # 86400 seconds in a day
        time_obj = (datetime.min + timedelta(seconds=total_seconds)).time()
        return time_obj.strftime('%H:%M')

    x_str = str(x).strip()

    if ':' in x_str:
        # Already in HH:MM format (e.g. '02:00')
        return x_str

    if x_str.isdigit():
        # Normalize to 4 digits: '200' → '0200', '0200' → '0200'
        x_str = x_str.zfill(4)
        return f"{x_str[:2]}:{x_str[2:]}"

    # Fallback: try parsing
    try:
        return pd.to_datetime(x_str).strftime('%H:%M')

    except:
        return x_str  # Return as-is if unrecognized


def parse_time(t):
    try:
        t_str = str(t).strip().zfill(4)
        if not t_str.isdigit():
            return datetime.strptime("0000", "%H%M").time()
        if len(t_str) == 6:
            t_str = t_str[:3] + ":" + t_str[-2:]
        else:
            t_str = t_str[:2] + ":" + t_str[-2:]
        return datetime.strptime(t_str.zfill(5), "%H:%M").time()
    except Exception:
        return datetime.strptime("0000", "%H%M").time()


def trunc(number, digits=0):
    if number is None or math.isnan(number):
        return float('nan')
    factor = 10 ** digits
    return int(number * factor) / factor


def convert_excel_date(serial):
    return (datetime(1899, 12, 30) + timedelta(days=serial)).strftime('%Y-%m-%d')


def convert_excel_date1(excel_date):
    if pd.isna(excel_date):
        return pd.NaT
    elif isinstance(excel_date, (datetime, pd.Timestamp)):
        return excel_date
    elif np.issubdtype(type(excel_date), np.number):
        # Excel's epoch starts on 1899-12-30
        return datetime(1899, 12, 30) + timedelta(days=int(excel_date))
    raise ValueError(f"Unsupported date format: {type(excel_date)}")


def apply_formula_optimized(truck_build, idx, static_data, template_name, full_refresh=True):
    def quantize_up(val):
        return float(Decimal(float(val)).quantize(0, rounding=ROUND_UP))
    #print(idx)
    row = truck_build.loc[idx]
    prev = truck_build.loc[idx - 1] if idx > 0 else None
    col_fill = row['Column Fill']
    cols_per_row = row['Cols/Row']
    rows_per_truck = row['Rows/Truck']

    if idx == 0:
        cum_col_fill = col_fill
        column_num = quantize_up(cum_col_fill)
        cum_row_fill = col_fill / cols_per_row
        row_num = quantize_up(cum_row_fill)
        cum_truck_fill = cum_row_fill / rows_per_truck
        truck_row_num = row_num
        truck_num = quantize_up(cum_truck_fill)
    else:
        prev_col = prev['Cum Col Fill']
        cum_col_fill = col_fill if prev_col + col_fill > 1 else prev_col + col_fill
        column_num = prev['Column #'] + 1 if prev_col == 1 or cum_col_fill < prev_col else prev['Column #']
        cum_row_fill = prev['Cum Row Fill'] + col_fill / cols_per_row if prev['Column #'] == column_num or prev['Cum Row Fill'] + col_fill / cols_per_row <= 1 or prev['Cum Row Fill'] < 0.99999 else col_fill/cols_per_row
        row_num = prev['Row #'] if cum_row_fill > prev['Cum Row Fill'] else prev['Row #'] + 1

        if row_num == prev['Row #']:
            cum_truck_fill = (cum_row_fill - prev['Cum Row Fill']) / rows_per_truck + prev['Cum Truck Fill']
        else:
            new_fill = cum_row_fill / rows_per_truck + prev['Cum Truck Fill']
            cum_truck_fill = quantize_up(prev['Cum Truck Fill']) + cum_row_fill / rows_per_truck \
                if quantize_up(prev['Cum Truck Fill']) < quantize_up(new_fill) else trunc(new_fill, 4)

        truck_num = quantize_up(cum_truck_fill)
        #truck_row_num = prev['Truck Row #'] + 1 if row_num != prev['Row #'] and prev['Truck #'] == truck_num else 1
        truck_row_num = prev['Truck Row #'] if row_num == prev['Row #'] else prev['Truck Row #'] + 1 if prev['Truck #'] == truck_num else 1

    total_columns = rows_per_truck * cols_per_row
    truck_col_num = total_columns if column_num % total_columns == 0 else column_num % total_columns
    truck_fill = 1 if round(cum_truck_fill, 4) % 1 == 0 else cum_truck_fill % 1

    if full_refresh:
        truck_date = truck_build.loc[truck_build['Truck #'] == truck_num, 'dateEnd'].min()
        #print(truck_build.loc[truck_build['Truck #'] == truck_num, 'dateEnd'])
    else:
        truck_date = row.get('Truck Date', pd.NaT)

    if idx == 0:
        truck_of_day = 1
    else:
        truck_of_day = (
            prev['Truck of the day'] + 1 if prev['Truck #'] != truck_num and prev['Truck Date'] == truck_date
            else (1 if prev['Truck Date'] != truck_date else prev['Truck of the day'])
        )

    next_cum_col = truck_build.at[idx + 1, 'Cum Col Fill'] if idx < truck_build.index[-1] else -1
    col_fill2 = 0 if next_cum_col > cum_col_fill else cum_col_fill
    col_num2 = 1 if col_fill2 else 0
    total_cols = total_columns if col_num2 else 0

    po = row['Item']
    daily_priority = static_data.at[po, 'Daily Truck Priority'] if po in static_data.index else np.nan
    grouping = static_data.at[po, 'Truck Grouping'] if po in static_data.index else np.nan
    pull_ahead = static_data.at[po, 'Pull Ahead Allowed'] if po in static_data.index else np.nan
    truck_day2 = static_data.at[po, 'Truck of the day'] if po in static_data.index else np.nan

    # Bulk update using at
    updates = {
        'Cum Col Fill': cum_col_fill,
        'Column #': column_num,
        'Cum Row Fill': cum_row_fill,
        'Row #': row_num,
        'Cum Truck Fill': cum_truck_fill,
        'Truck Row #': truck_row_num,
        'Truck #': truck_num,
        'Truck Col #': truck_col_num,
        'Truck Fill': truck_fill,
        'Column Fill2': col_fill2,
        'Column #2': col_num2,
        'Total Columns': total_cols,
        'Include PUS': "No",
        'Load Type': np.nan,
        'Daily Truck Priority': daily_priority,
        'Truck Grouping': grouping,
        'Pull Ahead Allowed': pull_ahead,
        'Truck of the day 2': truck_day2,
        'Departure Date': np.nan
    }

    for key, val in updates.items():
        truck_build.at[idx, key] = val

    if full_refresh:
        truck_date = truck_build.loc[truck_build['Truck #'] == truck_num, 'dateEnd'].min()
        #print(truck_build.loc[truck_build['Truck #'] == truck_num, 'dateEnd'])
    else:
        truck_date = row.get('Truck Date', pd.NaT)

    if idx == 0:
        truck_of_day = 1
    else:
        truck_of_day = (
            prev['Truck of the day'] + 1 if prev['Truck #'] != truck_num and prev['Truck Date'] == truck_date
            else (1 if prev['Truck Date'] != truck_date else prev['Truck of the day'])
        )

    if full_refresh:
        #print(truck_date)
        date = truck_date if pd.notnull(truck_date) else datetime.today()
        date = convert_excel_date1(date)
        adjusted_time = datetime.now() - timedelta(hours=5, minutes=30)
        pus_name = f"{template_name}-{str(date.year)[-1]}{date.strftime('%m%d')}" \
                   f"{chr(64 + int(truck_of_day))}{adjusted_time.strftime('%d%H')}"
    else:
        pus_name = row.get('PUS Name', '')

    # Bulk update using at
    updates2 = {
        'Truck Date': truck_date,
        'Truck of the day': truck_of_day,
        'PUS Name': pus_name

    }

    for key, val in updates2.items():
        truck_build.at[idx, key] = val

    return truck_build

# Truck_Build_Sort_By_TruckGroup
def Truck_Build_Sort_By_TruckGroup(truck_build, static_data, template_name):
    curTruckGroup = None;
    pullAhead = None;
    curTruckOfDay = None;
    TruckGroup = []

    tb_help = truck_build.copy()
    tb_exception = pd.DataFrame(columns=tb_help.columns)
    tb_exception = tb_exception.astype(tb_help.dtypes.to_dict())

    tb = pd.DataFrame(columns=tb_help.columns)
    tb = tb.astype(tb_help.dtypes.to_dict())

    # loop on tb_help row
    for idx, row in tb_help.iterrows():

        # tb.loc[idx]=row
        tb = pd.concat([tb, pd.DataFrame([row])], ignore_index=False)
        tb = apply_formula_optimized(tb, len(tb) - 1, static_data, template_name, True)

        # Actual logic
        curSeqDate = tb.at[idx, 'dateEnd'];
        curTruck = tb.at[idx, 'Truck #'];
        curGroup = tb.at[idx, 'Truck Grouping']

        if curTruckGroup == None:
            if idx == 0:
                curTruckGroup = tb.at[idx, 'Truck Grouping']
            else:
                curTruckGroup = tb.at[idx - 1, 'Truck Grouping']

        pullAhead = tb.at[idx, 'Pull Ahead Allowed']  # shTruckBuild.Range("AP" & lRow).Value
        curTruckOfDay = tb.at[idx, 'Truck of the day']  # shTruckBuild.Range("AC" & lRow).Value

        # print("dateEnd:", str(curSeqDate),
        #       "Truck #:", str(curTruck),
        #       "Truck Grouping:", str(curGroup),
        #       "Truck Grouping -1:", str(curTruckGroup),
        #       "Pull Ahead Allowed:", str(pullAhead),
        #       "curTruckOfDay:", str(curTruckOfDay))

        # Previous row value
        if idx == 0:
            # shTruckBuild.Range("K5").Value, #shTruckBuild.Range("AF5").Value, #shTruckBuild.Range("AB5").Value
            preSeqDate = tb.at[idx, 'dateEnd'];
            preTruckDate = tb.at[idx, 'Truck Date'];
            preTruck = tb.at[idx, 'Truck #']  # shTruckBuild.Range("AB5").Value

        else:
            # shTruckBuild.Range("K" & lRow - 1).Value, #shTruckBuild.Range("AF" & lRow - 1).Value, #shTruckBuild.Range("AB" & lRow - 1).Value
            preSeqDate = tb.at[idx - 1, 'dateEnd'];
            preTruckDate = tb.at[idx - 1, 'Truck Date'];
            preTruck = tb.at[idx - 1, 'Truck #']

            # Current truck Start Date
        if idx == 0:
            curTruckStartDate = tb.at[idx, 'dateEnd']  # shTruckBuild.Range("K5").Value

        elif curTruck > preTruck:
            # Application.WorksheetFunction.Min(shHelp.Range("K5:K" & shHelp.Cells(Rows.count, "K").End(xlUp).row))
            # Application.WorksheetFunction.Min(shException.Range("K5:K" & shException.Cells(Rows.count, "K").End(xlUp).row))
            minDateHelping = tb_help['dateEnd'].min();
            minDateExcep = tb_exception['dateEnd'].min()
            if minDateHelping < minDateExcep:
                curTruckDate = minDateHelping
            else:
                curTruckDate = minDateExcep

            curTruckStartDate = tb.at[idx, 'dateEnd']  # shTruckBuild.Range("K" & lRow).Value

            TruckGroup.clear

        # Check the valid line and moving to truck build
        if idx == 0:
            # Clear helping row
            tb_help.loc[idx] = np.nan  # shHelp.Range("I" & i & ":AQ" & i).Clear
            if len(TruckGroup) == 0 and curGroup != "":
                TruckGroup.append(curGroup)

        elif pullAhead == "Yes" and curTruck == preTruck:
            #print('pullAhead == "Yes" and curTruck == preTruck')
            if TruckGroup[0] is None or curGroup == "" or TruckGroup[0] == curGroup:
                # Clear helping row
                tb_help.loc[idx] = np.nan  # shHelp.Range("I" & i & ":AQ" & i).Clear
                if len(TruckGroup) == 0 and curGroup != "":
                    TruckGroup.append(curGroup)

            else:
                # Park for excpetion
                tb_exception.loc[len(tb_exception)] = tb_help.loc[
                    idx]  # shHelp.Range("I" & i & ":AQ" & i).Copy shException.Range("I" & ExLRow)
                # Clear helping row
                tb_help.loc[idx] = np.nan  # shHelp.Range("I" & i & ":AQ" & i).Clear
                # if len(tb)>1:
                # tb.drop(tb.index[-1], inplace=True) #shTruckBuild.Range("I" & lRow & ":AQ" & lRow).ClearContents
                #print("check 1")

        elif pullAhead == "No" and curTruck == preTruck:
            #print('pullAhead == "No" and curTruck == preTruck')
            if curSeqDate == curTruckStartDate and (TruckGroup[0] == "" or TruckGroup[0] == curGroup):
                # 'Clear helping row
                tb_help.loc[idx] = np.nan  # shHelp.Range("I" & i & ":AQ" & i).Clear
                if len(TruckGroup) == 0 and curGroup != "":
                    TruckGroup.append(curGroup)

                else:
                    # Park for excpetion
                    # ExLRow = shException.Cells(Rows.count, "I").End(xlUp).row + 1
                    # shHelp.Range("I" & i & ":AQ" & i).Copy shException.Range("I" & ExLRow)
                    tb_exception.loc[len(tb_exception)] = tb_help.loc[idx]
                    # Clear helping row
                    tb_help.loc[idx] = np.nan  # shHelp.Range("I" & i & ":AQ" & i).Clear
                    # if idx in tb.index:
                    # tb.drop(idx, inplace=True) #shTruckBuild.Range("I" & lRow & ":AQ" & lRow).ClearContents

        elif pullAhead == "No" and curTruck == preTruck and curTruckDate == curTruckStartDate and (
                len(TruckGroup) == 0 or TruckGroup[0] == curGroup):
            #print(
            #    'pullAhead == "No" and curTruck == preTruck and curTruckDate == curTruckStartDate and (len(TruckGroup) == 0 or TruckGroup[0] == curGroup)')
            # 'Clear helping row
            tb_help.loc[idx] = np.nan  # shHelp.Range("I" & i & ":AQ" & i).Clear
            if len(TruckGroup) == 0 and curGroup != "":
                TruckGroup[1] = curGroup

        elif curTruck > preTruck:
            #print('curTruck > preTruck')
            # 'TruckStartRow
            truckStartRow = idx

            # 'Check Eception line and move to turck build
            ExLRow = len(tb_exception)
            #print(ExLRow)

            if ExLRow == 0:
                #print('ExLRow == 0')
                tb_help.loc[idx] = np.nan  # shHelp.Range("I" & i & ":AQ" & i).Clear
                if len(TruckGroup) == 0 and curGroup != "":
                    TruckGroup.append(curGroup)

            elif ExLRow > 0:
                #print('ExLRow > 0')
                changeTruckNumberForcefully = True
                # 'Loop on exception line
                TruckGroup.clear  # Erase TruckGroup
                for Ex in range(0, ExLRow - 1):
                    # 'check if exception line will fit in curret truck
                    # if shException.Range("K" & Ex).Value <> "" And (shException.Range("K" & Ex).Value <= curTruckStartDate Or pullAhead = "Yes") And (TruckGroup(1) = "" Or TruckGroup(1) = shException.Range("AO" & Ex).Value) Then
                    if tb.at[idx, 'dateEnd'] != "" and (
                            tb_exception.at[idx, 'dateEnd'] <= curTruckStartDate or pullAhead == "Yes") and (
                            len(TruckGroup) == 0 or TruckGroup[0] == tb_exception.at[idx, 'Truck Grouping']):
                        isException = True
                        # 'copy the line to truck
                        # shTruckBuild.Range("I" & lRow & ":AQ" & lRow).Value = shException.Range("I" & Ex & ":AQ" & Ex).Value
                        tb.loc[len(tb)] = tb_exception.loc[Ex]

                        # 'Change the formula
                        apply_formula_optimized(tb, idx,static_data, template_name, True)

                        if changeTruckNumberForcefully == True:
                            # shTruckBuild.Range("AB" & lRow).Value = curTruck
                            tb.at[idx, 'Truck #'] = curTruck
                            changeTruckNumberForcefully = False

                            # Current Row value
                            curSeqDate = tb.at[idx, 'dateEnd']  # shTruckBuild.Range("K" & lRow).Value
                            curTruckDate = tb.at[idx, 'Truck Date']  # shTruckBuild.Range("AF" & lRow).Value
                            curTruck = tb.at[idx, 'Truck #']  # shTruckBuild.Range("AB" & lRow).Value
                            curGroup = tb.at[idx, 'Truck Grouping']  # shTruckBuild.Range("AO" & lRow).Value
                            pullAhead = tb.at[idx, 'Pull Ahead Allowed']  # shTruckBuild.Range("AP" & lRow).Value
                            curTruckOfDay = tb.at[idx, 'Truck of the day']  # shTruckBuild.Range("AC" & lRow).Value

                            # Previous row value
                            if idx == 0:
                                preSeqDate = tb.at[idx, 'dateEnd']  # shTruckBuild.Range("K5").Value
                                preTruckDate = tb.at[idx, 'Truck Date']  # shTruckBuild.Range("AF5").Value
                                preTruck = tb.at[idx, 'Truck #']  # shTruckBuild.Range("AB5").Value

                            else:
                                preSeqDate = tb.at[idx - 1, 'dateEnd']  # shTruckBuild.Range("K" & lRow - 1).Value
                                preTruckDate = tb.at[idx - 1, 'Truck Date']  # shTruckBuild.Range("AF" & lRow - 1).Value
                                preTruck = tb.at[idx - 1, 'Truck #']  # shTruckBuild.Range("AB" & lRow - 1).Value

                            # Current truck Start Date
                            if idx == 0:
                                curTruckStartDate = tb.at[idx, 'dateEnd']  # shTruckBuild.Range("K5").Value
                            elif curTruck > preTruck:
                                curTruckStartDate = tb.at[idx, 'dateEnd']  # shTruckBuild.Range("K" & lRow).Value
                                TruckGroup.clear

                            if len(TruckGroup) == 0 and curGroup != "":
                                TruckGroup.append(curGroup)

                            # shException.Range("I" & Ex & ":AQ" & Ex).Clear
                            tb_exception.drop(Ex, inplace=True)

                if isException == True:
                    i = i - 1
                    isException = False
                else:
                    # shHelp.Range("I" & i & ":AQ" & i).Clear
                    tb_help.drop(idx, inplace=True)
                    if len(TruckGroup) == 0 and curGroup != "":
                        TruckGroup.apply(curGroup)

        if idx == 56:
            print(len(tb_exception))
            # break;

    # 'Show exception message
    i = len(tb_exception)  # shException.Cells(Rows.count, "I").End(xlUp).row
    if i >= 1:
        msg = f"There {'is' if i == 1 else 'are'} {i} line{'s' if i > 1 else ''} that have not been assigned to any truck."
        print(msg + " Please review the exception sheet before proceeding to the next step.")

    return tb, tb_exception


def get_ship_delivery_window(json_setting, token, template_pattern, template_route):
    site = json_setting.loc[json_setting['header'] == 'site', 'value'].squeeze()
    site = f"{int(site):04d}"
    route = json_setting.loc[json_setting['header'] == 'routeTo', 'value'].squeeze()
    data = {"pattern": template_pattern, "route": template_route}
    json_str = json.dumps(data)

    # Ship delivery window api
    api_url = f"http://18.188.167.92:8080/v1/sheet/genericapi?apiname=getshippatterndata&site={site}"

    HEADERS = {
        "Authorization": "Bearer " + token,
        "Content-Type": "application/json"
    }

    payload = json_str

    response = requests.post(api_url, headers=HEADERS, data=payload)
    #print(site,payload,token)
    if response.status_code == 200:
        res = response.json()
        if 'pattern' in res.keys():
            global_transit_time = res['pattern']['rteDelPattern'][0]['globalLeadTime']
            shipPattern = res['pattern']['rteDelPattern'][0]['shipPattern']
            # puWindow = res['pattern']['rteDelPattern'][0]['puWindow']
            # delivery_dict = res['pattern']['rteDelPattern'][0]['delWindow']
            # transit_dict = res['pattern']['rteDelPattern'][0]['transitTime']
            # delete the below line and enable the above 3 lines
            delivery_dict = res['pattern']['rteDelPattern'][0]['shipPattern']
            transit_dict = res['pattern']['rteDelPattern'][0]['transitTime']

        else:
            global_transit_time = "00:00"
            delivery_dict = {}
            transit_dict = {}
            error = res['errors'][0]['message']

    else:
        global_transit_time = "00:00"
        delivery_dict = {}
        transit_dict = {}
        print(f"Error {response.status_code}: {response.text}")

    return global_transit_time, delivery_dict, transit_dict


def get_truck_build(sp_raw, static_data, json_setting, template_name, token, route,template_pattern, template_route):
    static_data['Pallet_Type'] = static_data['Pallet_Type'].astype(str)
    truck_build = sp_raw[['Pallet HU ID']].drop_duplicates()
    fields = ['dateEnd', 'endtime', 'Priority', 'Pallet Type2', 'Column Fill', 'final_sequence']
    mapping_df = sp_raw.groupby('Pallet HU ID')[fields].first().reset_index()
    truck_build = truck_build.merge(mapping_df, on='Pallet HU ID', how='left')
    truck_build.rename(columns={'final_sequence': 'Item'}, inplace=True)

    truck_build['Pallet Type2'] = truck_build['Pallet Type2'].astype(str)
    fields = ['Layer_Full', 'Columns_per_Row', 'Rows_per_Truck']
    mapping_df = static_data.groupby('Pallet_Type')[fields].first().reset_index()
    mapping_df.rename(columns={'Pallet_Type': 'Pallet Type2', 'Columns_per_Row': 'Cols/Row', 'Rows_per_Truck': 'Rows/Truck'}, inplace=True)
    truck_build = truck_build.merge(mapping_df, on='Pallet Type2', how='left')

    # Sort the data from column date, time, layer/full, priority
    truck_build = truck_build.sort_values(
        by=['dateEnd', 'endtime', 'Layer_Full', 'Priority'],
        ascending=[True, True, True, True]
    ).reset_index(drop=True)

    ### Truck Build
    # Adding additional column
    truck_build[
        ['Cum Col Fill', 'Column #', 'Cum Truck Fill', 'Row #', 'Cum Truck Fill', 'Truck Row #', 'Truck #']] = 0.0
    truck_build[['PUS Range', 'PUS Start', 'Truck Date', 'Truck Time']] = np.nan
    truck_build.reset_index(inplace=True)

    # pallet_id = truck_build['Pallet HU ID'].unique()
    #truck_build = truck_build.apply(lambda row: apply_formula_optimized(row, static_data, True, 'test'), axis=1)
    for idx, row in truck_build.iterrows():
        apply_formula_optimized(truck_build, idx, static_data,template_name, True)


    # Sort the data from column date, time, layer/full, priority
    truck_build = truck_build.sort_values(
        by=['dateEnd', 'endtime', 'Daily Truck Priority'],
        ascending=[True, True, True]
    ).reset_index(drop=True)

    # re-arrage the columns
    # 'gap_1
    truck_build['gap_1'] = np.nan
    truck_build = truck_build[
        ['Item', 'Pallet HU ID', 'dateEnd', 'endtime', 'Layer_Full', 'Priority', 'Pallet Type2', 'Column Fill',
         'gap_1',
         'Cum Col Fill', 'Column #', 'Truck Col #', 'Cols/Row', 'Cum Row Fill', 'Row #', 'Truck Row #',
         'Rows/Truck',
         'Cum Truck Fill', 'Truck Fill', 'Truck #', 'Truck of the day', 'PUS Range', 'PUS Start', 'Truck Date',
         'Truck Time', 'PUS Name',
         'Column Fill2', 'Column #2', 'Total Columns', 'Include PUS', 'Load Type', 'Daily Truck Priority',
         'Truck Grouping',
         'Pull Ahead Allowed', 'Truck of the day 2', 'Departure Date']]

    #truck_build.head(20)

    ### Sort the data ####
    tb, exp = Truck_Build_Sort_By_TruckGroup(truck_build, static_data, template_name)

    # 'Set Helping sheet
    shHelp = tb.copy()  # Set shHelp = ThisWorkbook.Worksheets("Helping")

    shException = shHelp[['Truck Date']].drop_duplicates().copy()

    # Add Truck of day Column
    culumns = static_data['Truck_Grouping'].dropna().unique().tolist()
    shException[culumns] = np.nan

    # 'Fill the value
    for idx, row in shException.iterrows():
        for col in shException.columns[1:]:  # skip the first column
            truck_date = shException.at[idx, 'Truck Date']
            shException.at[idx, col] = tb['Truck #'][(tb['Truck Date'] == truck_date) & (tb[
                                                                                             'Truck Grouping'] == col)].min()  # Application.WorksheetFunction.MinIfs(shTruckBuild.Range("AB5:AB" & lRow), shTruckBuild.Range("AF5:AF" & lRow), shException.Range("A" & i).Value, shTruckBuild.Range("AO5:AO" & lRow), shException.Cells(1, k).Value)

    shException.head()

    # shTruckBuild.Range("I5:AQ" & lRow).ClearContents
    shTruckBuild = pd.DataFrame(columns=shHelp.columns)
    shTruckBuild = shTruckBuild.astype(shHelp.dtypes.to_dict())

    ########################3
    # Run loop on Unique Truck Date
    for idx, row in shException.iterrows():
        truck_date = row['Truck Date']
        for col in shException.columns[1:]:  # skip the first column
            truck_number = row[col]
            if truck_number > 0:
                filter_data = shHelp[shHelp['Truck #'] == truck_number]
                shTruckBuild = pd.concat([shTruckBuild, filter_data], ignore_index=True)
                shHelp = shHelp[shHelp['Truck #'] != truck_number]

        filter_data1 = shHelp[shHelp['Truck Date'] == truck_date]
        shTruckBuild = pd.concat([shTruckBuild, filter_data1], ignore_index=True)
        shHelp = shHelp[shHelp['Truck Date'] != truck_date]

    #################3333

    # loop on tb_help row
    for idx, row in shTruckBuild.iterrows():
        apply_formula_optimized(shTruckBuild, idx, static_data, template_name, True)

    shTruckBuild = shTruckBuild.reset_index(drop=True)
    shTruckBuild.head()

    ## Sorting - 2nd time ##
    tb2, exp2 = Truck_Build_Sort_By_TruckGroup(shTruckBuild, static_data, template_name)
    tb2.head()

    # Truck_Build_Sort_ReApply
    tb2 = tb2.reset_index(drop=True)
    if not tb2.empty:  # If lr < 6 Then Exit Function
        for idx, row in tb2.iterrows():
            apply_formula_optimized(tb2, idx, static_data, template_name, True)

        # Map Load type
        mapping_series = static_data.groupby('po')['Load_Type'].first()
        tb2['Load Type'] = tb2['Item'].map(mapping_series)

        # 'sort : PUS NAME; LOAD TYPE; PRIORITY;
        tb3 = tb2.sort_values(by=['Truck Date', 'PUS Name', 'Load Type'], ascending=[True, True,
                                                                                     False])  # ActiveWorkbook.Worksheets("Truck Build").Sort.SetRange Range("i4:AR" & lr)

    # Truck_Build_Sort_ReApply
    tb3 = tb3.reset_index(drop=True)
    if not tb3.empty:  # If lr < 6 Then Exit Function
        for idx, row in tb3.iterrows():
            apply_formula_optimized(tb3, idx, static_data, template_name, False)

        # Map Load type
        mapping_series = static_data.groupby('po')['Load_Type'].first()
        tb3['Load Type'] = tb3['Item'].map(mapping_series)

        # 'sort : PUS NAME; LOAD TYPE; PRIORITY;
        tb4 = tb3.sort_values(by=['Truck Date', 'PUS Name', 'Load Type'], ascending=[True, True,
                                                                                     False])  # ActiveWorkbook.Worksheets("Truck Build").Sort.SetRange Range("i4:AR" & lr)
    # Truck_Build_Sort_ReApply
    tb4 = tb4.reset_index(drop=True)
    if not tb4.empty:  # If lr < 6 Then Exit Function
        for idx, row in tb4.iterrows():
            apply_formula_optimized(tb4, idx, static_data, template_name, True)
            # Map Load type
            mapping_series = static_data.groupby('po')['Load_Type'].first()
            tb4['Load Type'] = tb4['Item'].map(mapping_series)

    #Correct time and Departure date
    # Preprocess: map truck date serials to day names
    truck_dates = pd.to_datetime(tb4['Truck Date'].apply(lambda x: datetime(1899, 12, 30) + timedelta(days=x)))
    tb4['Truck Day Number'] = (truck_dates.dt.dayofweek +1) % 7

    tb4['Truck Time'] = tb4['Truck Time'].astype(str)
    global_transit_time, delivery_dict, transit_dict = get_ship_delivery_window(json_setting, token,template_pattern, template_route)

    def get_truck_time(row):
        truck_day = row['Truck Day Number']
        truck_of_day = str(int(row['Truck of the day'])) if pd.notna(row['Truck of the day']) else None
        truck_group = row['Truck Grouping']

        ####################3
        numeric_data = {k: v for k, v in delivery_dict[truck_day].items() if isinstance(v, (int, float))}
        if int(truck_of_day) in numeric_data.values():
            truck_time = [k for k, v in numeric_data.items() if v == int(truck_of_day)][0]
        else:
            max_val = max(numeric_data.values())
            truck_time = [k for k, v in numeric_data.items() if v == max_val][0]

        # Clean time format
        if isinstance(truck_time, str) and ":" in truck_time:
            truck_time = truck_time.replace(":", "")

        # Override for specific truck group
        if truck_group == "Truck Group 2":
            return "1400"

        return truck_time if pd.notna(truck_time) and truck_time != "" else max_val

    # Apply vectorized row-wise logic
    dtype = type(delivery_dict)
    if isinstance(delivery_dict, list) and delivery_dict:
        tb4['Truck Time'] = tb4.apply(get_truck_time, axis=1)

    # Optional cleanup
    #tb4.drop(columns='Truck Day Number', inplace=True)

    # Add Departure Date and time # Correct PUS Name based on departure time
    # Convert truck dates
    tb4['Truck Date'] = pd.to_datetime(tb4['Truck Date'].apply(convert_excel_date1), errors='coerce')
    tb4['Truck Time1'] = tb4['Truck Time'].apply(parse_time)

    # Get day name
    tb4['Day Number'] = (tb4['Truck Date'].dt.dayofweek + 1) % 7

    # Compute Departure Date
    def compute_departure(row):
        day = row['Day Number']
        truck_of_day = str(int(row['Truck of the day'])) if pd.notna(row['Truck of the day']) else None
        truck_time = row['Truck Time1']
        truck_date = row['Truck Date']
        truck_day = row['Truck Day Number']

        if pd.isnull(truck_date) or pd.isnull(truck_time):
            return pd.NaT

        # Get transit time
        try:
            numeric_data = {k: v for k, v in delivery_dict[truck_day].items() if isinstance(v, (int, float))}
            numeric_data_transit = {k: v for k, v in transit_dict[day].items() if isinstance(v, (int, float))}
            if int(truck_of_day) in numeric_data.values():
                truck_time1 = [k for k, v in numeric_data.items() if v == int(truck_of_day)][0]
                transit_time = [v for k, v in numeric_data_transit.items() if k == truck_time1][0]
            else:
                max_val = max(numeric_data.values())
                delivery_time = [k for k, v in numeric_data.items() if v == max_val][0]
                transit_time = [v for k, v in numeric_data_transit.items() if k == delivery_time][0]

        except Exception:
            transit_time = global_transit_time.split(":")[0]

        #hours, minutes = map(int, transit_time.split(":")) if transit_time is not None else (0, 0)
        hours, minutes = (int(transit_time), 0)

        # Compute departure datetime
        try:
            total_delta = timedelta(hours=hours, minutes=minutes)
            dep_date_time = datetime.combine(truck_date, truck_time) - total_delta
            return dep_date_time

        except Exception:
            return pd.NaT

    if isinstance(transit_dict, list) and transit_dict:
        tb4['Departure Date'] = tb4.apply(compute_departure, axis=1)

    # Drop helper column
    tb4.drop(columns=['Day Number', 'Truck Time1'], inplace=True)
    tb4.drop(columns='Truck Day Number', inplace=True)

    #convert into text
    tb4['Departure Date'] = tb4['Departure Date'].astype(str)
    tb4['Truck Time'] = tb4['Truck Time'].astype(str)
    tb4['Truck Date'] = tb4['Truck Date'].astype(str)

    final_tb = tb4.copy()

    # Update Sequence pallet: # Map PUS - PUS	PUS Date	PUS Time	Truck Col #	Truck Row #
    # Extract only needed columns and drop duplicates by keeping the first occurrence
    mapping_df = tb4[['Pallet HU ID', 'PUS Name', 'Truck Date', 'Truck Time', 'Truck Col #', 'Truck Row #']] \
        .drop_duplicates(subset='Pallet HU ID', keep='first') \
        .set_index('Pallet HU ID')

    # Join in one go using left join for better performance and readability
    sp_raw = sp_raw.join(mapping_df, on='Pallet HU ID')

    # Rename columns to match target column names in sp_raw
    sp_raw.rename(columns={
        'PUS Name': 'PUS',
        'Truck Date': 'PUS Date',
        'Truck Time': 'PUS Time'
    }, inplace=True)

    # Set default/initial values
    sp_raw['PUS Disabled'] = "No"
    sp_raw[['Send PUS', 'Usage_Flag']] = np.nan


    # Refresh_Sheets_Insert
    sheets_insert = tb4[['PUS Name']].drop_duplicates()

    # Group by PUS Name once and aggregate all necessary fields
    agg_tb4 = tb4.groupby('PUS Name').agg({
        'Truck Date': 'max',
        'Truck Time': 'max',
        'Departure Date': 'max',
        'Truck of the day': 'max',
        'Column Fill2': 'sum',
        'Column #2': 'sum',
        'Total Columns': 'mean'
    }).rename(columns={
        'Truck Date': 'Date',
        'Truck Time': 'Time',
        'Truck of the day': 'Truck of the day',
        'Column Fill2': 'sum_AI',
        'Column #2': 'sum_AJ',
        'Total Columns': 'avg_AK',
        'Departure Date': 'Rcv Date'
    }).reset_index()

    # Calculate Truck Fill % with safe division (avoid division by zero)
    agg_tb4['Truck Fill %'] = np.where(
        (agg_tb4['sum_AJ'] * agg_tb4['avg_AK']) > 0,
        round((agg_tb4['sum_AI'] * agg_tb4['sum_AJ']) / (agg_tb4['sum_AJ'] * agg_tb4['avg_AK']), 2),
        0
    )

    # Merge aggregated data into sheets_insert
    sheets_insert = sheets_insert.merge(
        agg_tb4[['PUS Name', 'Date', 'Time', 'Truck Fill %', 'Truck of the day','Rcv Date']],
        on='PUS Name',
        how='left'
    )

    # Assign default values in bulk
    sheets_insert[['PUS Disabled', 'Send PUS']] = "No"
    sheets_insert[['PUS Date_Orig', 'Time_Orig', 'Color', 'color_end_date', 'color_end_time',
                   'col#', 'Exported', 'Exported_files']] = np.nan

    # Reorder final columns
    sheets_insert = sheets_insert[
        ['PUS Name', 'Date', 'Time', 'Truck Fill %', 'PUS Disabled', 'PUS Date_Orig',
         'Truck of the day', 'Time_Orig', 'Color', 'color_end_date', 'color_end_time',
         'col#', 'Send PUS', 'Exported', 'Exported_files', 'Rcv Date']
    ]

    # Preview if needed
    sheets_insert.head(20)
    #truck_build, final_tb, exp, sp_raw, sheets_insert
    final_tb = final_tb.replace([np.inf, -np.inf], np.nan).fillna(0)
    final_tb['Route_holder'] = route

    sheets_insert = sheets_insert.replace([np.inf, -np.inf], np.nan).fillna(0)
    sheets_insert['Route_holder'] = route

    return final_tb, sheets_insert

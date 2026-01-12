import pandas as pd
import numpy as np
# import os
import math

def trunc(number, digits=0):
    if number is None or math.isnan(number):
        return float('nan')
    factor = 10 ** digits
    return int(number * factor) / factor


def get_sequence_pallet_to_excel(sequence, static_data, route):
    # Load data
    sp = sequence.copy()
    sp['final_sequence'] = sp['final_sequence'].astype(str)

    # Pre-map values from static_data
    static_data['po'] = static_data['po'].astype(str)
    cont_per_pallet_map = static_data.set_index('po')['Cont_Pallet']
    pallets_per_column_map = static_data.set_index('po')['Pallets_Column']

    sp_list = []

    for pallet in sp['Pallet Type'].drop_duplicates():
        #print(pallet)
        sp1 = sp[sp['Pallet Type'] == pallet].copy().reset_index(drop=True)

        # Map static data
        sp1['Cont/Pallet'] = sp1['final_sequence'].map(cont_per_pallet_map).fillna(0)
        sp1['Pallet Fill'] = np.where(sp1['Cont/Pallet'] != 0, 1 / sp1['Cont/Pallet'], 0)
        sp1['Max Cont Fill'] = 1
        sp1['Column Fill'] = np.where(
            sp1['Cont/Pallet'] != 0,
            1 / sp1['final_sequence'].map(pallets_per_column_map).fillna(1),
            0
        )
        sp1['Pallet Type2'] = sp1['Pallet Type']

        # Calculate cumulative fill and Serial ID
        cum_fill = []
        serial_id = []
        curr_fill = 0
        sid = 1

        for pf in sp1['Pallet Fill']:
            if round(curr_fill + pf, 4) <= 1.0:
                #curr_fill += pf
                curr_fill = round(trunc(curr_fill + pf, 9),6)
            else:
                sid += 1
                curr_fill = round(trunc(pf, 9),6)
            cum_fill.append(curr_fill)
            serial_id.append(sid)

        sp1['Cum Pallet Fill'] = cum_fill

        sp1['Serial ID'] = serial_id
        sp1['Pallet HU ID'] = ["ID-00000" + str(sid) + str(pt) for sid, pt in zip(sp1['Serial ID'], sp1['Pallet Type'])]

        sp_list.append(sp1)

    sp_raw = pd.concat(sp_list).reset_index(drop=True)

    #sp_raw['Cum Pallet Fill'] = sp_raw['Column Fill']
    agg = sp_raw.groupby('Pallet HU ID').agg({
        'Cum Pallet Fill': 'max',
        'Order': 'min',
        'dateEnd': 'min',
        'endtime': 'min'
    }).rename(columns={
        'Cum Pallet Fill': 'Max Col Fill',
        'Order': 'Priority',
        'dateEnd': 'Pallet Date',
        'endtime': 'Pallet Time'
    })

    sp_raw = sp_raw.merge(agg, on='Pallet HU ID', how='left')
    sp_raw['Max Col Fill'] = round(sp_raw['Max Col Fill'], 0).replace(0, 1)
    # Reorder columns
    sp_raw = sp_raw[[
        'Order', 'final_sequence', 'Cont Type', 'Pallet Type', 'dateEnd', 'endtime',
        'Cont/Pallet', 'Pallet Fill', 'Cum Pallet Fill', 'Max Cont Fill', 'Column Fill',
        'Max Col Fill', 'Priority', 'Pallet Date', 'Pallet Time',
        'Pallet Type2', 'Serial ID', 'Pallet HU ID'
    ]]

    sp_raw['Route_holder'] = route
    return sp_raw

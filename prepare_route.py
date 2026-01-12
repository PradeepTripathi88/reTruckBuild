import pandas as pd


def prepare_route(tb):
    tb_final = tb[['Route_holder','Truck Date','Truck Fill','Truck of the day']].copy()

    # Summarize data
    summary1 = (
        tb_final.groupby(['Route_holder', 'Truck Date', 'Truck of the day'], as_index=False)
                .agg({'Truck Fill': 'max'})
                .rename(columns={'Truck Fill': 'Total_Fill'})
    )

    summary2 = (
        summary1.groupby(['Route_holder', 'Truck Date'], as_index=False).agg({'Total_Fill': 'sum'})
    )

    return summary2

from typing import Optional, Union, List, Any
from pydantic import BaseModel, Field
from datetime import date


class StaticData(BaseModel):
    Check: Optional[str]
    po: Optional[Union[int, str]]
    line: Optional[Union[int, str]]
    Load_Type: Optional[str]
    success: Optional[str]
    Cont_Type: Optional[Union[int, str]]
    Pallet_Type: Optional[Union[int, str]]
    STD_Pack: Optional[int]
    Order_Mult: Optional[int]
    Pallet_Qty: Optional[int]
    Cont_Pallet: Optional[int]
    Cont_H: Optional[Any]
    Pallet_H: Optional[Any]
    Layers: Optional[Any]
    Cont_Layer: Optional[int]
    Layer_Full: Optional[str]
    Cont_Pallet: Optional[int]
    Pallets_Column: Optional[int]
    Columns_per_Row: Optional[int]
    Rows_per_Truck: Optional[int]
    PO: Optional[int]
    PO_Line_Item: Optional[int]
    Supplier: Optional[int]
    Split: Optional[Union[int, float]]
    Route_holder: Optional[Any]
    Site: Optional[int]
    Group: Optional[Union[int, str]]
    Spread_No: Optional[int]
    Driver_Drivee_Tag: Optional[Any]
    Driver_Drivee_Tag_No: Optional[Any]
    Driver: Optional[Any]
    Item: Optional[Any]
    Driver_Drivee_Tag_No_2: Optional[Any]
    Alloc_Count: Optional[Any]
    Thresold: Optional[int]
    poReleaseID: Optional[Any]
    so: Optional[Any]
    soLine: Optional[Any]
    soReleaseID: Optional[Any]
    fieldsFromSO: Optional[Any]
    Daily_Truck_Priority: Optional[float]
    Truck_Grouping: Optional[str]
    Pull_Ahead_Allowed: Optional[str]
    Truck_of_the_day: Optional[str]
    Truck_Grouping_1: Optional[str]
    Truck_of_the_day_1: Optional[str]

    #class Config:
        #allow_population_by_field_name = True
    model_config = {
        "populate_by_name": True

    }


class re_sequence(BaseModel):
    Order: Optional[int]
    dateEnd: Optional[Union[int, str]]
    endtime: Optional[Union[int, str]]
    final_sequence: Optional[str]
    Load_Type: Optional[str]
    Cont_Type: Optional[Union[int, str]]
    Pallet_Type: Optional[Union[int, str]]
    Route_holder: Optional[str]

    model_config = {
        "populate_by_name": True

    }

class JsonSetting(BaseModel):
    Route_holder: str
    header: str
    value: Optional[Union[str, int, bool]]
    datatype: str


class TemplatePrefix(BaseModel):
    Route_holder: str
    Prefix: str
    Pattern: str
    Route: str


class ApiPayload(BaseModel):
    inp_static_data: List[StaticData]
    inp_reSequence: List[re_sequence]
    inp_json_setting: List[JsonSetting]
    inp_template_prefix: List[TemplatePrefix]
    inp_include_full_truck: bool
    inp_token2: str

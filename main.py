from fastapi import FastAPI
from fastapi.responses import JSONResponse
from models import ApiPayload
import pandas as pd
import json
import time
from concurrent.futures import ThreadPoolExecutor, ProcessPoolExecutor, as_completed
import traceback
from datetime import datetime


import prepare_sequence_pallet
import prepare_truck_build
import prepare_route

# import send_pus_to_score

app = FastAPI()

# ------------------ Utility ------------------


def now_ts():
    return datetime.now().isoformat()


def to_dataframe(obj):
    """Convert input into a DataFrame efficiently."""
    if isinstance(obj, pd.DataFrame):
        return obj
    if isinstance(obj, list):
        return pd.DataFrame.from_records(obj)
    if isinstance(obj, dict):
        first_val = next(iter(obj.values()), None)
        if isinstance(first_val, dict):
            return pd.DataFrame.from_dict(obj, orient="index")
        return pd.DataFrame([obj])
    raise TypeError(f"Unsupported type for DataFrame conversion: {type(obj)}")


def get_empty_result() -> dict[str, list[dict]]:
    """Return empty structure for all output fields."""
    return {
        "sequence_pallet": [],
        "final_tb": [],
        "sheets_insert": [],
        "route": [],
    }


# ------------------ Core Processing ------------------
def create_json_payload(route, static_data, reSequence, json_setting, temp_prefix):
    """ Build route-specific payload efficiently."""
    route_filter = static_data["Route_holder"] == route
    inp_payload = {
        "inp_static_data": json.loads(static_data.loc[route_filter].to_json(orient="records")),
        "inp_re_sequence": json.loads(reSequence.loc[reSequence["Route_holder"] == route].to_json(orient="records")),
        "inp_json_setting": json.loads(json_setting.loc[json_setting["Route_holder"] == route].to_json(orient="records")),
        "template_prefix": temp_prefix.loc[temp_prefix["Route_holder"] == route, "Prefix"].squeeze()
        if not temp_prefix[temp_prefix["Route_holder"] == route].empty else "",
        "template_route": temp_prefix.loc[temp_prefix["Route_holder"] == route, "Route"].squeeze()
        if not temp_prefix[temp_prefix["Route_holder"] == route].empty else "",
        "template_pattern": temp_prefix.loc[temp_prefix["Route_holder"] == route, "Pattern"].squeeze()
        if not temp_prefix[temp_prefix["Route_holder"] == route].empty else "",
        "inp_include_full_truck": True
    }
    return inp_payload


def complete_api_wrapper(payload, route, token2):
    start = now_ts()
    start_time_ts = time.perf_counter()
    data = get_empty_result()

    status_entry = {
        "route": route,
        "status": None,
        "start_time": start,
        "end_time": None,
        "duration_seconds": None,
        "error": None,
        "error_step": None
    }

    current_step = "initial_setup"

    try:
        current_step = "loading_settings"
        main_sequence = pd.DataFrame(payload["inp_re_sequence"])
        json_setting = pd.DataFrame(payload["inp_json_setting"])
        static_data = pd.DataFrame(payload["inp_static_data"])
        template_prefix = payload["template_prefix"]
        template_pattern = payload["template_pattern"]
        template_route = payload["template_route"]

        # ──────────────────────────────────────────────────────
        current_step = "sequence_pallet_generation"
        main_sequence_pallet = prepare_sequence_pallet.get_sequence_pallet_to_excel(main_sequence, static_data, route)
        data["sequence_pallet"] = json.loads(main_sequence_pallet.to_json(orient="records"))

        # ──────────────────────────────────────────────────────
        current_step = "final_truck_build"
        final_tb, sheets_insert = prepare_truck_build.get_truck_build(
            main_sequence_pallet, static_data, json_setting, template_prefix, token2, route, template_pattern, template_route
        )
        data["final_tb"] = json.loads(final_tb.to_json(orient="records"))
        data["sheets_insert"] = json.loads(sheets_insert.to_json(orient="records"))

        # ──────────────────────────────────────────────────────
        current_step = "route preparation"
        route = prepare_route.prepare_route(final_tb)
        data["route"] = json.loads(route.to_json(orient="records"))

        # ──────────────────────────────────────────────────────

        # Success
        status_entry.update({
            "status": "SUCCESS",
            "end_time": now_ts(),
            "duration_seconds": f"{time.perf_counter() - start_time_ts:.2f}s"
        })
        data["status"] = [status_entry]

        print(f"[INFO] Route {route} done in {time.perf_counter() - start_time_ts:.2f}s")
        return data

    except Exception as e:
        print(f"[ERROR] complete_api_wrapper failed for {route} at step '{current_step}': {e}")

        status_entry.update({
            "status": "ERROR",
            "end_time": now_ts(),
            "duration_seconds": f"{time.perf_counter() - start_time_ts:.2f}s",
            "error": "".join(traceback.format_exception_only(type(e), e)).strip(),
            "error_step": current_step
        })

        data["status"] = [status_entry]
        return data


def master_wrapper(route, static_data, reSequence, json_setting, template_prefix,  token2):
    """Top-level wrapper for per-route logic."""
    start_time = now_ts()
    start_time1 = time.perf_counter()
    try:
        payload = create_json_payload(route, static_data, reSequence, json_setting, template_prefix)
        result1 = complete_api_wrapper(payload, route,  token2)
        return result1
    except Exception as e:
        end_time = time.perf_counter()
        print(f"[ERROR] master_wrapper failed for {route}: {e}")
        data = get_empty_result()
        status_entry = {
            "route": route,
            "status": f"[ERROR] master_wrapper failed for {route}: {e}",
            "start_time": start_time,
            "end_time": end_time,
            "duration_seconds": round(end_time - start_time1, 2),
            "error": str(e),
            "error_step": "master_wrapper failed"
        }
        data["status"] = [status_entry]
        return data


# ------------------ FastAPI Endpoint ------------------
@app.post("/process-pus")
def process_pus_and_send_to_score(data: ApiPayload):
    """Main FastAPI endpoint — runs all routes concurrently."""
    # Normalize payload efficiently
    read_payload = (
        data.dict() if hasattr(data, "dict") else
        json.loads(data) if isinstance(data, str) else
        data
    )

    static_data = pd.DataFrame(read_payload["inp_static_data"])
    reSequence = pd.DataFrame(read_payload["inp_reSequence"])
    json_setting = pd.DataFrame(read_payload["inp_json_setting"])
    template_prefix = pd.DataFrame(read_payload["inp_template_prefix"])
    token2 = read_payload["inp_token2"]

    routes = template_prefix["Route_holder"].unique().tolist()
    print(f"[INFO] Processing {len(routes)} routes in parallel...")

    # Predefine containers
    results = []
    out_data = {
        "sequence_pallet": [],
        "final_tb": [],
        "sheets_insert": [],
        "status": [],
        "route": []
    }

    # --- Normal processing ---
    '''
    for route in routes:
        result = master_wrapper(route, static_data, reSequence, json_setting, template_prefix, token2)
        results.append(result)
        out_data["sequence_pallet"].extend(result['sequence_pallet'])
        out_data["final_tb"].extend(result['final_tb'])
        out_data["sheets_insert"].extend(result['sheets_insert'])

    '''
    # --- Threaded processing ---

    # Parallel route execution (optimized)
    max_workers = min(32, len(routes))  # 32 threads is usually optimal for I/O + CPU mix
    with ProcessPoolExecutor(max_workers=max_workers) as executor:
        futures = {
            executor.submit(master_wrapper, route, static_data, reSequence, json_setting, template_prefix,token2): route
            for route in routes
        }

        for future in as_completed(futures):
            route = futures[future]
            try:
                result = future.result()
                if isinstance(result, dict) and "error" in next(iter(result.values()), {}):
                    results.append(result)
                    continue

                results.append(result)
                for key in out_data.keys():
                    out_data[key].extend(result.get(key, []))

            except Exception as e:
                results.append({route: {"error": str(e)}})

    return JSONResponse(content=out_data)

import traceback
import streamlit as st
import pandas as pd
import json
from datetime import datetime, timedelta
import os
from io import BytesIO
import warnings
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
warnings.simplefilter(action='ignore', category=pd.errors.PerformanceWarning)


# --- Step 1. Return cars that have trips ---
def get_cars_with_trips(data):
    used_cars = []
    used_keys = []
    counter = 0
    for car in data:
        todays_trips = car.get("todays_trips", [])
        if len(todays_trips) > 0:
            used_cars.append(car)
            reg_num = car.get("registration_num", "UNKNOWN") + car.get("model") + car.get("car_type")
            used_keys.append(reg_num)
            counter += 1
    print("counter moved till", counter)
    return used_cars, used_keys


# --- Step 2. Create time grid dataframe ---
def create_heatmap_dataframe(used_car_keys, trip_date: str):
    trip_dt = datetime.strptime(trip_date, "%Y-%m-%d")

    start_dt = (trip_dt - timedelta(days=1)).replace(hour=0, minute=0)
    end_dt = (trip_dt + timedelta(days=1)).replace(hour=6, minute=0)

    total_minutes = int((end_dt - start_dt).total_seconds() // 60)

    time_slots = [
        (start_dt + timedelta(minutes=i)).strftime("%Y-%m-%d %H:%M")
        for i in range(total_minutes)
    ]

    df = pd.DataFrame({"Time": time_slots})
    for car_key in used_car_keys:
        df[f"{car_key} - SCH"] = "NR"
        df[f"{car_key} - SOC"] = 100.0

    return df

def apply_conditional_formatting(worksheet):
    # --- Define Fills and Fonts ---
    nr_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")   # Light Yellow
    nr_font = Font(color="000000")

    transition_fill = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")  # Light Red
    transition_font = Font(color="660000")

    fc_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")   # Light Green
    fc_font = Font(color="000000")

    p_fill = PatternFill(start_color="C4A484", end_color="C4A484", fill_type="solid")   # Light Brown
    p_font = Font(color="002060")

    d_fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")   # Light Blue
    d_font = Font(color="002060")

    b2b_fill = PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid") # Purple
    b2b_font = Font(color="FFFFFF")

    # --- Apply Conditional Formatting ---
    for row in worksheet.iter_rows(min_row=1, max_row=worksheet.max_row,
                                   min_col=1, max_col=worksheet.max_column):
        for cell in row:
            val = cell.value
            if not isinstance(val, str):
                continue

            # Normalize value
            v = val.strip().upper()
            # Transition routes (NP-site, site-NP, NP-CS, CS-NP)
            if any(x in v for x in ["pre_run", "NP - SITE", "SITE - NP", "NP - CS", "CS - NP"]):
                cell.fill = transition_fill
                cell.font = transition_font
                continue

            # NR
            if v == "NR":
                cell.fill = nr_fill
                cell.font = nr_font
                continue

            # Fast Charge main phase
            if v == "FC" or v.startswith("FC_"):
                cell.fill = fc_fill
                cell.font = fc_font
                continue

            # Pickup routes
            if v.startswith("P_"):
                cell.fill = p_fill
                cell.font = p_font
                continue

            # Drop routes
            if v.startswith("D_"):
                cell.fill = d_fill
                cell.font = d_font
                continue

            # B2B routes
            if v.startswith("B2B_"):
                cell.fill = b2b_fill
                cell.font = b2b_font
                continue

    return worksheet


# --- Step 3. Populate events into the heatmap ---
def fill_heatmap_with_schedule(heatmap_df, data):
    time_format = "%Y-%m-%d %H:%M"

    for car in data:
        reg_num = car.get("registration_num", "UNKNOWN") + car.get("model") + car.get("car_type")
        sch_col = f"{reg_num} - SCH"
        soc_col = f"{reg_num} - SOC"

        events = []

        # Build events for each trip/charging session
        for entry in car.get("final_schedule", []):
            type_ = entry.get("session_type", "").lower()
            mileage = car.get("mileage")

            # --- Trip event ---
            if type_ == "trip":
                trip_id = entry.get("trip_id", "")
                route_tag = trip_id.split("_", 1)[0].upper() if trip_id else "UNK"

                # Pre-run (to site)
                if "actual_leaving_time" in entry and "start_date_time" in entry:
                    events.append((
                        entry["actual_leaving_time"],
                        entry["start_date_time"],
                        f"pre_run",
                        (entry.get("dte_before", 100) / mileage) * 100,
            (entry.get("dte_after_reaching_starting_point", 100) / mileage) * 100
                    ))

                # Main trip (site to destination)
                if "start_date_time" in entry and "actual_return_time" in entry:
                    events.append((
                        entry["start_date_time"],
                        entry["actual_return_time"],
                        f"{route_tag}_trip - {trip_id}",
                        (entry.get("dte_after_reaching_starting_point", 100) / mileage) * 100,
            (entry.get("dte_after_reaching_end_point", 100) / mileage) * 100
                    ))

                if "post_run_end_time" in entry:
                    post_end_time = entry.get("post_run_end_time")
                    post_end_dte = entry.get("post_run_end_dte")

                    if post_end_time and post_end_dte:
                        events.append((
                            entry.get("actual_return_time"),
                            post_end_time,
                            "post-run",
                            (entry.get("dte_after_reaching_end_point", 100) / mileage) * 100,
                            (post_end_dte / mileage) * 100
                        ))

            # --- Charging event ---
            elif type_ == "charging":
                trip_id = entry.get("trip_id", "")
                route_tag = trip_id.split("_", 1)[0].upper() if trip_id else "CHG"
                # Pre-run to charging station
                if "starting_time" in entry and "hub_reaching_time" in entry:
                    events.append((
                        entry["starting_time"],
                        entry["hub_reaching_time"],
                        f"pre_run",
                        (entry.get("dte_before", 100) / mileage) * 100,
            (entry.get("dte_after_reaching_hub", 100) / mileage) * 100
                    ))

                # Actual fast charge
                if "hub_reaching_time" in entry and "end_time" in entry:
                    events.append((
                        entry["hub_reaching_time"],
                        entry["end_time"],
                        f"FC",
                        (entry.get("dte_after_reaching_hub", 100) / mileage) * 100,
            (entry.get("dte_after", 100) / mileage) * 100
                    ))

        # --- Fill timeline ---
        current_soc = 100.0
        timeline_events = events

        if timeline_events:
            first_soc = timeline_events[0][3]
            current_soc = first_soc if first_soc is not None else 100.0
        else:
            current_soc = 100.0

        for idx, time_str in enumerate(heatmap_df["Time"]):
            slot_t = datetime.strptime(time_str, time_format)
            filled = False

            for start_str, end_str, label, soc_current_value, soc_end_value in timeline_events:
                start_t = datetime.strptime(start_str, time_format)
                end_t = datetime.strptime(end_str, time_format)

                # Handle overnight wrap (circular trips)
                if start_t <= end_t:
                    in_range = start_t <= slot_t < end_t
                    at_end = slot_t == end_t
                else:
                    # wrap-around case (e.g., 23:50 to 00:10)
                    in_range = slot_t >= start_t or slot_t < end_t
                    at_end = slot_t == end_t

                if in_range or at_end:
                    # Mark the schedule
                    heatmap_df.at[idx, sch_col] = label

                    # For all slots inside the range → use current value
                    # For the last slot (== end_t) → apply end SOC
                    if at_end:
                        current_soc = soc_end_value
                    else:
                        current_soc = soc_current_value

                    heatmap_df.at[idx, soc_col] = round(current_soc, 2)
                    filled = True
                    break

            if not filled:
                # Not part of any event: keep NR, carry last SOC forward
                heatmap_df.at[idx, sch_col] = "NR"
                heatmap_df.at[idx, soc_col] = round(current_soc, 2)

    return heatmap_df

# --- Step 4. Combine all together ---
import pandas as pd
from datetime import datetime

def vehicle_trip_mapping(fleet_dict):
    data = []
    print("inside vehicle_trip_mapping")

    # 1️⃣ Compute max number of actual "Trip" sessions in the fleet
    max_trips = max(
        (
            sum(1 for t in car.get("todays_trips", []))
            for car in fleet_dict
        ),
        default=0
    )

    # 2️⃣ Build rows per car
    for car in fleet_dict:
        trips = car.get("todays_trips", [])
        if not trips:
            continue

        car_id_str = car.get("registration_num", "")
        car_start_time = car.get("start_date_time", "")
        row = {"carId": car_id_str}
        row["car_type"] = car.get("car_type") + "_" + car.get("model")

        # Convert car start time to readable format
        if isinstance(car_start_time, (int, float)):
            car_start_time_str = datetime.fromtimestamp(car_start_time).strftime("%Y-%m-%d %H:%M")
        else:
            car_start_time_str = ""

        # 🕐 Track first & last trip times
        first_trip_start_time = ""
        last_trip_end_time = ""
        count = 0

        # Lists to store all trip data
        trip_ids = []
        trip_start_times = []
        trip_end_times = []

        for trip in trips:
            trip_id = trip.get("trip_id", "")
            session_type = trip.get("session_type", "")
            trip_start_time = trip.get("actual_leaving_time", trip.get("starting_time", ""))
            trip_end_time = trip.get("actual_return_time", trip.get("end_time", ""))
            if "post_run_end_time" in trip:
                trip_end_time = trip.get("post_run_end_time", trip_end_time)
            # Update trip ID logic
            if session_type == "Trip":
                if "B2B_" in trip_id:
                    count += 2
                elif "D_" in trip_id or "P_" in trip_id:
                    count += 1
                else:
                    trip_id = ""  # invalid or empty
            trip_id = f"{session_type}_{trip_id}"

            trip_ids.append(trip_id)
            trip_start_times.append(trip_start_time)
            trip_end_times.append(trip_end_time)

            if not first_trip_start_time:
                first_trip_start_time = trip_start_time
            last_trip_end_time = trip_end_time

        # Pad lists if fewer trips than max_trips
        while len(trip_ids) < max_trips:
            trip_ids.append("")
            trip_start_times.append("")
            trip_end_times.append("")

        # Add trips + start/end times to row
        for i in range(max_trips):
            row[f"trip_{i+1}"] = trip_ids[i]
            row[f"trip_{i+1}_start_time"] = trip_start_times[i]
            row[f"trip_{i+1}_end_time"] = trip_end_times[i]

        # Add aggregate stats
        row["total_trips"] = count
        row["car_start_time"] = car_start_time_str
        row["first_trip_start_time"] = first_trip_start_time
        row["last_trip_end_time"] = last_trip_end_time

        # Calculate total gap between first and last trip
        try:
            if first_trip_start_time and last_trip_end_time:
                fmt = "%Y-%m-%d %H:%M"
                t1 = datetime.strptime(first_trip_start_time, fmt)
                t2 = datetime.strptime(last_trip_end_time, fmt)
                gap_min_hr = (t2 - t1).total_seconds() / 3600
            else:
                gap_min_hr = None
        except Exception:
            gap_min_hr = None

        row["total_gap_hr"] = round(gap_min_hr, 2) if gap_min_hr else ""

        data.append(row)

    # 3️⃣ Convert to DataFrame
    df = pd.DataFrame(data)

    # 4️⃣ Reorder columns cleanly
    trip_cols = []
    for i in range(max_trips):
        trip_cols.extend([
            f"trip_{i+1}",
            f"trip_{i+1}_start_time",
            f"trip_{i+1}_end_time"
        ])

    df = df[
        ["carId", "car_type", "total_trips", "car_start_time",
         "first_trip_start_time", "last_trip_end_time", "total_gap_hr"]
        + trip_cols
    ]
    
    for col in df.columns:
        if col in ["total_trips", "total_gap_hr"]:
            continue
        df[col] = df[col].astype(str)
    
    return df


def vehicle_summary(fleet_dict):
    data = []

    for car in fleet_dict:
        trips = [t for t in car.get("todays_trips", [])]
        
        if len(trips) == 0:
            continue
        
        car_id_str = car.get("registration_num", "")
        row = {"carId": car_id_str}

        # Count total valid trips
        count = 0
        trip_ids = []
        total_distance = 0.0
        for trip in trips:
            trip_id = trip.get("trip_id", "")
            session_type = trip.get("session_type","")
            total_distance += trip.get("total_distance")
            if session_type == "Trip":
                if "B2B_" in trip_id:
                    count += 2
                elif "D_" in trip_id or "P_" in trip_id:
                    count += 1
                else:
                    trip_id = ""  # invalid or empty
            trip_ids.append(trip_id)

        # Pad with empty trip slots if fewer than max_trips

        # Add total trip count
        row["total_trips"] = count
        row["total_distance"] = total_distance

        data.append(row)

    # 3️⃣ Convert to DataFrame (optional, for easy display)
    df = pd.DataFrame(data)

    return df


def create_heatmap(data):
    try:
        if not data:
            st.warning("⚠️ No data found in JSON.")
            return

        filtered_data, used_car_keys = get_cars_with_trips(data)
        if not filtered_data:
            st.warning("⚠️ No cars with trips found.")
            return
        try:
            trip_date = filtered_data[0]["todays_trips"][0]["trip_date"]
        except Exception as e:
            trip_date = filtered_data[0]["todays_trips"][1]["trip_date"]
        
        trips_df = vehicle_trip_mapping(data)
        st.subheader("Vehicle Trip Mapping")
        st.dataframe(trips_df)
        
        summary_df = vehicle_summary(data)
        st.subheader("Vehicle summary")
        st.dataframe(summary_df)

        df = create_heatmap_dataframe(used_car_keys, trip_date)
        heatmap_df = fill_heatmap_with_schedule(df, filtered_data)
        excel_buffer = BytesIO()
            
        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            heatmap_df.to_excel(writer, index=False)
            workbook = writer.book
            worksheet = writer.sheets['Sheet1']
            apply_conditional_formatting(worksheet)
        
        excel_buffer.seek(0)
        excel_filename = "sample"
        st.download_button(
            label="📥 Download Full Heatmap (Excel)",
            data=excel_buffer,
            file_name=f"{excel_filename}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.success("✅ Heatmap data created successfully!")
        st.dataframe(heatmap_df.head(200))  # Show partial table for preview
        return heatmap_df
    except Exception as e:
        st.error(f"Error while processing scheduler {e}")
        print("error while processing scheduler ",e)
        traceback.print_exc()
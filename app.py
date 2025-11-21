import streamlit as st
import json
import os
from processor.create_hm import create_heatmap
from processor.findOverlapping import findOverlapping
# 🔹 Your input JSON path
input_dr = "/Users/tericsoft/Documents/time_fld/vehicle_routing/output/final_output.json"


if __name__ == "__main__":
    st.title("Scheduler_v4")
    
    with open(input_dr, "r") as file:
        data = json.load(file)

    show_heatmap = st.button("Show Heatmap")
    check_overlap = st.button("check overlap")

    if show_heatmap:
        if not os.path.exists(input_dr):
            st.error("❌ Input file not found.")
        else:
            try:
                if not data or (isinstance(data, list) and len(data) == 0):
                    st.warning("⚠️ No input data found in the file.")
                else:
                    st.info("📊 Data loaded successfully!")
                    create_heatmap(data)

            except json.JSONDecodeError:
                st.error("🚫 Invalid JSON format in input file.")
            except Exception as e:
                st.error(f"Unexpected error: {e}")

    if check_overlap:
        if not data or (isinstance(data, list) and len(data) == 0):
                st.warning("⚠️ No input data found in the file.")
        else:
            st.info("📊 Data loaded successfully!")
            findOverlapping(data)
            

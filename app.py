import streamlit as st
import pandas as pd
import re
import io

st.set_page_config(page_title="Consumption Calculator", layout="wide")

st.title("FG – RM Actual Consumption Calculator")

# --- Function to clean quantity fields ---
def clean_qty(value):
    """
    Handles cases like '1,000.00 ea' or '277.00 pcs/ea'
    1. Removes commas so '1,000' becomes '1000'
    2. Extracts the numeric part (including decimals)
    """
    if pd.isna(value):
        return 0.0

    # Step 1: Remove commas to prevent re.findall from splitting the number
    value = str(value).replace(',', '')
    
    # Step 2: Find the number
    number = re.findall(r"[-+]?\d*\.\d+|\d+", value)
    
    return float(number[0]) if number else 0.0


# --- File uploaders ---
col1, col2 = st.columns(2)
with col1:
    po_file = st.file_uploader("Upload PO File (Planned Quantity)", type=["xlsx"])
with col2:
    bom_file = st.file_uploader("Upload BOM File (PP Consumption)", type=["xlsx"])

if po_file and bom_file:
    try:
        # Read files
        po_df = pd.read_excel(po_file)
        bom_df = pd.read_excel(bom_file)

        st.success("Files uploaded successfully!")

        # Clean quantity fields
        # Note: We apply the fix here to both Planned Quantity and PP Consumption
        if "Planned Quantity" in po_df.columns:
            po_df["Planned_Qty_Clean"] = po_df["Planned Quantity"].apply(clean_qty)
        else:
            st.warning("Column 'Planned Quantity' not found in PO file.")

        if "PP Consumption" in bom_df.columns:
            bom_df["PP_Consumption_Clean"] = bom_df["PP Consumption"].apply(clean_qty)
        else:
            st.warning("Column 'PP Consumption' not found in BOM file.")

        # Merge on Product ID
        # Ensure Product ID exists in both before merging
        if "Product ID" in bom_df.columns and "Product ID" in po_df.columns:
            merged = bom_df.merge(po_df, on="Product ID", how="left")

            # Calculate Actual RM Quantity
            merged["Actual_RM_Quantity"] = (
                merged["PP_Consumption_Clean"] * merged.get("Planned_Qty_Clean", 0)
            )

            # Select final output columns
            final_cols = [
                "Line Item Group ID",
                "Line Item ID",
                "Product ID",
                "Sales Order",
                "Production Order",
                "Output Product",
                "Material ID",
                "RM Description",
                "PP Consumption",
                "Input Quantity",
                "Output Quantity",
                "Planned Quantity",
                "Actual_RM_Quantity",
            ]

            # Filter columns that actually exist in the merged dataframe
            existing_cols = [col for col in final_cols if col in merged.columns]
            final_df = merged[existing_cols]

            st.write("### Final Output Preview")
            st.dataframe(final_df)

            # Export to Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                final_df.to_excel(writer, index=False, sheet_name="Result")

            st.download_button(
                label="Download Result File",
                data=output.getvalue(),
                file_name="FG_RM_Actual_Consumption.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        else:
            st.error("Error: 'Product ID' column missing in one of the files.")

    except Exception as e:
        st.error(f"Error processing files: {str(e)}")
import streamlit as st
import pandas as pd
import re
import io

st.title("FG – RM Actual Consumption Calculator")

# --- Function to clean quantity fields ---
def clean_qty(value):
    """
    Convert '112.00 ea' or '1.00 pcs/ea' → 112.00 or 1.00
    Removes all non-numeric characters except dot.
    """
    if pd.isna(value):
        return 0.0

    value = str(value)
    number = re.findall(r"[-+]?\d*\.\d+|\d+", value)
    return float(number[0]) if number else 0.0


# --- File uploaders ---
po_file = st.file_uploader("Upload PO File", type=["xlsx"])
bom_file = st.file_uploader("Upload BOM File", type=["xlsx"])

if po_file and bom_file:
    try:
        # Read files
        po_df = pd.read_excel(po_file)
        bom_df = pd.read_excel(bom_file)

        st.success("Files uploaded successfully!")

        # Clean quantity fields
        if "Planned Quantity" in po_df.columns:
            po_df["Planned_Qty_Clean"] = po_df["Planned Quantity"].apply(clean_qty)

        if "PP Consumption" in bom_df.columns:
            bom_df["PP_Consumption_Clean"] = bom_df["PP Consumption"].apply(clean_qty)

        # Merge on Product ID
        merged = bom_df.merge(po_df, on="Product ID", how="left")

        # Calculate Actual RM Quantity
        merged["Actual_RM_Quantity"] = (
            merged["PP_Consumption_Clean"] * merged["Planned_Qty_Clean"]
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

        final_df = merged[[col for col in final_cols if col in merged.columns]]

        st.write("### Final Output")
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

    except Exception as e:
        st.error(f"Error: {str(e)}")

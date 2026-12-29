
import streamlit as st
import pandas as pd
import numpy as np
import io

st.set_page_config(page_title="Loan Type Mapper", layout="wide")

st.title("🏦 Loan Type Mapping Tool")
st.write("Upload required files and generate mapped disbursement report.")

# =====================================================
# FILE UPLOAD SECTION
# =====================================================
col1, col2, col3 = st.columns(3)

with col1:
    disbursement_file = st.file_uploader(
        "Upload Disbursement File",
        type=["xlsx", "xlsb"]
    )

with col2:
    ytd_file = st.file_uploader(
        "Upload YTD File",
        type=["xlsx", "xlsb"]
    )

with col3:
    main_file = st.file_uploader(
        "Upload Duelist File",
        type=["xlsx", "xlsb"]
    )


# =====================================================
# HELPER FUNCTION
# =====================================================
def prepare_df(df):

    df.columns = df.columns.astype(str).str.strip()

    df = df.loc[:, ~df.columns.duplicated()]

    return df.astype(str)


# =====================================================
# STANDARDIZE COLUMN NAMES
# =====================================================
def standardize(df):

    rename_dict = {}

    for col in df.columns:

        key = col.replace(" ", "").lower()

        if key in ["actype", "at"]:
            rename_dict[col] = "AcType"

        if key in ["branchname", "branch"]:
            rename_dict[col] = "BranchName"

    df = df.rename(columns=rename_dict)

    df = df.loc[:, ~df.columns.duplicated()]

    return df


# =====================================================
# PROCESS BUTTON
# =====================================================
if st.button("🚀 Run Mapping"):

    if not (disbursement_file and ytd_file and main_file):

        st.error("Please upload all three files.")
        st.stop()

    with st.spinner("Processing mapping..."):

        # =====================================================
        # READ DISBURSEMENT FILE
        # =====================================================
        if disbursement_file.name.endswith(".xlsb"):

            disb_df = pd.read_excel(
                disbursement_file,
                dtype=str,
                engine="pyxlsb"
            )

        else:

            disb_df = pd.read_excel(
                disbursement_file,
                dtype=str
            )

        # =====================================================
        # READ YTD FILE
        # =====================================================
        if ytd_file.name.endswith(".xlsb"):

            ytd_df = pd.read_excel(
                ytd_file,
                sheet_name="YTD",
                dtype=str,
                engine="pyxlsb"
            )

        else:

            ytd_df = pd.read_excel(
                ytd_file,
                sheet_name="YTD",
                dtype=str
            )

        # =====================================================
        # READ DUELIST FILE
        # =====================================================
        if main_file.name.endswith(".xlsb"):

            main_df = pd.read_excel(
                main_file,
                sheet_name="Mainsheet",
                dtype=str,
                engine="pyxlsb"
            )

        else:

            main_df = pd.read_excel(
                main_file,
                sheet_name="Mainsheet",
                dtype=str
            )

        # =====================================================
        # CLEAN DATAFRAMES
        # =====================================================
        disb_df = prepare_df(disb_df)
        ytd_df = prepare_df(ytd_df)
        main_df = prepare_df(main_df)

        disb_df = standardize(disb_df)
        ytd_df = standardize(ytd_df)
        main_df = standardize(main_df)

        # =====================================================
        # REMOVE UNNECESSARY COLUMNS
        # =====================================================

        disb_df.drop(
            columns=["OldAcNum"],
            errors="ignore",
            inplace=True
        )

        # =====================================================
        # CLEAN VALUES
        # =====================================================
        for df in [disb_df, ytd_df, main_df]:

            for col in ["AcType", "Loan Type", "BranchName"]:

                if col in df.columns:

                    df[col] = (
                        df[col]
                        .astype(str)
                        .str.strip()
                        .replace(["", "nan", "None"], np.nan)
                    )

        # =====================================================
        # REMOVE 4Z
        # =====================================================
        if "AcType" in disb_df.columns:

            disb_df = disb_df[
                disb_df["AcType"] != "4Z"
            ]

        # =====================================================
        # CREATE DUELIST MAPPING
        # =====================================================
        main_map = main_df[
            main_df["Loan Type"].notna()
        ][
            ["AcType", "BranchName", "Loan Type"]
        ].drop_duplicates()

        # =====================================================
        # FIRST MERGE → DUELIST
        # =====================================================
        disb_df = disb_df.merge(
            main_map,
            on=["AcType", "BranchName"],
            how="left",
            suffixes=("", "_main")
        )

        # Fill blank Loan Type from Duelist
        disb_df["Loan Type"] = disb_df["Loan Type"].fillna(
            disb_df["Loan Type_main"]
        )

        # Remove extra column
        disb_df.drop(
            columns=["Loan Type_main"],
            inplace=True
        )

        # =====================================================
        # CREATE YTD MAPPING
        # =====================================================
        ytd_map = ytd_df[
            ytd_df["Loan Type"].notna()
        ][
            ["AcType", "BranchName", "Loan Type"]
        ].drop_duplicates()

        # =====================================================
        # SECOND MERGE → YTD
        # =====================================================
        disb_df = disb_df.merge(
            ytd_map,
            on=["AcType", "BranchName"],
            how="left",
            suffixes=("", "_ytd")
        )

        # Fill remaining blank Loan Type
        disb_df["Loan Type"] = disb_df["Loan Type"].fillna(
            disb_df["Loan Type_ytd"]
        )

        # Remove extra column
        disb_df.drop(
            columns=["Loan Type_ytd"],
            inplace=True
        )

        # =====================================================
        # POSITION LOAN TYPE BEFORE MAINCODE
        # =====================================================
        if "MainCode" in disb_df.columns:

            cols = disb_df.columns.tolist()

            cols.remove("Loan Type")

            maincode_position = cols.index("MainCode")

            cols.insert(maincode_position, "Loan Type")

            disb_df = disb_df[cols]

        # =====================================================
        # CONVERT AMOUNT TO NUMERIC
        # =====================================================
        if "Amount" in disb_df.columns:

            disb_df["Amount"] = pd.to_numeric(
                disb_df["Amount"],
                errors="coerce"
            )

        # =====================================================
        # CREATE SUMMARY
        # =====================================================
        unique_disb = (
            disb_df
            .groupby("Loan Type", dropna=False)
            .size()
            .reset_index(name="Count")
            .sort_values(
                by="Loan Type",
                ascending=True,
                na_position="last"
            )
        )

        # =====================================================
        # UNMATCHED DATA
        # =====================================================
        unmatched = disb_df[
            disb_df["Loan Type"].isna()
        ].copy()

        # =====================================================
        # SHOW DATA
        # =====================================================
        tab1, tab2 = st.tabs(
            ["📊 Mapped Data", "⚠ Unmatched"]
        )

        with tab1:

            st.write(
                f"Total disbursed: {len(disb_df)}"
            )

            st.subheader("Loan Type Summary")

            st.dataframe(
                unique_disb,
                use_container_width=False
            )

            st.subheader("Mapped Disbursement Details")

            disb_df = disb_df.sort_values(
                by="Loan Type",
                ascending=True,
                na_position="last"
            )

            st.dataframe(
                disb_df,
                use_container_width=True
            )

        with tab2:

            st.write(
                f"Unmatched rows: {len(unmatched)}"
            )

            st.dataframe(
                unmatched,
                use_container_width=True
            )

        # =====================================================
        # DOWNLOAD EXCEL
        # =====================================================
        buffer = io.BytesIO()

        with pd.ExcelWriter(
            buffer,
            engine="openpyxl"
        ) as writer:

            disb_df.to_excel(
                writer,
                index=False,
                sheet_name="Mapped_Data"
            )

            unmatched.to_excel(
                writer,
                index=False,
                sheet_name="Unmatched"
            )

            unique_disb.to_excel(
                writer,
                index=False,
                sheet_name="Loan_Type_Summary"
            )

        buffer.seek(0)

        st.download_button(
            label="📥 Download Result",
            data=buffer,
            file_name="updated_disbursement.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    st.success("✅ Mapping Completed!")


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
        "Upload Main File",
        type=["xlsx", "xlsb"]
    )


# =====================================================
# HELPER FUNCTION
# =====================================================
def prepare_df(df):

    # Clean column names
    df.columns = df.columns.astype(str).str.strip()

    # Remove duplicate columns
    df = df.loc[:, ~df.columns.duplicated()]

    return df.astype(str)


# =====================================================
# PROCESS BUTTON
# =====================================================
if st.button("🚀 Run Mapping"):

    if not (disbursement_file and ytd_file and main_file):
        st.error("Please upload all three files.")
        st.stop()

    with st.spinner("Processing mapping..."):

        # =====================================================
        # READ FILES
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
        # CLEAN COLUMNS
        # =====================================================
        disb_df = prepare_df(disb_df)
        ytd_df = prepare_df(ytd_df)
        main_df = prepare_df(main_df)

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

            # Remove duplicates after renaming
            df = df.loc[:, ~df.columns.duplicated()]

            return df

        disb_df = standardize(disb_df)
        ytd_df = standardize(ytd_df)
        main_df = standardize(main_df)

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
        # REMOVE ACTYPE 4Z
        # =====================================================
        if "AcType" in disb_df.columns:

            disb_df = disb_df[
                disb_df["AcType"] != "4Z"
            ]

        # =====================================================
        # MAPPING FUNCTION
        # =====================================================
        def get_loan_type(row, ref_df):

            if (
                "AcType" not in ref_df.columns
                or "Loan Type" not in ref_df.columns
            ):
                return np.nan

            actype = row.get("AcType")
            branch = row.get("BranchName")

            temp = ref_df[
                ref_df["AcType"] == actype
            ]

            if temp.empty:
                return np.nan

            unique_loans = (
                temp["Loan Type"]
                .dropna()
                .unique()
            )

            # If only one Loan Type exists for AcType
            if len(unique_loans) == 1:
                return unique_loans[0]

            # If multiple Loan Types exist, check BranchName
            if (
                pd.notna(branch)
                and "BranchName" in ref_df.columns
            ):

                temp2 = temp[
                    temp["BranchName"] == branch
                ]

                unique_loans2 = (
                    temp2["Loan Type"]
                    .dropna()
                    .unique()
                )

                if len(unique_loans2) == 1:
                    return unique_loans2[0]

            return np.nan

        # =====================================================
        # APPLY MAPPING - MAIN FILE FIRST
        # =====================================================
        if "Loan Type" not in disb_df.columns:
            disb_df["Loan Type"] = np.nan

        disb_df["Loan Type"] = disb_df.apply(
            lambda row: get_loan_type(row, main_df)
            if pd.isna(row["Loan Type"])
            else row["Loan Type"],
            axis=1
        )

        # =====================================================
        # APPLY MAPPING - YTD FILE SECOND
        # =====================================================
        disb_df["Loan Type"] = disb_df.apply(
            lambda row: get_loan_type(row, ytd_df)
            if pd.isna(row["Loan Type"])
            else row["Loan Type"],
            axis=1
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
        # SHOW DATA
        # =====================================================
        tab1, tab2 = st.tabs([
            "📊 Mapped Data",
            "⚠ Unmatched"
        ])

        with tab1:

            st.write(
                f"Total disbursed: {len(disb_df)}"
            )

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

        # =====================================================
        # UNMATCHED DATA
        # =====================================================
        unmatched = disb_df[
            disb_df["Loan Type"].isna()
        ]

        with tab2:

            st.write(
                f"Unmatched rows: {len(unmatched)}"
            )

            st.dataframe(
                unmatched,
                use_container_width=True
            )

        # =====================================================
        # DOWNLOAD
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

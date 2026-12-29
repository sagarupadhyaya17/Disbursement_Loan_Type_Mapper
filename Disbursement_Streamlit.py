
import streamlit as st
import pandas as pd
import numpy as np
import io

st.set_page_config(
    page_title="Loan Type Mapper",
    layout="wide"
)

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
# HELPER FUNCTIONS
# =====================================================

def prepare_df(df):

    df.columns = df.columns.astype(str).str.strip()

    # Remove duplicate column names
    df = df.loc[:, ~df.columns.duplicated()]

    return df.astype(str)


def standardize(df):

    rename_dict = {}

    for col in df.columns:

        key = col.replace(" ", "").lower()

        if key in ["actype", "at"]:
            rename_dict[col] = "AcType"

        elif key in ["branchname", "branch"]:
            rename_dict[col] = "BranchName"

        elif key == "loantype":
            rename_dict[col] = "Loan Type"

    df = df.rename(columns=rename_dict)

    # Remove duplicate columns after standardization
    df = df.loc[:, ~df.columns.duplicated()]

    return df


def read_excel_file(uploaded_file, sheet_name=None):

    file_name = uploaded_file.name.lower()

    if file_name.endswith(".xlsb"):

        return pd.read_excel(
            uploaded_file,
            sheet_name=sheet_name if sheet_name else 0,
            dtype=str,
            engine="pyxlsb"
        )

    else:

        return pd.read_excel(
            uploaded_file,
            sheet_name=sheet_name if sheet_name else 0,
            dtype=str
        )


def clean_values(df):

    for col in ["AcType", "Loan Type", "BranchName"]:

        if col in df.columns:

            df[col] = (
                df[col]
                .astype(str)
                .str.strip()
                .replace(
                    ["", "nan", "None", "NaN"],
                    np.nan
                )
            )

    return df


def create_mapping(df):

    required_columns = [
        "AcType",
        "BranchName",
        "Loan Type"
    ]

    missing = [
        col for col in required_columns
        if col not in df.columns
    ]

    if missing:
        raise ValueError(
            f"Mapping file is missing columns: {missing}"
        )

    mapping = df[
        required_columns
    ].copy()

    # Remove blank Loan Types
    mapping = mapping[
        mapping["Loan Type"].notna()
    ]

    # Keep one mapping per AcType + BranchName
    mapping = mapping.drop_duplicates(
        subset=["AcType", "BranchName"],
        keep="first"
    )

    return mapping


def apply_mapping(disb_df, mapping, source_name):

    temp_column = f"_LoanType_{source_name}"

    # Rename mapping Loan Type to temporary column
    mapping = mapping.rename(
        columns={
            "Loan Type": temp_column
        }
    )

    # Merge using both AcType and BranchName
    disb_df = disb_df.merge(
        mapping,
        on=["AcType", "BranchName"],
        how="left"
    )

    # Fill only blank Loan Types
    disb_df["Loan Type"] = disb_df["Loan Type"].fillna(
        disb_df[temp_column]
    )

    # Remove temporary column
    disb_df.drop(
        columns=[temp_column],
        inplace=True
    )

    return disb_df


# =====================================================
# PROCESS BUTTON
# =====================================================

if st.button("🚀 Run Mapping", type="primary"):

    if not (
        disbursement_file
        and ytd_file
        and main_file
    ):

        st.error("Please upload all three files.")
        st.stop()

    try:

        with st.spinner("Processing mapping..."):

            # =====================================================
            # READ DISBURSEMENT FILE
            # =====================================================

            disb_df = read_excel_file(
                disbursement_file
            )


            # =====================================================
            # READ YTD FILE
            # =====================================================

            ytd_df = read_excel_file(
                ytd_file,
                sheet_name="YTD"
            )


            # =====================================================
            # READ DUELIST FILE
            # =====================================================

            main_df = read_excel_file(
                main_file,
                sheet_name="Mainsheet"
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
            # VALIDATE REQUIRED COLUMNS
            # =====================================================

            required_keys = [
                "AcType",
                "BranchName"
            ]

            for file_label, df in [
                ("Disbursement", disb_df),
                ("YTD", ytd_df),
                ("Duelist", main_df)
            ]:

                missing = [
                    col for col in required_keys
                    if col not in df.columns
                ]

                if missing:

                    raise ValueError(
                        f"{file_label} file is missing "
                        f"required columns: {missing}"
                    )


            # =====================================================
            # CLEAN VALUES
            # =====================================================

            disb_df = clean_values(disb_df)
            ytd_df = clean_values(ytd_df)
            main_df = clean_values(main_df)


            # =====================================================
            # REMOVE 4Z ACCOUNTS
            # =====================================================

            disb_df = disb_df[
                disb_df["AcType"] != "4Z"
            ].copy()


            # =====================================================
            # CREATE LOAN TYPE COLUMN IF NOT AVAILABLE
            # =====================================================

            if "Loan Type" not in disb_df.columns:

                disb_df["Loan Type"] = np.nan


            # =====================================================
            # CREATE DUELIST MAPPING
            # =====================================================

            main_map = create_mapping(main_df)


            # =====================================================
            # FIRST MERGE → DUELIST
            # =====================================================

            disb_df = apply_mapping(
                disb_df,
                main_map,
                "main"
            )


            # =====================================================
            # CREATE YTD MAPPING
            # =====================================================

            ytd_map = create_mapping(ytd_df)


            # =====================================================
            # SECOND MERGE → YTD
            # =====================================================

            disb_df = apply_mapping(
                disb_df,
                ytd_map,
                "ytd"
            )


            # =====================================================
            # POSITION LOAN TYPE BEFORE MAINCODE
            # =====================================================

            if "MainCode" in disb_df.columns:

                cols = disb_df.columns.tolist()

                cols.remove("Loan Type")

                maincode_position = cols.index("MainCode")

                cols.insert(
                    maincode_position,
                    "Loan Type"
                )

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
                .groupby(
                    "Loan Type",
                    dropna=False
                )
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
            # SHOW RESULTS
            # =====================================================

            tab1, tab2 = st.tabs(
                [
                    "📊 Mapped Data",
                    "⚠ Unmatched"
                ]
            )

            with tab1:

                st.write(
                    f"Total disbursed: {len(disb_df):,}"
                )

                st.subheader("Loan Type Summary")

                st.dataframe(
                    unique_disb,
                    use_container_width=True
                )

                st.subheader(
                    "Mapped Disbursement Details"
                )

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
                    f"Unmatched rows: {len(unmatched):,}"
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
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                )
            )

        st.success("✅ Mapping Completed!")

    except Exception as e:

        st.error(
            f"Mapping failed: {str(e)}"
        )

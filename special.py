import re
import pandas as pd
import logging


def apply_special_transformations(pkl_value: str,
                                  df_work: pd.DataFrame,
                                  engine,
                                  logger: logging.Logger):
    """
    Apply PKL-specific transformations.
    Logging uses ONLY the logger passed from main.py (same as precheck.py).
    """

    # Ensure same behavior as precheck.py
    logger.propagate = True
    logger.handlers = []        # DO NOT create new handlers — use main.py handlers only

    logger.info(f"[SPECIAL] Start special transformation for {pkl_value}")

    # -----------------------------------------------------------
    # 1) Generic Rename Rules
    # -----------------------------------------------------------
    for col in list(df_work.columns):

        if col.startswith("npl_status_"):
            logger.info(f"[SPECIAL][Rename] {col} → npl_status_")
            df_work = df_work.rename(columns={col: "npl_status_"})

        if col.endswith("_Approval"):
            logger.info(f"[SPECIAL][Rename] {col} → Approval_ori")
            df_work = df_work.rename(columns={col: "Approval_ori"})

        if col.endswith(" Total Drawdawn"):
            logger.info(f"[SPECIAL][Rename] {col} → Total Drawdawn")
            df_work = df_work.rename(columns={col: "Total Drawdawn"})

    # -----------------------------------------------------------
    # 2) Deviation File Cleanup
    # -----------------------------------------------------------
    if pkl_value == "SUPP_MORT_DEV_DIST.pkl":
        logger.info("[SPECIAL] DIST: Deleting first row + filtering blank Reference No")
        df_work = df_work.iloc[1:].reset_index(drop=True)
        df_work = df_work[df_work["Reference No"].notna() & (df_work["Reference No"] != "")]

    elif pkl_value == "SUPP_MORT_DEV_MDS.pkl":
        logger.info("[SPECIAL] MDS: Filtering blank REFERENCE NUMBER")
        df_work = df_work[df_work["REFERENCE NUMBER"].notna() & (df_work["REFERENCE NUMBER"] != "")]

    # -----------------------------------------------------------
    # 3) CAN / AKPK Account Status Date Renaming
    # -----------------------------------------------------------
    elif pkl_value in ("WORK_BTQC_CAN.pkl", "WORK_CC_CAN_AKPK.pkl"):

        logger.info("[SPECIAL] CAN / AKPK: Detecting AccStatus_YYYYMMDD columns")

        pattern = re.compile(r"^AccStatus_(\d{8})$")
        date_cols = []

        for col in df_work.columns:
            m = pattern.match(col)
            if m:
                date_str = m.group(1)
                date = pd.to_datetime(date_str, format="%Y%m%d", errors="coerce")
                if pd.notna(date):
                    date_cols.append((col, date))

        if len(date_cols) < 2:
            logger.warning("[SPECIAL] Less than 2 AccStatus date columns — skipping rename")
        else:
            # Latest first
            date_cols_sorted = sorted(date_cols, key=lambda x: x[1], reverse=True)

            rename_map = {
                date_cols_sorted[0][0]: "AccStatus_T1",
                date_cols_sorted[1][0]: "AccStatus_T2",
            }

            logger.info(f"[SPECIAL] Applying rename map: {rename_map}")
            df_work = df_work.rename(columns=rename_map)

    # -----------------------------------------------------------
    logger.info(f"[SPECIAL] Completed transformations for {pkl_value}\n")
    return df_work

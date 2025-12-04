import logging
import os
import re
from datetime import datetime
from typing import Optional

import pandas as pd
from sqlalchemy.exc import SQLAlchemyError


# ---------------------------------------------------------
# DATABASE FETCH
# ---------------------------------------------------------
def fetch_json(query, col_key, col_value, engine):
    """
    Execute SQL query and return dict mapping col_key -> col_value.
    Returns None if the query fails.
    """
    try:
        temp = pd.read_sql_query(query, con=engine)
        #print("Query executed successfully!: ", query)

        json_map = temp.set_index(col_key)[col_value].to_dict()
        return json_map

    except SQLAlchemyError as e:
        print(f"[SQLAlchemy] Query failed: {e}")
        return None

    except Exception as e:
        print(f"[Unexpected Error] Query failed: {e}")
        return None


# ---------------------------------------------------------
# UTILITIES
# ---------------------------------------------------------
def _sanitize_for_filename(text: str) -> str:
    return re.sub(r'[^A-Za-z0-9._-]+', '_', str(text)).strip('_')


def _strip_pkl_extension(name: str) -> str:
    name = str(name)
    return re.sub(r'\.pkl$', '', name, flags=re.IGNORECASE)


# ---------------------------------------------------------
# LOGGER (uses main.py log file, NOT separate)
# ---------------------------------------------------------
def _get_logger_for_pkl(pkl_value: str) -> logging.Logger:
    """
    Return a logger that writes into main.py's log file.
    - No handlers added here
    - All logs propagate to main.py's logging setup
    """
    base = _strip_pkl_extension(pkl_value or "unknown_pkl")
    safe_base = _sanitize_for_filename(base)

    logger_name = f"pxcc_compare.{safe_base}"
    logger = logging.getLogger(logger_name)

    logger.setLevel(logging.INFO)

    # IMPORTANT:
    # - No handlers here → use main.py handlers
    # - Allow propagation → logs appear in main.py’s log file
    logger.handlers.clear()
    logger.propagate = True

    return logger


# ---------------------------------------------------------
# MAIN COMPARISON FUNCTION
# ---------------------------------------------------------
def compare_pxcc_excel_simple(pkl_value, df_work, engine):
    """
    Compare PXCC DB mapping vs Excel columns.
    Logs go to main.py’s existing log handlers.
    """
    logger = _get_logger_for_pkl(pkl_value)

    query_chk = f"""
        SELECT pxcc_col_db, pxcc_col_raw, pxcc_qry 
        FROM pxcc_xls_config_column 
        WHERE pxcc_col_db != pxcc_col_raw 
          AND pxcc_pkl_file = '{pkl_value}'
    """

    try:
        json_raw_chk = fetch_json(query_chk, 'pxcc_col_raw', 'pxcc_col_db', engine)

        if json_raw_chk is None:
            logger.error("PXCC DB fetch failed. Comparison aborted.")
            return

        dict_keys = set(json_raw_chk.keys())
        df_columns = set(df_work.columns)

        missing_in_dict = sorted(df_columns - dict_keys)
        missing_in_df = sorted(dict_keys - df_columns)

        logger.info(f"Fetched PXCC mapping: {len(dict_keys)} entries for {pkl_value}")

        if missing_in_dict:
            logger.warning(
                f"Missing in PXCC but present in Excel ({len(missing_in_dict)} items):"
            )
            for col in missing_in_dict:
                logger.warning(f"         {col}")

        if missing_in_df:
            logger.error(
                f"Missing in Excel but present in PXCC ({len(missing_in_df)} items):"
            )
            for key in missing_in_df:
                logger.error(f"         {key}")

        if not missing_in_dict and not missing_in_df:
            logger.info(
                f"All items match between PXCC and {pkl_value}. "
                f"Count: Both have {len(df_columns)} items."
            )
        else:
            logger.info(
                f"Excel columns: {len(df_columns)} | PXCC keys: {len(dict_keys)} | "
                f"Difference: {abs(len(df_columns) - len(dict_keys))}"
            )

    except Exception as e:
        logger.error(
            f"Error during PXCC vs Excel comparison for {pkl_value}: {e}",
            exc_info=True
        )

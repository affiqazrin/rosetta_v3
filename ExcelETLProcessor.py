import os
import io
import pandas as pd
import logging
import datetime
import platform
import openpyxl
import msoffcrypto
from sqlalchemy import create_engine
from typing import Optional, Dict

from precheck import compare_pxcc_excel_simple
from special import apply_special_transformations


# -------------------------------
# Excel Reader
# -------------------------------
def get_excel(file_path, password=None, logger=None):
    """
    Reads an Excel file and returns a dict of DataFrames, sheet names, and file path.
    Supports password-protected files.
    """
    df_dict = {}
    sheet_list = []

    try:
        if password:
            if logger: logger.info(f"Decrypting password-protected Excel file ('{password}'): {file_path}")
            decrypted_workbook = io.BytesIO()
            with open(file_path, 'rb') as f:
                office_file = msoffcrypto.OfficeFile(f)
                office_file.load_key(password=password)
                office_file.decrypt(decrypted_workbook)
            
            workbook = openpyxl.load_workbook(decrypted_workbook, data_only=True)
            for sheet_name in workbook.sheetnames:
                sheet_list.append(sheet_name)
                decrypted_workbook.seek(0)
                df_dict[sheet_name] = pd.read_excel(
                    decrypted_workbook, sheet_name=sheet_name, engine='openpyxl', dtype=str
                )
        else:
            if logger: logger.info(f"Opening Excel file (no password): {file_path}")
            xl = pd.ExcelFile(file_path)
            for sheet_name in xl.sheet_names:
                sheet_list.append(sheet_name)
                df_dict[sheet_name] = pd.read_excel(file_path, sheet_name=sheet_name, dtype=str)

        if logger:
            logger.info(f"Loaded Excel file successfully: {file_path}")
            logger.info(f"Sheets detected: {sheet_list}")

    except Exception as e:
        if logger: logger.error(f"Error reading Excel file {file_path}: {e}.")
        return None, None, file_path

    return df_dict, sheet_list, file_path


# -------------------------------
# ExcelETLProcessor Class
# -------------------------------
class ExcelETLProcessor:
    """ETL processor for Excel → Transform → Pickle with detailed logging."""

    def __init__(self, root_folder: str, db_uri: str):
        self.root_folder = root_folder
        self.db_engine = self._init_db_engine(db_uri)
        self.logger = self._init_logger()
        self.config = None
        self.excel_data = None
        self.Month = None

    # -----------------------------------------------------
    # Setup
    # -----------------------------------------------------
    def _init_logger(self):
        logger = logging.getLogger(__name__)
        logger.setLevel(logging.INFO)
        return logger

    def _init_db_engine(self, db_uri: str):
        try:
            engine = create_engine(db_uri)
            logging.info("Database engine initialized successfully.")
            return engine
        except Exception as err:
            logging.error(f"Database engine initialization failed: {err}")
            return None

    # -----------------------------------------------------
    # Extraction
    # -----------------------------------------------------
    def extract_sql(self, query: str) -> Optional[pd.DataFrame]:
        try:
            self.logger.info(f"Executing SQL query: {query}")
            df = pd.read_sql(query, self.db_engine)

            if df is None or df.empty:
                self.logger.error(f"SQL query returned 0 records.\n")
                return None

            self.logger.info(f"Retrieved {len(df)} records from database.")
            return df

        except Exception as err:
            self.logger.error(f"SQL extraction failed: {err}\n")
            return None

    def extract_excel(self, filepath: str, password: Optional[str] = None) -> Optional[Dict[str, pd.DataFrame]]:
        self.logger.info(f"Extracting Excel file: {filepath}")
        df_dict, sheet_list, _ = get_excel(filepath, password, logger=self.logger)
        if df_dict is None:
            self.logger.error(f"Failed to read Excel file: {filepath}.\n")
        return df_dict

    # -----------------------------------------------------
    # Transformations
    # -----------------------------------------------------
    #@staticmethod
    #def transform_headers(df: pd.DataFrame, header_idx: int, logger=None) -> pd.DataFrame:
    #    if logger: logger.info(f"Transforming headers using row {header_idx}")
    #    df.columns = df.iloc[header_idx].tolist()
    #    df = df.iloc[header_idx + 1:].reset_index(drop=True)
    #    if logger: logger.info(f"Header transformation complete. Columns: {df.columns.tolist()}")
    #    return df
    
    @staticmethod
    def transform_headers(df: pd.DataFrame, header_idx, logger=None) -> pd.DataFrame:
        """
        Use row `header_idx` as header row and drop rows up to it.
        IMPORTANT: if header_idx is None, '' or 0 (including '0') -> do NOT change the DataFrame and return it as-is.
        """
        # Early no-op cases: explicit "do nothing" values
        if header_idx is None or header_idx == '' or str(header_idx).strip() == '0':
            if logger:
                logger.info("transform_headers: header_idx is None, '' or 0 — leaving DataFrame unchanged.\n")
            return df

        # Try to convert to an integer index for header row
        try:
            header_idx_int = int(header_idx)
        except (TypeError, ValueError):
            if logger:
                logger.warning(f"transform_headers: invalid header index '{header_idx}' — leaving DataFrame unchanged.\n")
            return df

        # Validate range
        if header_idx_int < 0 or header_idx_int >= len(df):
            if logger:
                logger.warning(f"transform_headers: header index '{header_idx_int}' out of range — leaving DataFrame unchanged.\n")
            return df

        # Perform the header transform
        if logger:
            logger.info(f"Transforming headers using row {header_idx_int}")

        df_copy = df.copy()
        df_copy.columns = df_copy.iloc[header_idx_int].tolist()
        df_copy = df_copy.iloc[header_idx_int + 1 :].reset_index(drop=True)

        if logger:
            logger.info(f"Header transformation complete.\n")

        return df_copy


    @staticmethod
    def transform_column_names(df: pd.DataFrame, mapping: dict, logger=None) -> pd.DataFrame:
        #if logger: logger.info(f"Renaming columns based on mapping: {mapping}")
        df.rename(columns=mapping, inplace=True)
        for col in mapping:
            if mapping[col] not in df.columns:
                df[mapping[col]] = None
        if logger: logger.info("Column name transformation complete.\n")
        return df[list(mapping.values())]

    @staticmethod
    def transform_column_types(df: pd.DataFrame, type_map: dict, logger=None) -> pd.DataFrame:
        df_col_mapping = df.copy()
        for col, dtype in type_map.items():
            if col not in df_col_mapping:
                continue
            try:
                #if logger: logger.info(f"Converting column '{col}' to type '{dtype}'")
                if dtype == 'float':
                    df_col_mapping[col] = df_col_mapping[col].apply(lambda x: 0 if x == '' else x).astype(float)
                elif dtype == 'int':
                    df_col_mapping[col] = pd.to_numeric(df_col_mapping[col], errors='coerce').astype('Int64')
                elif dtype == 'datetime64[ns]':
                    df_col_mapping[col] = pd.to_datetime(df_col_mapping[col], errors='coerce')
                elif dtype == 'number':
                    df_col_mapping[col] = pd.to_datetime(df_col_mapping[col], errors='coerce')
                elif dtype == 'str':
                    df_col_mapping[col] = df_col_mapping[col].astype(str)
                else:
                    df_col_mapping[col] = df_col_mapping[col].astype(dtype)
            except Exception as e:
                if logger: logger.warning(f"Error converting column {col} to {dtype}: {e}")
        return df_col_mapping

    def extract_mapping(self, query: str, key_col: str, val_col: str) -> dict:
        df = self.extract_sql(query)
        if df is None:
            self.logger.error(f"No mapping found for query: {query}.\n")
            #return {}
            return None
        mapping = dict(zip(df[key_col], df[val_col]))
        #self.logger.info(f"Extracted {len(mapping)} mappings from database.\n")
        return mapping

    def transform_month_column(self, df: pd.DataFrame, query: str) -> pd.DataFrame:
        info = self.extract_sql(query)
        if info is None or info.empty:
            self.logger.warning("Month column configuration missing.")
            return df

        col, fmt = info.iloc[0]["pxcc_col_db"], info.iloc[0]["pxcc_format_raw"]
        if col not in df:
            self.logger.warning(f"Month column '{col}' not found in DataFrame.")
            df["month"] = None
            return df

        months = pd.to_datetime(df[col], format=fmt, errors='coerce').dt.strftime("%y%m").dropna().unique()
        if len(months) > 1:
            self.logger.warning(f"Multiple months detected: {months}")

        month_str = str(months[0]) if len(months) else None
        self.logger.info(f"Detected reporting month: {month_str}")
        df["month"] = month_str
        return df

    # -----------------------------------------------------
    # Main ETL
    # -----------------------------------------------------
    def run_etl(
        self,
        product: str,
        file_path: str,
        password: Optional[str],
        output_file: str,
        sheet: str,
        month: Optional[str] = None,
    ):
        message = f" Starting ETL for [{output_file}] "
        self.logger.info(message.center(80, "="))
        self.logger.info(f"Input file: {file_path}, Output pickle: {output_file}, Sheet: {sheet}")

        queries = {
            "config": f"SELECT * FROM pxcf_xls_config_file WHERE pxcf_refer_product = '{product}'",
            "header": f"SELECT DISTINCT pxcc_col_start_row FROM pxcc_xls_config_column WHERE pxcc_pkl_file = '{output_file}'",
            "mapping": f"SELECT pxcc_col_raw, pxcc_col_db FROM pxcc_xls_config_column WHERE pxcc_pkl_file = '{output_file}'",
            "types": f"SELECT pxcc_col_db, pxcc_col_type FROM pxcc_xls_config_column WHERE pxcc_pkl_file = '{output_file}'",
            "month_col": f"SELECT pxcc_format_raw, pxcc_col_db FROM pxcc_xls_config_column WHERE pxcc_pkl_file = '{output_file}' AND pxcc_report_mth = 1"
        }

        # Load config
        self.config = self.extract_sql(queries["config"])
        if self.config is None or self.config.empty:
            self.logger.error("Missing ETL configuration in database.\n")
            return None
        else:
            self.logger.info("ETL configuration loaded successfully.\n")

        # Load Excel
        self.excel_data = self.extract_excel(file_path, password)
        if self.excel_data is None or sheet not in self.excel_data:
            self.logger.error(f"Excel sheet '{sheet}' not found or failed to load.\n")
            return None

        df = self.excel_data[sheet]
        self.logger.info(f"Loaded sheet '{sheet}' with {df.shape[0]} rows and {df.shape[1]} columns.\n")
        
        # Transform headers
        header_info = self.extract_sql(queries["header"])
        if header_info is None:
            return None
        elif not header_info.empty:
            header_idx = int(header_info.iloc[0]["pxcc_col_start_row"])
            df = self.transform_headers(df, header_idx - 1, logger=self.logger)
        else:
            df.columns = df.columns.astype(str)
            
        # =====================================================
        # SPECIAL TRANSFORMATIONS (CAN, DEV, BTQC, etc.)
        # =====================================================
        df = apply_special_transformations(
            pkl_value=output_file,
            df_work=df,
            engine=self.db_engine,
            logger=self.logger
        )
        
        # =====================================================
        # PRECHECK — Compare Excel columns with PXCC mapping
        # =====================================================
        try:
            compare_pxcc_excel_simple(
                pkl_value=output_file,
                df_work=df,
                engine=self.db_engine
            )
            self.logger.info("Pre-check completed.\n")
        except Exception as e:
            self.logger.error(f"Pre-check failed for {output_file}: {e}")

        # Apply mappings and types
        col_mapping = self.extract_mapping(queries["mapping"], "pxcc_col_raw", "pxcc_col_db")
        if col_mapping is None:
            return None        
        
        col_types = self.extract_mapping(queries["types"], "pxcc_col_db", "pxcc_col_type")
        if col_types is None:
            return None        
        
        if col_mapping:
            df = self.transform_column_names(df, col_mapping, logger=self.logger)
        if col_types:
            df = self.transform_column_types(df, col_types, logger=self.logger)

        # Determine Month
        df = self.transform_month_column(df, queries["month_col"])
        if df is None:
            return None        

        # Ensure Month is string
        if "month" in df and not df["month"].empty:
            self.Month = str(df["month"].iloc[0])
        else:
            self.Month = str(month) if month is not None else "0"
        df["month"] = self.Month
        self.logger.info(f"Final Month assigned: {self.Month}")

        # Filter by month parameter if provided
        if month is not None:
            df = df[df["month"] == str(month)]
            self.logger.info(f"Filtered DataFrame by month={month}. Remaining rows: {len(df)}.\n")

        # Add metadata
        df["prmt_version"] = (f"{platform.node()}/{output_file}/{sheet}/{datetime.date.today().strftime('%Y%m%d')}_{df.shape[0]}_{df.shape[1]}")

        CONFIG_PKL = r"config/pkl/"
        # Ensure target folder exists
        #os.makedirs(product, exist_ok=True)
        os.makedirs(CONFIG_PKL, exist_ok=True)

        # Full path for the pickle file
        #output_path = os.path.join(product, output_file)
        output_path = os.path.join(CONFIG_PKL, output_file)

        # Save the DataFrame as pickle
        df.to_pickle(output_path)

        self.logger.info(f"ETL process complete. Pickle saved: {output_path}")

        # Optional: log the version from the DataFrame if column exists
        if 'prmt_version' in df.columns and not df['prmt_version'].empty:
            self.logger.info(f"Pickle version: {str(df['prmt_version'].iloc[0])}")
        #self.logger.info(f"===========================================================\n")

        return df

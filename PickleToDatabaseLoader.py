import os
import pandas as pd
import logging
from sqlalchemy import create_engine, text
from sqlalchemy.exc import SQLAlchemyError
from typing import Optional, Dict, List


class PickleToDatabaseLoader:
    """
    Loads data from pickle files into a database, then runs post-load queries.
    Configuration (pickle files and SQLs) is fetched dynamically from the database.
    """

    def __init__(self, root_folder: str, db_connection_string: str):
        self.root_folder = root_folder
        self.engine = self._create_engine(db_connection_string)
        self.queries = {}
        self.product_config = None

        # Unified logger for all operations
        self.logger = logging.getLogger(__name__)

    # -----------------------------------------------------
    # Helpers
    # -----------------------------------------------------
    @staticmethod
    def _create_engine(db_connection_string: str):
        """Create a SQLAlchemy engine."""
        try:
            return create_engine(db_connection_string)
        except SQLAlchemyError as e:
            raise RuntimeError(f"Database connection failed: {e}")

    def _safe_read_sql(self, query: str, engine) -> Optional[pd.DataFrame]:
        """Safely read SQL into DataFrame."""
        try:
            self.logger.debug(f"Running SQL query:\n{query}")
            df = pd.read_sql(query, engine)
            self.logger.debug(f"Query returned {len(df)} rows.")
            return df
        except SQLAlchemyError as e:
            self.logger.error(f"Database query failed: {e}\n{query}")
            return None

    def _safe_execute(self, query: str, engine) -> int:
        """Safely execute SQL and return affected rows."""
        try:
            with engine.begin() as conn:
                result = conn.execute(text(query))
                count = result.rowcount or 0
                #self.logger.info(f"Executed SQL ({count} rows affected).")
                return count
        except SQLAlchemyError as e:
            self.logger.error(f"Query execution failed: {e}\n{query}.\n")
            return 0

    # -----------------------------------------------------
    # Configuration loading
    # -----------------------------------------------------
    def load_product_config(self, query: str) -> Optional[Dict]:
        """Fetch product configuration (pxcf_xls_config_file row)."""
        self.logger.info("Fetching product configuration")
        df = self._safe_read_sql(query, self.engine)
        if df is None or df.empty:
            self.logger.warning("No product configuration found in database.\n")
            return None
            #return raise

        self.product_config = df.iloc[0].to_dict()
        self.logger.info(f"Loaded product configuration for: {self.product_config.get('pxcf_refer_product')}.\n")
        return self.product_config

    def get_pickle_files(self) -> List[str]:
        """Fetch list of pickle filenames for the product."""
        self.logger.info("Fetching pickle file list from configuration")
        query = self.queries["get_pickle_files"]
        df = self._safe_read_sql(query, self.engine)
        if df is None or df.empty:
            self.logger.warning("No pickle files found for this product.\n")
            return []
            #return raise

        pickle_files = df["pxcc_pkl_file"].dropna().tolist()
        self.logger.info(f"Retrieved pickle file list: {pickle_files}")
        return pickle_files

    # -----------------------------------------------------
    # Pickle handling
    # -----------------------------------------------------
    def load_pickles(self, pickle_files: List[str]) -> Optional[pd.DataFrame]:
        """Combine multiple pickle files into a single DataFrame."""
        self.logger.info(f"Loading {len(pickle_files)} pickle file(s)")
        dataframes = []

        for file in pickle_files:
            path = os.path.join(self.root_folder, file)
            if not os.path.exists(path):
                self.logger.warning(f"Missing pickle file: {path}")
                continue
            try:
                df = pd.read_pickle(path)
                dataframes.append(df)
                self.logger.info(f"Loaded {file} ({df.shape[0]} rows, {df.shape[1]} columns)")
            except Exception as e:
                self.logger.error(f"Failed to load {file}: {e}")

        if not dataframes:
            self.logger.error("No valid pickle data loaded. Skipping database insert.")
            return None

        combined = pd.concat(dataframes, ignore_index=True)
        self.logger.info(f"Combined pickle data shape: {combined.shape}.\n")
        return combined

    #def save_to_database(self, df: pd.DataFrame, table_name: str) -> None:
    #    """Append combined DataFrame into database table."""
    #    self.logger.info(f"Saving data to database table '{table_name}'...")
    #    try:
    #        df.to_sql(name=table_name, con=self.engine, if_exists="append", index=False)
    #        self.logger.info(f"Data successfully appended to '{table_name}' ({df.shape[0]} rows).")
    #    except SQLAlchemyError as e:
    #        self.logger.error(f"Failed to write to database: {e}")

    def delete_and_append_records(df, target_month, table_name, engine):
        try:
            # Delete records for the specified month
            delete_query = f"DELETE FROM {table_name} WHERE Month = '{target_month}' AND data_version = '1' AND action IS NULL"
            with engine.begin() as conn:
                conn.execute(delete_query)
            self.logger.info(f"Records for Month: {target_month} deleted successfully")
        except Exception as delete_error:
            self.logger.warning("Error deleting records:", delete_error)

        try:
            # Append new records to the table
            df.to_sql(con=engine, name=table_name, if_exists='append', index=False)
            print(df.columns)
            print(df.shape)
            print(f"Records: {target_month} appended successfully")
        except Exception as append_error:
            print("Error appending records:", append_error)


    # -----------------------------------------------------
    # SQL execution
    # -----------------------------------------------------
    def execute_product_queries(self, month: str) -> None:
        """Execute post-load queries (transformations, merges, etc.)."""
        self.logger.info(f"Executing post-load SQL queries for month {month}")
        query = self.queries["get_product_queries"]
        
        df_qry = self._safe_read_sql(query, self.engine)

        if df_qry is None or df_qry.empty:
            self.logger.warning("No post-load queries to execute.\n")
            return

        tbl = self.product_config.get("pxcf_table_name", "")
        for _, row in df_qry.iterrows():
            sql_template = row.get("pxcc_qry")
            if not sql_template:
                continue

            placeholders = {
                "col": row.get("pxcc_col_db", ""),
                "tbl": tbl,
                "mth": month,
            }
            try:
                formatted = sql_template.format(**placeholders)
                self.logger.info(formatted)
            except KeyError as e:
                self.logger.error(f"Skipping query (missing placeholder: {e})")
                continue

            affected = self._safe_execute(formatted, self.engine)
            self.logger.info(f"{affected} rows affected.\n")

    # -----------------------------------------------------
    # Main Orchestrator
    # -----------------------------------------------------
    def run(self, product_name: str, month: str) -> None:
        """Main entrypoint — runs the full Pickle → Database pipeline for a product and month."""
        self.logger.info(f"Starting Pickle to Database load for product '{product_name}', month {month}")

        # -----------------------------------------------------
        # Load product configuration
        # -----------------------------------------------------
        
        # Only the config query can use product_name
        self.queries = {
            "get_product_config": f"""
                SELECT * FROM pxcf_xls_config_file
                WHERE pxcf_refer_product = '{product_name}'
            """
        }

        # Load product config first
        config = self.load_product_config(self.queries["get_product_config"])
        if not config:
            self.logger.error(f"No configuration found for product '{product_name}'. Aborting.")
            return

        # Now that pxcf_id exists, build the remaining queries
        pxcf_id = config["pxcf_id"]
        self.queries.update({
            "get_pickle_files": f"""
                SELECT DISTINCT pxcc_pkl_file
                FROM pxcc_xls_config_column
                WHERE pxcc_pxcf_id = {pxcf_id}
                AND pxcc_pkl_file IS NOT NULL
            """,
            "get_product_queries": f"""
                SELECT * FROM pxcc_xls_config_column
                WHERE pxcc_pxcf_id = {pxcf_id}
                AND pxcc_qry IS NOT NULL AND pxcc_qry != ''
                ORDER BY pxcc_qry_order
            """,
        })
        
        # -----------------------------------------------------
        # Load & combine pickle data
        # -----------------------------------------------------
        pickle_files = self.get_pickle_files()
        if not pickle_files:
            self.logger.error("No pickle files retrieved. Skipping database load.")
            return

        df = self.load_pickles(pickle_files)
        if df is None or df.empty:
            self.logger.error("Combined dataframe is empty. Skipping database load.")
            return

        # -----------------------------------------------------
        # Delete & append records for this month
        # -----------------------------------------------------
        def delete_and_append_records(df, target_month, table_name, engine):
            try:
                delete_query = f"DELETE FROM {table_name} WHERE Month = '{target_month}' AND data_version = '1'"
                pd.read_sql_query(delete_query, engine)
                self.logger.info(f"Records for Month: {target_month} deleted successfully")
            except Exception as delete_error:
                self.logger.warning(f"Error deleting records: {delete_error}")

            try:
                df.to_sql(con=engine, name=table_name, if_exists='append', index=False)
                self.logger.info(f"Records for Month: {target_month} appended successfully ({df.shape[0]} rows).\n")
            except Exception as append_error:
                self.logger.error(f"Error appending records: {append_error}")

        delete_and_append_records(df, month, config["pxcf_table_name"], self.engine)

        # -----------------------------------------------------
        # Execute post-load queries
        # -----------------------------------------------------
        self.execute_product_queries(month)

        # -----------------------------------------------------
        # Apply product-specific filtering and restore table
        # -----------------------------------------------------
        
        def fetch_json(query, col_key, col_value, engine):
            try:
                temp = pd.read_sql_query(query, con=engine)
                #print("Query executed successfully!: ", query)

                json_map = temp.set_index(col_key)[col_value].to_dict()
                return json_map
                
            except SQLAlchemyError as e:
                print(f"An error occurred with SQLAlchemy: {e}")
                return None

            except Exception as e:
                print(f"An unexpected error occurred: {e}")
                return None       
            
        json_product_clause = fetch_json(
            f"SELECT pxcf_refer_product, pxcf_where_clause "
            f"FROM pxcf_xls_config_file "
            f"WHERE pxcf_id = {config['pxcf_id']} "
            f"AND (pxcf_month_end IS NULL OR pxcf_month_end ='')",
            'pxcf_refer_product',
            'pxcf_where_clause',
            self.engine
        )
        
        if json_product_clause is not None:
            def filter_and_restore_table(engine, tbl, mth, json_product_clause):
                first_key = list(json_product_clause.keys())[0]
                where_qry = json_product_clause[first_key]

                queries_dict = {
                    f"{first_key} - Create a temporary table with original data for {mth}": f"""
                        CREATE TEMPORARY TABLE temp_{tbl} AS 
                        SELECT * FROM {tbl} 
                        WHERE Month = {mth} AND data_version = 1 AND (action IS NULL OR action = '');
                    """,
                    f"{first_key} - Empty original table for {mth}": f"""
                        DELETE FROM {tbl} 
                        WHERE Month = {mth} AND data_version = 1 AND (action IS NULL OR action = '');
                    """,
                    f"{first_key} - Insert filtered data to original table after applying where_clause for {mth}": f"""
                        INSERT INTO {tbl} 
                        SELECT * FROM temp_{tbl} 
                        WHERE {where_qry}
                        AND Month = {mth} AND data_version = 1 AND (action IS NULL OR action = '');
                    """,

                    f"{first_key} - Drop temporary table after processing for {mth}": f"""
                        DROP TABLE IF EXISTS temp_{tbl};
                    """
                }

                try:
                    with engine.begin() as connection:
                        for qry_name, sql in queries_dict.items():
                            try:
                                result = connection.execute(text(sql))
                                affected_rows = result.rowcount
                                qry_txt = qry_name.ljust(90, ".")
                                logging.info(f"{qry_txt}: {affected_rows} rows updated")
                            except Exception as inner_e:
                                #logging.error(f"Query failed: {qry_name}\nSQL: {sql}\nError: {inner_e}")
                                logging.error(f"Query failed: {qry_name}\nError: {inner_e}")
                                raise  # Stop execution immediately
                        logging.info(f"All transactions completed.\n")
                except Exception as e:
                    logging.error(f"Transaction failed: {e}.\n")
                    #print(f"Transaction failed: {e}")

            filter_and_restore_table(
                engine=self.engine,
                tbl=config['pxcf_table_name'],
                mth=month,
                json_product_clause=json_product_clause
            )


        try:
            sp = f"CALL `_PRMS_INSM`('{month}', '{config['pxcf_table_name']}', '{month}')"
            with self.engine.begin() as connection:
                result = connection.execute(text(sp))
                affected_rows = result.rowcount
                logging.info(f"{affected_rows} rows updated")
        except Exception as e:
            logging.error(e)

        self.logger.info(f"Pickle to Database process completed for product '{product_name}'.\n")


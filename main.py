import sys
import json
import os
import difflib
import logging
from datetime import datetime, timedelta
from dateutil.relativedelta import relativedelta
from ExcelETLProcessor import ExcelETLProcessor
from PickleToDatabaseLoader import PickleToDatabaseLoader

# ==============================
# CONFIGURATION
# ==============================

prev_month_date = datetime.now() - relativedelta(months=1)
CURR_MONTH = {prev_month_date.strftime('%y%m')}

EXCEL_FOLDER = r"./2508"
#EXCEL_FOLDER = r"./{prev_month_date.strftime('%y%m')}"

DB_URI = "sqlite:///example.db"  # same DB for both ETL + DB loader
LOG_FOLDER = "logs"
CONFIG_FOLDER = r"config/"

# Global timestamp for this entire run (used for all log files)
RUN_TIMESTAMP = datetime.now().strftime("%Y%m%d_%H%M%S")
_LOGGER_CACHE = {}  # Cache of created loggers per product


# ==============================
# HELPER FUNCTIONS
# ==============================

def setup_logger(product_name):
    """Setup or reuse logger to print to terminal and write to file per product (one log per run)."""
    os.makedirs(LOG_FOLDER, exist_ok=True)
    log_filename = os.path.join(LOG_FOLDER, f"{product_name}_{RUN_TIMESTAMP}.log")

    # If logger already exists, reuse it (no reinitialization)
    if product_name in _LOGGER_CACHE:
        return _LOGGER_CACHE[product_name]

    # Clear existing root handlers before reconfiguring
    for handler in logging.root.handlers[:]:
        logging.root.removeHandler(handler)

    # Configure both console and file logging (append mode for reuse)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] - %(message)s",
        handlers=[
            logging.StreamHandler(sys.stdout),
            logging.FileHandler(log_filename, mode="a", encoding="utf-8"),
        ],
    )

    logger = logging.getLogger(product_name)
    logger.info("=" * 80)
    logger.info(f"Logger initialized for product: {product_name}")
    logger.info(f"Log file: {log_filename}")
    logger.info("=" * 80 + "\n") 

    # Cache this logger for future use
    _LOGGER_CACHE[product_name] = logger
    return logger


def load_json(json_path: str) -> dict:
    """Load and return JSON content from a file."""

    try:
        with open(json_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        print(f"Error: The file {json_path} was not found.")
        return {}  # Return an empty dict if file not found
    except json.JSONDecodeError:
        print(f"Error: The file {json_path} is not a valid JSON.")
        return {}  # Return an empty dict if JSON is malformed
    except Exception as e:
        print(f"An unexpected error occurred while loading the JSON file {json_path}: {e}")
        return {}


def get_previous_month_date() -> datetime:
    """Return a datetime object for the last day of the previous month."""
    today = datetime.today()
    first_of_this_month = today.replace(day=1)
    return first_of_this_month - timedelta(days=1)


def resolve_password(pwd_template: str, date_obj: datetime) -> str:
    """Replace date placeholders in password templates with previous-month values."""
    formats = {
        "{mmmyy}": date_obj.strftime("%b%y"),        # e.g. Sep25
        "{dd-mm-yy}": date_obj.strftime("%d-%m-%y"), # e.g. 30-09-25
        "{yyyymmdd}": date_obj.strftime("%Y%m%d"),   # e.g. 20250930
    }
    for pattern, value in formats.items():
        pwd_template = pwd_template.replace(pattern, value)
    return pwd_template


def normalize_name(name: str) -> str:
    """Normalize filename: lowercase, remove extension, spaces, and underscores."""
    return os.path.splitext(name.lower())[0].replace("_", "").replace(" ", "")

def find_most_similar_file(reference_name: str, file_list: list[str], threshold: float = 1.0) -> str | None:
    """
    Return the most similar filename from a list using difflib.SequenceMatcher.
    Only returns a match if similarity >= threshold.
    """
    if not file_list or not reference_name:
        return None

    ref_norm = normalize_name(reference_name)
    best_match = None
    best_score = 0.0

    for f in file_list:
        f_norm = normalize_name(f)
        score = difflib.SequenceMatcher(None, ref_norm, f_norm).ratio()

        # Boost score if filenames start or end similarly
        if f_norm.startswith(ref_norm) or f_norm.endswith(ref_norm):
            score += 0.1
            score = min(score, 1.0)  # cap at 1.0

        if score > best_score:
            best_score = score
            best_match = f

    # Only return if score meets threshold
    if best_score >= threshold:
        return best_match
    return None


def extract_month_from_folder(folder_path: str) -> str:
    """Extract month (e.g. '2508') from folder path like './2508'."""
    folder_name = os.path.basename(os.path.normpath(folder_path))
    return folder_name


# ==============================
# MAIN ETL FUNCTION
# ==============================

def process_json(json_path: str):
    """Process one JSON configuration for ETL input generation."""
    # print(f"Processing JSON configuration: {json_path}")

    data = load_json(json_path)
    excel_files = [f for f in os.listdir(EXCEL_FOLDER) if f.lower().endswith(".xlsx")]

    if not excel_files:
        print(f"No Excel files found in {EXCEL_FOLDER}")
        return

    prev_month_date = get_previous_month_date()
    month_value = extract_month_from_folder(EXCEL_FOLDER)
    loader = ExcelETLProcessor(root_folder=EXCEL_FOLDER, db_uri=DB_URI)

    etl_inputs = []
    for section, files in data.items():
        file_counter = 1
        for file_key, file_data in files.items():
            filename_key = f"filename{file_counter if file_counter > 1 else ''}"
            pwd_key = f"pwd{file_counter if file_counter > 1 else ''}"

            reference_filename = file_data.get(filename_key, "")
            pwd_template = file_data.get(pwd_key, "")
            pwd = resolve_password(pwd_template, prev_month_date)
            matched_file = find_most_similar_file(reference_filename, excel_files)

            for key, value in file_data.items():
                if key.startswith("pkl"):
                    etl_inputs.append({
                        "section": section,
                        "file": matched_file,
                        "pwd": pwd,
                        "pkl": key,
                        "sheet": value,
                        "month": month_value,
                    })
            file_counter += 1

    # print(f"Generated ETL input rows: {len(etl_inputs)}")

    etl_outputs = []
    for row in etl_inputs:

        # Always initialize logger early
        product_logger = setup_logger(row['section'])

        if not row['file']:
            product_logger.warning(f"No matching Excel file for {row['pkl']}")
            product_logger.warning(f"Skipped pickle creation for {row['pkl']} (empty or failed).\n")
            continue

        excel_path = os.path.join(EXCEL_FOLDER, row['file'])

        try:
            df = loader.run_etl(
                row['section'],
                excel_path,
                password=row['pwd'],
                output_file=row['pkl'],
                sheet=row['sheet'],
                month=row['month']
            )

            if df is None:
                product_logger.error(f"ETL for product '{row['section']}' failed — skipping this file")
                product_logger.info("=" * 80 + "\n")
                continue

            product_logger.info(f"Pickle created: {row['pkl']} ({df.shape[0]} rows)")
            product_logger.info("=" * 80 + "\n")

            etl_outputs.append({
                "product": row['section'],
                "pickle": row['pkl'],
                "month": row['month']
            })

        except Exception as e:
            product_logger.error(f"ETL failed for {row['file']} → {e}")
            product_logger.error(f"ETL for product '{row['section']}' failed — skipping this file")
            product_logger.info("=" * 80 + "\n")


    # -----------------------------------------------------
    # Run Pickle → Database Loader
    # -----------------------------------------------------
    if etl_outputs:
        message = f" Starting Pickle-to-Database load phase "
        product_logger.info(message.center(80, "="))

        db_loader = PickleToDatabaseLoader(
            #root_folder=EXCEL_FOLDER,
            root_folder=row['section'],
            db_connection_string=DB_URI
        )

        processed_products = set()

        for item in etl_outputs:
            product = item["product"]
            month = item["month"]

            if product not in processed_products:
                product_logger = setup_logger(product)
                #product_logger.info(f"Loading pickles for product '{product}' into database...")
                
                # List all .pkl files in the product folder
                product_folder = row['section']
                if os.path.exists(product_folder):
                    pkl_files = [f for f in os.listdir(product_folder) if f.lower().endswith(".pkl")]
                    if pkl_files:
                        product_logger.info(f"Pickle files found in folder '{product_folder}': {pkl_files}.\n")
                    else:
                        product_logger.error(f"No pickle files found in folder '{product_folder}'.\n")
                else:
                    product_logger.error(f"Product folder '{product_folder}' does not exist.\n")                
                
                try:
                    db_loader.run(product_name=product, month=month)
                    processed_products.add(product)
                    #product_logger.info(f"Database load completed for {product}")
                except Exception as e:
                    product_logger.error(f"Database load failed for {product}: {e}")

        #print("All Pickle-to-Database loads completed successfully.\n")
    else:
        product_logger.error("No pickles were generated; skipping database load.")


# ==============================
# ENTRY POINT
# ==============================

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python main.py <json_file>")
        sys.exit(1)

    json_file = sys.argv[1]
    #if not os.path.exists(json_file):
    #    print(f"Error: JSON file not found → {json_file}")
    #    sys.exit(1)

    if not os.path.exists(json_file):
        # Try prepending CONFIG_FOLDER if not absolute path
        json_file = os.path.join(CONFIG_FOLDER, sys.argv[1])

    if not os.path.exists(json_file):
        print(f"Error: JSON file not found → {json_file}")
        sys.exit(1)

    process_json(json_file)

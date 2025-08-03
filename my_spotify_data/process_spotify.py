import pandas as pd
from pandas import ExcelWriter
import json
import os
from datetime import datetime
import logging
import sys
import requests

# 1. Setup Logging
logging.basicConfig(
    filename='spotify_processing.log',
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger()

# 2. Function to load JSON file
def load_json_file(file_path):
    try:
        with open(file_path, 'r', encoding='utf-8') as file:
            data = json.load(file)
        logger.info(f"Successfully loaded '{file_path}'")
        return data
    except FileNotFoundError:
        logger.error(f"File '{file_path}' not found")
        print(f"Error: File '{file_path}' not found.")
        return None
    except json.JSONDecodeError:
        logger.error(f"Invalid JSON in '{file_path}'")
        print(f"Error: Invalid JSON in '{file_path}'.")
        return None
    except Exception as e:
        logger.error(f"Error loading '{file_path}': {e}")
        print(f"Error loading '{file_path}': {e}")
        return None

# 3. Function to process listening history JSON
def process_listening_history(file_path):
    data = load_json_file(file_path)
    if data is None:
        return None
    
    df = pd.json_normalize(data)
    if df.empty:
        logger.warning(f"No data found in '{file_path}'")
        print(f"Warning: No data in '{file_path}'.")
        return None
    
    logger.info(f"Columns in '{file_path}': {list(df.columns)}")
    print(f"Columns in '{file_path}': {list(df.columns)}")
    
    column_mapping = {
        'endTime': 'ts',
        'artistName': 'artist_name',
        'trackName': 'track_name',
        'msPlayed': 'ms_played',
        'platform': 'platform',
        'reasonStart': 'reason_start',
        'reasonEnd': 'reason_end',
        'shuffle': 'shuffle',
        'skipped': 'skipped'
    }
    
    available_columns = {k: v for k, v in column_mapping.items() if k in df.columns}
    df = df[list(available_columns.keys())].rename(columns=available_columns)
    
    if 'ts' in df.columns:
        df['ts'] = pd.to_datetime(df['ts'], errors='coerce')
    if 'ms_played' in df.columns:
        df['ms_played'] = pd.to_numeric(df['ms_played'], errors='coerce')
    
    logger.info(f"Processed '{file_path}' with {len(df)} rows")
    return df

# 4. Function to process YourLibrary.json
def process_your_library(file_path):
    data = load_json_file(file_path)
    if data is None or 'tracks' not in data:
        logger.warning(f"No valid tracks data in '{file_path}'")
        return None
    
    tracks = data['tracks']
    df = pd.json_normalize(tracks)
    if df.empty:
        logger.warning(f"No tracks found in '{file_path}'")
        return None
    
    column_mapping = {
        'uri': 'spotify_track_uri',
        'track': 'track_name',
        'artist': 'artist_name',
        'album': 'album_name'
    }
    
    available_columns = {k: v for k, v in column_mapping.items() if k in df.columns}
    df = df[list(available_columns.keys())].rename(columns=available_columns)
    
    logger.info(f"Processed '{file_path}' with {len(df)} tracks")
    return df

# 5. Function to impute missing values
def impute_missing_values(df):
    categorical_cols = ['platform', 'reason_start', 'reason_end', 'shuffle', 'skipped']
    for col in categorical_cols:
        if col in df.columns:
            mode_value = df[col].mode()[0] if not df[col].mode().empty else 'unknown'
            df[col] = df[col].fillna(mode_value)
            logger.info(f"Imputed '{col}' with mode: {mode_value}")

    if 'ms_played' in df.columns:
        median_value = df['ms_played'].median()
        df['ms_played'] = df['ms_played'].fillna(median_value)
        logger.info(f"Imputed 'ms_played' with median: {median_value}")

    text_cols = ['track_name', 'artist_name', 'album_name', 'spotify_track_uri']
    for col in text_cols:
        if col in df.columns:
            df[col] = df[col].fillna('Unknown')
            logger.info(f"Imputed '{col}' with 'Unknown'")

    if 'ts' in df.columns:
        initial_rows = len(df)
        df = df.dropna(subset=['ts'])
        dropped_rows = initial_rows - len(df)
        if dropped_rows > 0:
            logger.warning(f"Dropped {dropped_rows} rows with missing 'ts' values")
            print(f"Warning: Dropped {dropped_rows} rows with missing 'ts' values")

    return df

# 6. Main processing function with error handling for file saving
def process_spotify_data(folder_path, output_file='combined_spotify_history.xlsx', spotify_access_token=None):
    logger.info(f"Starting processing for folder: {folder_path}")
    print(f"Processing folder: {folder_path}")
    
    history_files = ['StreamingHistory_music_0.json', 'StreamingHistory_music_1.json']
    library_file = 'YourLibrary.json'
    
    history_dfs = []
    for file_name in history_files:
        file_path = os.path.join(folder_path, file_name)
        if os.path.exists(file_path):
            df = process_listening_history(file_path)
            if df is not None:
                history_dfs.append(df)
        else:
            logger.warning(f"'{file_name}' not found in folder")
            print(f"Warning: '{file_name}' not found.")
    
    if not history_dfs:
        logger.error("No history files loaded. Aborting.")
        print("Error: No history files loaded. Aborting.")
        return
    
    combined_history = pd.concat(history_dfs, ignore_index=True)
    logger.info(f"Combined history: {len(combined_history)} rows")
    print(f"Combined history: {len(combined_history)} rows")
    print(f"History columns: {list(combined_history.columns)}")
    
    library_path = os.path.join(folder_path, library_file)
    library_df = process_your_library(library_path) if os.path.exists(library_path) else None
    
    target_columns = [
        'spotify_track_uri', 'ts', 'platform', 'ms_played', 'track_name',
        'artist_name', 'album_name', 'reason_start', 'reason_end', 'shuffle', 'skipped'
    ]
    
    if library_df is not None:
        print(f"Library columns: {list(library_df.columns)}")
        combined_history = combined_history.merge(
            library_df[['spotify_track_uri', 'track_name', 'artist_name', 'album_name']],
            on=['track_name', 'artist_name'],
            how='left',
            suffixes=('', '_library')
        )
        combined_history.drop(columns=[col for col in combined_history.columns if col.endswith('_library')], inplace=True)
        logger.info(f"Enriched with YourLibrary: {len(library_df)} tracks")
        print(f"Enriched with YourLibrary: {len(library_df)} tracks")
    
    for col in target_columns:
        if col not in combined_history.columns:
            combined_history[col] = pd.NA
    
    combined_history = impute_missing_values(combined_history)
    final_df = combined_history[target_columns]
    final_df = final_df.drop_duplicates(subset=['ts', 'track_name', 'artist_name'], keep='last')
    final_df['ts'] = final_df['ts'].dt.strftime('%d-%m-%Y %H:%M')
    
    # Try saving to the original location, fall back to a temp location if permission denied
    default_output_path = os.path.join(folder_path, output_file)
    try:
        with ExcelWriter(default_output_path, engine='openpyxl') as writer:
            final_df.to_excel(writer, sheet_name='Spotify_History', index=False)
            worksheet = writer.sheets['Spotify_History']
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if cell.value is not None:
                            max_length = max(max_length, len(str(cell.value)))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        logger.info(f"Data saved to '{default_output_path}'")
        print(f"Data successfully processed and saved to '{default_output_path}'")
    except PermissionError as e:
        logger.error(f"Permission denied saving to '{default_output_path}': {e}")
        print(f"Error: Permission denied saving to '{default_output_path}'. Trying alternate location...")
        
        # Fallback to a local temp directory
        temp_dir = os.path.join(os.path.expanduser("~"), "Desktop", "temp_spotify_output")
        os.makedirs(temp_dir, exist_ok=True)
        temp_output_path = os.path.join(temp_dir, output_file)
        
        try:
            with ExcelWriter(temp_output_path, engine='openpyxl') as writer:
                final_df.to_excel(writer, sheet_name='Spotify_History', index=False)
                worksheet = writer.sheets['Spotify_History']
                for column in worksheet.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if cell.value is not None:
                                max_length = max(max_length, len(str(cell.value)))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)
                    worksheet.column_dimensions[column_letter].width = adjusted_width
            
            logger.info(f"Data saved to fallback location '{temp_output_path}'")
            print(f"Data successfully saved to fallback location '{temp_output_path}'. Please move it manually if needed.")
        except Exception as e:
            logger.error(f"Failed to save to fallback location: {e}")
            print(f"Error: Failed to save to fallback location: {e}")
            return
    
    print(f"\nFinal Data Statistics:")
    print(f"Total rows: {len(final_df)}")
    print(f"Columns: {list(final_df.columns)}")
    print(f"Missing values per column:\n{final_df.isnull().sum()}")
    logger.info(f"Final stats - Rows: {len(final_df)}, Columns: {list(final_df.columns)}")

if __name__ == "__main__":
    if len(sys.argv) > 1:
        folder_path = sys.argv[1]
    else:
        folder_path = input("Enter the path to your 'My_spotify_data' folder (e.g., C:/Users/Me/My_spotify_data): ")
    
    if not os.path.isdir(folder_path):
        logger.error(f"Invalid folder path: {folder_path}")
        print(f"Error: '{folder_path}' is not a valid directory.")
        sys.exit(1)
    
    spotify_access_token = input("Enter Spotify API access token (leave blank if not using): ").strip() or None
    process_spotify_data(folder_path, spotify_access_token=spotify_access_token)
    print("Processing complete. Check 'spotify_processing.log' for details.")
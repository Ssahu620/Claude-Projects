import pandas as pd
import os


def load_file(file_path: str) -> pd.DataFrame:
    """Load a file into a pandas DataFrame based on its extension."""
    ext = os.path.splitext(file_path)[1].lower()

    loaders = {
        ".csv": pd.read_csv,
        ".tsv": lambda f: pd.read_csv(f, sep="\t"),
        ".xlsx": pd.read_excel,
        ".xls": pd.read_excel,
        ".json": pd.read_json,
        ".parquet": pd.read_parquet,
    }

    if ext not in loaders:
        raise ValueError(f"Unsupported file format: {ext}. Supported: {list(loaders)}")

    df = loaders[ext](file_path)
    print(f"Loaded '{file_path}': {df.shape[0]} rows x {df.shape[1]} columns")
    return df


if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Usage: python file_upload.py <file_path>")
        sys.exit(1)

    df = load_file(sys.argv[1])
    print(df.head())

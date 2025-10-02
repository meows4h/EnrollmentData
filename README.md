# Enrollment Data Gathering Script
This script takes in the Pre-Purchasing spreadsheet and specifically aims to process the data for each book specific to a course and total the enrollment amounts of total seats, as well as actual seats taken per book, per course.

## Getting Started
To install the required Python libraries, use the `install.bat` file, it will automatically run the command:
```pip install -r requirements.txt```

Subsequently after installing the libraries, to run the script, use the `run.bat` file. This will run the command for the primary script:
```python main.py```

## Script Usage
Prior to running the script, ensure that the input file is named `input.xlsx` and is placed in the same folder as the script (assuming the `config.ini` has not been changed).

Within the main folder, to run the script, use either `run.bat` or open Command Prompt, navigate to the folder directory using the `cd` (change directory) command, and run `python main.py`.

The first question it will ask is for the name of the sheet being processed, often this will look like something like "Fall25" or "Summer25", etc. Input which sheet is looking to be processed.

It may state that the output file already exists. If you're sure you're fine with overwriting it, input `y` in as prompted.

It should then output a file named `output.xlsx` that will have two sheets, a `non-campus` and `campus` sheet, both of which used the same information, but one splits up each book or class section listing into their own row.

If it crashes or has any serious issues following this, please reach out to Rox Beecher to correct it.

### Config File
- `Debug`: `True` or `False` (Enables output that shows extra checks)
- `InputDir`: Directory; i.e. C:/Users/<user>/Downloads/<file>, if left blank, looks in same folder (What file to search for the input file within)
- `InputFile`: File Name; i.e. input.xlsx (Specific name of file to input)
- `OutputDir`: Directory; if left blank, outputs to same folder
- `OutputFile`: File Name; i.e. output.xlsx (Specific name of file to output)
#!/usr/bin/env python
# This script takes the Fedscope RAW data file for March 2025 and puts it together
# and then spits out an excel file for every agency and sub-agency.  Download the zip
# from OPM, extract it here, and run the script after installing pandas and xlsxwriter
# It should build the files from there.

import os
import re

import pandas as pd

# For the March 2025 data, first we shell script the 3 txt files into one:
# sed -i '1d' March_2025_Employment_2.txt
# sed -i '1d' March_2025_Employment_2.txt
# cat March_2025_Employment_1.txt March_2025_Employment_2.txt March_2025_Employment_3.txt >> consolidated.txt


# And let's just have AI lazy convert those shell scripts into python code to do the above.
def convert_shell_commands(file1, file2, file3, output_file):
    """Converts the given shell commands into Python.

    Args:
        file1 (str): The first file name.
        file2 (str): The second file name.
        file3 (str): The third file name.
        output_file (str): The output file name.
    """

    # Delete the first line of each file using a simple approach (reading and writing)
    with open(file2, "r") as f:
        lines = f.readlines()
    with open(file2, "w") as f:
        f.writelines(lines[1:])  # Write all lines except the first

    with open(file3, "r") as f:
        lines = f.readlines()
    with open(file3, "w") as f:
        f.writelines(lines[1:])

    # Concatenate the files into a single file
    with (
        open(file1, "r") as f1,
        open(file2, "r") as f2,
        open(file3, "r") as f3,
        open(output_file, "w") as outfile,
    ):
        for line in f1:
            outfile.write(line)
        for line in f2:
            outfile.write(line)
        for line in f3:
            outfile.write(line)


# Example usage (replace with your actual file names):
file1 = "March_2025_Employment_1.txt"
file2 = "March_2025_Employment_2.txt"
file3 = "March_2025_Employment_3.txt"
output_file = "consolidated.txt"

convert_shell_commands(file1, file2, file3, output_file)

# End of AI prep stuff - back to pandas, sorting and splitting out.

hr_data = pd.read_csv("consolidated.txt", sep="|", low_memory=False)

# Filter out NaN Agencies as we don't know where these people work.
hr_data.dropna(subset=["AGYT"], inplace=True)

# Put columns in order and drop a bunch we don't need or are redundant
hr_data = hr_data[
    [
        "AGYT",
        "AGYSUBT",
        "AGELVLT",
        "EDLVLT",
        "LOS",
        "OCC",
        "OCCT",
        "OCCFAMT",
        "SUPERVIST",
        "STATET",
        "COUNTRYT",
        "GRD",
    ]
]

# If you want to write the whole thing to a 2M line file, this works.
# hr_data.to_csv("main.csv.gz")
# And then if you want to not do the processing above, you can use the intermediate file
# as the import.
# hr_data = pd.read_csv("main.csv.gz")

# Let's create files/agency and subagency if they don't exist
if not os.path.exists("files/agency"):
    os.makedirs("files/agency")
if not os.path.exists("files/subagency"):
    os.makedirs("files/subagency")

# This finds all unique agencies and then extracts
# them  into their own Excel files.
unique_agency = hr_data["AGYT"].unique()
for agency in unique_agency:
    print(agency)
    agency_data = hr_data[hr_data["AGYT"].str.contains(agency)]
    # print(agency_data)
    # This line assures the filename is "legal" - gets rid of / etc.
    agency = re.sub(r"[/\\?%*:|\"<>\x7F\x00-\x1F]", "-", agency)
    agency_data.to_excel(f"files/agency/{agency}.xlsx")

# Same thing, this time with the sub-agency components
# Yes, you could get fancy and loop these together but this is
# more verbose for people looking to modify this.
hr_data.dropna(subset=["AGYSUBT"], inplace=True)
unique_subagency = hr_data["AGYSUBT"].unique()
for subagency in unique_subagency:
    print(subagency)
    subagency_data = hr_data[hr_data["AGYSUBT"].str.contains(subagency)]
    # print(subagency_data)
    # This line assures the filename is "legal" - gets rid of / etc.
    subagency = re.sub(r"[/\\?%*:|\"<>\x7F\x00-\x1F]", "-", subagency)
    subagency_data.to_excel(f"files/subagency/{subagency}.xlsx")

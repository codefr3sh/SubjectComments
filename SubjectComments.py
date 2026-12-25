"""
Created by:    Philip van Schalkwyk
Contact:       philiplvans@gmail.com
Last updated:  2022-03-10

This script is used to automatically generate subject comments for English, based on:
    - Task Scores
    - Final quarter mark
    - Misc. comments such as additional reading required, or being a pleasure in class

A Pandas dataframe is created from a CSV file to generate the comments.
Output is written to an XLS file.
Templates will be created to display how the CSV file used as input is supposed to look.

Further enhancements can make provision for other subjects, this can just be added to the check_sub function and
a {subject} keyword can be added to the comment field.

Additional enhancements include:    - GUI

"""
import pandas as pd
import random
from pathlib import Path
import os
import xlsxwriter
import yagmail
import shutil
from datetime import datetime
from creds import *  # Used for mail address and password


# Variables for all the different files and folders that will be used to read and write data
# Set the current working directory to the folder in which the file is contained
CWD = os.path.join(os.getcwd(), "DATA")
CSV_DIR = os.path.join(CWD, "CSV_FILES")
OUT_DIR = os.path.join(CWD, "OUTPUT")
COMMENT_DIR = os.path.join(CWD, "COMMENT_SOURCE")
ARCHIVE_DIR = os.path.join(CWD, "ARCHIVE")
CSV_ARCHIVE_DIR = os.path.join(CSV_DIR, "ARCHIVE")

# File Variables
FAIL_F = os.path.join(COMMENT_DIR, "1_fail.txt")
CARE_F = os.path.join(COMMENT_DIR, "2_careful.txt")
SATIS_F = os.path.join(COMMENT_DIR, "3_satisfactory.txt")
GOOD_F = os.path.join(COMMENT_DIR, "4_good.txt")
EXCEL_F = os.path.join(COMMENT_DIR, "5_excellent.txt")
ASS_F = os.path.join(COMMENT_DIR, "6_assessmentfail.txt")
PLEASURE_F = os.path.join(COMMENT_DIR, "7_pleasure.txt")
ATT_F = os.path.join(COMMENT_DIR, "8_attention.txt")
DISRUPT_F = os.path.join(COMMENT_DIR, "9_disrupt.txt")
READ_F = os.path.join(COMMENT_DIR, "10_read.txt")

# Mail Attachment List
ATTACH_LIST = []


# Main function
# TODO: Investigate proper variable name best practices and refactor code

def main():
    create_directories()
    processed_csvs = []
    class_dirs = []

    # Iterate through CSV files in input directory
    for file in sorted(Path(CSV_DIR).glob("*.csv")):
        class_path = file.name[:-4]
        if not is_supported_class(class_path):
            print(f"Warning: skipped {file.name}, the filename must contain ENG and either FAL or HL")
            continue
        df = csv_to_dataframe(file)

        # Create variables to point to the locations of the first assignment and the final mark
        f_task = int(df.columns.get_loc("Number")) + 1
        f_index = int(df.columns.get_loc("FINAL"))

        # Check whether output directory exists, create it if it does not exist
        validate_output_directory(OUT_DIR, class_path)
        class_dir = os.path.join(OUT_DIR, class_path)
        remove_txt_files(class_dir)

        # Iterate through the data in the Pandas dataframe and create subject comments based on specified criteria
        for row in df.itertuples(index=False):
            txt_file_s = txt_file_string(OUT_DIR, class_path, row.Surname, row.Nickname, row.Number)
            with open(txt_file_s, 'w') as txt_f:
                sname = row.Nickname
                # Check gender of student and assign correct pronouns
                gender = str(row.Sex).strip().upper()
                if gender not in ("M", "F"):
                    txt_f.write("!!!CHECK SEX, PRONOUNS MAY BE WRONG!!! - ")
                boy_girl = pn_boy_girl(gender)
                he_she = pn_he_she(gender)
                He_She = pn_He_She(gender)
                him_her = pn_him_her(gender)
                his_her = pn_his_her(gender)
                His_Her = pn_His_Her(gender)

                # Check if ENG is in the filename, if it is, continue to check for FAL and HL
                # This leaves room to check for other subjects as well in the future
                check_sub(class_path, row, txt_f, sname, he_she, He_She, him_her, his_her, His_Her, boy_girl)

                # Create comments for failed assignments
                fail_task(f_task, f_index, df, row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl)

                # Functions for other general comments, e.g.
                # Pleasure in class, read more, disruptive, need to pay more attention
                pleas_com(row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl)
                atten_com(row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl)
                disrupt_com(row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl)
                read_com(row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl)

        processed_csvs.append(file)
        class_dirs.append(class_dir)

    if not processed_csvs:
        print("No CSV files to process")
        return

    # Write outputs to an excel file and delete the intermediate TXT data
    txt_to_xls([os.path.basename(d) for d in class_dirs], class_dirs)

    # Create list of attachments to send and send the mail
    attachment_list(class_dirs)
    if not send_mail():
        print("Nothing was archived. The comments are in the OUTPUT folder and the CSV files are still in place.")
        return

    # Move contents of Comment Output and CSV to an Archive Folder
    # The timestamp keeps files from earlier runs with the same class name
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    move_to_archive(class_dirs, timestamp)
    csv_to_archive(processed_csvs, timestamp)


# Helper Functions
# Create the working folders if they do not exist
def create_directories():
    for directory in (CSV_DIR, OUT_DIR, ARCHIVE_DIR, CSV_ARCHIVE_DIR):
        os.makedirs(directory, exist_ok=True)


# Check that the filename identifies a subject and level that comments can be generated for
def is_supported_class(class_path_p):
    name = class_path_p.upper()
    return "ENG" in name and ("FAL" in name or "HL" in name)


# Remove TXT files left behind by an earlier run that did not finish
def remove_txt_files(class_dir_p):
    for file in Path(class_dir_p).glob("*.txt"):
        os.remove(file)


# Marks must be fractions from 0 to 1. Returns None if the mark is blank or "A" (absent),
# and raises a ValueError if it is not a valid mark.
def parse_mark(mark_p):
    if pd.isna(mark_p) or str(mark_p).strip().upper() in ("", "A"):
        return None
    mark = float(mark_p)
    if not 0 <= mark <= 1:
        raise ValueError(f"Mark out of range: {mark_p}")
    return mark


# Function to create text file string
def txt_file_string(txt_dir_p, class_path_p, surname_p, nickname_p, number_p):
    return str(f"{txt_dir_p}/{class_path_p}/{surname_p}_{nickname_p}_{number_p}.txt")


# Several functions to output pronouns based on gender marked in spreadsheet
def pn_boy_girl(gender_p):
    return "boy" if gender_p == 'M' else "girl"


def pn_he_she(gender_p):
    return "he" if gender_p == 'M' else "she"


def pn_He_She(gender_p):
    return "He" if gender_p == 'M' else "She"


def pn_him_her(gender_p):
    return "him" if gender_p == 'M' else "her"


def pn_his_her(gender_p):
    return "his" if gender_p == 'M' else "her"


def pn_His_Her(gender_p):
    return "His" if gender_p == 'M' else "Her"


# Read CSV file into a dataframe, top row is the header, encoding is used because of symbols
# such as ô, é, and ê.
def csv_to_dataframe(csv_file_p):
    df = pd.read_csv(csv_file_p, header=0, encoding="ISO-8859-1")
    return df


# Validate the existence of the output folders, if non-existent, create them
def validate_output_directory(txt_dir_p, class_path_p):
    if not os.path.exists(f"{txt_dir_p}/{class_path_p}"):
        os.mkdir(f"{txt_dir_p}/{class_path_p}")


# Reads the final mark of the student and writes general subject comments
# to a text file depending on the mark achieved.
# Two separate functions, one for home language, one for additional language with different criteria
def gen_eng_fal(f_mark_p, txt_f_p, sname_p, he_she_p, He_She_p, him_her_p, his_her_p, His_Her_p, boy_girl_p):
    if str(f_mark_p) == "A":
        txt_f_p.write("!!!NO FINAL MARK!!! - ")
    elif float(f_mark_p) < .4:
        txt_f_p.write(rand_line(FAIL_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))
    elif float(f_mark_p) < .5:
        txt_f_p.write(rand_line(CARE_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))
    elif float(f_mark_p) < .6:
        txt_f_p.write(rand_line(SATIS_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))
    elif float(f_mark_p) < .8:
        txt_f_p.write(rand_line(GOOD_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))
    else:
        txt_f_p.write(rand_line(EXCEL_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))


def gen_eng_hl(f_mark_p, txt_f_p, sname_p, he_she_p, He_She_p, him_her_p, his_her_p, His_Her_p, boy_girl_p):
    if str(f_mark_p) == "A":
        txt_f_p.write("!!!NO FINAL MARK!!! - ")
    elif float(f_mark_p) < .5:
        txt_f_p.write(rand_line(FAIL_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))
    elif float(f_mark_p) < .55:
        txt_f_p.write(rand_line(CARE_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))
    elif float(f_mark_p) < .6:
        txt_f_p.write(rand_line(SATIS_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))
    elif float(f_mark_p) < .8:
        txt_f_p.write(rand_line(GOOD_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))
    else:
        txt_f_p.write(rand_line(EXCEL_F, sname_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p))


# Function to determine the subject, and if it is a language subject, whether it is Home Language or Additional Language
def check_sub(class_path, row, txt_f, sname, he_she, He_She, him_her, his_her, His_Her, boy_girl):
    try:
        f_mark = parse_mark(row.FINAL)
    except ValueError:
        txt_f.write(f"!!!CHECK FINAL MARK ({row.FINAL})!!! - ")
        return
    if f_mark is None:
        f_mark = "A"
    if "ENG" in class_path.upper():
        if "FAL" in class_path.upper():
            gen_eng_fal(f_mark, txt_f, sname, he_she, He_She, him_her, his_her, His_Her, boy_girl)
        elif "HL" in class_path.upper():
            gen_eng_hl(f_mark, txt_f, sname, he_she, He_She, him_her, his_her, His_Her, boy_girl)


# Function to determine whether student failed a task, writes output to file
def fail_task(f_task, f_index, df, row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl):
    assignment_count = f_task
    while assignment_count < f_index:
        ass_name = str(df.columns[assignment_count])
        try:
            mark = parse_mark(row[assignment_count])
        except ValueError:
            txt_f.write(f"!!!CHECK MARK FOR {ass_name} ({row[assignment_count]})!!! - ")
            mark = None
        if mark is not None and mark < .4:
            txt_f.write(rand_line(ASS_F, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl, ass_name))
        assignment_count += 1


# Functions for other general comments.
# More functions can be added later if it is required
def pleas_com(row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl):
    if str(row.Pleasure).upper() == "X":
        txt_f.write(rand_line(PLEASURE_F, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl))


def atten_com(row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl):
    if str(row.Attention).upper() == "X":
        txt_f.write(rand_line(ATT_F, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl))


def disrupt_com(row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl):
    if str(row.Disruption).upper() == "X":
        txt_f.write(rand_line(DISRUPT_F, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl))


def read_com(row, txt_f, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl):
    if str(row.Read).upper() == "X":
        txt_f.write(rand_line(READ_F, sname, he_she, He_She, his_her, His_Her, him_her, boy_girl))


# Calls a random line from the chosen comment file.
# Formatted variables are defined for interaction within text file
def rand_line(f_name, s_name_p, he_she_p, He_She_p, his_her_p, His_Her_p, him_her_p, boy_girl_p, ass_name_p=""):
    with open(f_name) as in_file:
        lines = in_file.read().splitlines()
        comment = random.choice(lines).strip().format(sname=s_name_p,
                                                      he_she=he_she_p,
                                                      He_She=He_She_p,
                                                      his_her=his_her_p,
                                                      His_Her=His_Her_p,
                                                      him_her=him_her_p,
                                                      boy_girl=boy_girl_p,
                                                      ass_name=ass_name_p)
        # End with one space so that comments do not run into each other
        return comment + " "


# Function to write output to XLSX file and remove TXT files
def txt_to_xls(subname, subpath):
    sub_index = 0
    while sub_index < len(subname):
        row = 0
        col = 0
        workbook = xlsxwriter.Workbook(f"{subpath[sub_index]}/{subname[sub_index]}.xlsx")
        worksheet = workbook.add_worksheet()
        worksheet.set_column("A:A", 40)
        worksheet.set_column("B:B", 200)
        for file in Path(subpath[sub_index]).glob("*.txt"):
            with open(file, encoding="ISO-8859-1", mode="r") as txt_file:
                worksheet.write(row, col, file.name[:-4])
                worksheet.write(row, col + 1, file.read_text())
                row += 1
            os.remove(file)
        workbook.close()
        sub_index += 1


# Function to create list of attachments to mail
def attachment_list(class_dirs_p):
    for class_dir in class_dirs_p:
        ATTACH_LIST.append(os.path.join(class_dir, f"{os.path.basename(class_dir)}.xlsx"))


# Function to send the email to the end-user, returns True if it was sent
def send_mail():
    try:
        # initializing the server connection
        yag = yagmail.SMTP(user=s_mail, password=password)
        # sending the email
        yag.send(to=r_mail,
                 subject=subject,
                 contents=mail_body,
                 attachments=ATTACH_LIST)
        print("Email sent successfully")
        return True
    except Exception as error:
        print(f"Error, email was not sent: {error!r}")
        return False


# Function to move Comment XLS files to an archive folder after the mail was sent
def move_to_archive(class_dirs_p, timestamp_p):
    for class_dir in class_dirs_p:
        shutil.move(class_dir, os.path.join(ARCHIVE_DIR, f"{os.path.basename(class_dir)}_{timestamp_p}"))


# Move input CSV files to an Archive folder
def csv_to_archive(csv_files_p, timestamp_p):
    for file in csv_files_p:
        shutil.move(str(file), os.path.join(CSV_ARCHIVE_DIR, f"{file.stem}_{timestamp_p}.csv"))


# Run main program
if __name__ == "__main__":
    main()

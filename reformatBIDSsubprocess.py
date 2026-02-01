# import collections
# import win32com.client as win32
# from datetime import datetime

#### PYINSTALLER COMMAND: conda run pyinstaller -F -n reformatter --add-binary ".\dcm2niix.exe;." --add-data ".\mri_icon.ico;." -i ".\mri_icon.ico" --hidden-import openpyxl.cell._writer reformatBIDSsubprocess.py


import gzip
import sys
import math
import tarfile
import tkinter as tk
import subprocess
import pandas as pd
import xlwings as xw
from tkinter import Label, filedialog, messagebox, font, ttk
from pathlib import Path
from threading import *

def quit():
    sys.exit()

def format_measurement_name(folder: str, ses_id: str, sub_id: str):
    if folder.startswith("cookie_fMRI_AP"):
        return sub_id + "_" + ses_id + "_task_cookie_bold_AP"
    elif folder.startswith("cookie_fMRI_PA"):
        return sub_id + "_" + ses_id + "_task_cookie_bold_PA"
    elif folder.startswith("fluency_fMRI_AP-2"):
        return sub_id + "_" + ses_id + "_task_fluency_bold_AP-2"
    elif folder.startswith("fluency_fMRI_AP"):
        return sub_id + "_" + ses_id + "_task_fluency_bold_AP"
    elif folder.startswith("fluency_fMRI_PA"):
        return sub_id + "_" + ses_id + "_task_fluency_bold_PA"
    elif folder.startswith("naming_fMRI_AP"):
        return sub_id + "_" + ses_id + "_task_naming_bold_AP"
    elif folder.startswith("naming_PA"):
        return sub_id + "_" + ses_id + "_task_naming_bold_PA"
    elif folder.startswith("rest_AP"):
        return sub_id + "_" + ses_id + "_task_rest_bold_AP"
    elif folder.startswith("rest_PA"):
        return sub_id + "_" + ses_id + "_task_rest_bold_PA"
    elif folder.startswith("structural"):
        return sub_id + "_" + ses_id + "_structural"
    else:
        return sub_id + "_" + ses_id + "_" + folder

def format_measurement_folder(old_name: str):
    if old_name == "MR fMRI_siemens_Cookie_AP":
        return "cookie_fMRI_AP"
    elif old_name == "MR fMRI_siemens_Cookie_PA":
        return "cookie_fMRI_PA"
    elif old_name == "MR fMRI_siemens_Fluen_AP":
        return "fluency_fMRI_AP"
    elif old_name == "MR fMRI_siemens_Fluen_AP-2":
        return "fluency_fMRI_AP-2"
    elif old_name == "MR fMRI_siemens_Fluen_PA":
        return "fluency_fMRI_PA"
    elif old_name == "MR fMRI_siemens_PicName_AP":
        return "naming_fMRI_AP"
    elif old_name == "MR fMRI_siemens_PicName_PA":
        return "naming_fMRI_PA"
    elif old_name == "MR rsfMRI_siemens_AP":
        return "rest_fMRI_AP"
    elif old_name == "MR rsfMRI_siemens_PA":
        return "rest_fMRI_PA"
    elif old_name == "MR t1_mprage_0.8mm":
        return "T1w"
    elif old_name == "MR t2_...": # FIXME
        return "T2w"
    else:
        return old_name.split(" ")[1]

# credit to maf88 (https://stackoverflow.com/a/66552066) for deletion logic
def rmtree(f: Path):
    if f.is_file():
        f.unlink()
    else:
        for child in f.iterdir():
            rmtree(child)
        f.rmdir()

def find_next_bids(last_highest_bids: str):
    split_name = last_highest_bids.split("-")
    last_num_raw = split_name[1]
    last_num = int(last_num_raw)
    next_num = last_num + 1
    next_num_str = str(next_num)
    if len(next_num_str) > 2:
        return ""
    if len(next_num_str) == 1:
        next_num_str = "0" + next_num_str
    return split_name[0] + "-" + next_num_str

# DONE: replace dicom2nifti with dcm2niix and figure out the json sidecar!
# DONE: implement MULTIthreading so it's faster - with a queue for threads working on diff .tar files? or unzip everything then have a queue for the reformatting? need to focus on eliminatng race conditions.
# TODO: could also multithread the unzipping?
# DONE: fix second branch!
# DONE: either update on entry field change or *don't allow edits in it*
# DONE TO THE BEST OF MY ABILITY: implement cancellation from mainloop so all threads stop!
# TODO: allow user-defined compression level?
# TODO: get rid of some of the excel opening errors, or make more informative
# TODO: MVC structure
# TODO: logging
# TODO: write case study!
# TODO: error check when entry field is used.
# DONE: allow resizing (so entry field resizes with it!)

## TODO: fix folder structure. ses-PXXX -> struc, func, misc -> jsons and niftis
## TODO: work out how to sync multiple Psessions per subject.
## TODO: fix t1 file names

#####
#  get situated in our directory and set up metadata
#####

# setup vars, file/dir references
root_dir = Path(__file__).parent
init_search_dir = root_dir
resp_src = ""
resp_dest = ""
src_dir = None
dest_dir = None
mri_protocol = None
pseud_pnums = None
participants = None
part_df = None
pseud_bids = None
sheet_participants = None
book_participants = None

print("========= BIDS Imaging File Reformatter: INM-1 Ataxia 2024 Project =========\n\nSelect source directory (containing .tar files from server) and destination directory (where the BIDS-formatted system will be located) in the input window.\n\nOptionally, select MRI Protocol and Participant Data spreadsheets to sort the imaging data by subject BIDS ID. If any subject has not been assigned a BIDS ID in the Participant Data spreadsheet, this will be added when you hit 'Reformat!'.\nIf this option is not selected, each file will be converted into .nii.gz format and placed in an individual session folder under the directory './unknown-subject.'\n\nYou may also decide whether existing folders with the same P-number as the files in the source directory will be overwritten. Finally, you can decide whether the working files (folders containing .dcm files) created during the reformatting process will be deleted once reformatting is complete. If this is toggled off, all working files will be located under a folder starting './ataxia...' under the corresponding session folder.\n")

# function for each other widget to call to update if start button should be clickable.
def check_ready(button: tk.Button):
    global src_dir
    global dest_dir
    global mri_protocol
    global pseud_pnums
    global participant_browse_button
    global pseud_bids
    basics = src_dir and dest_dir
    if WITH_PARTICIPANT_KEY.get():
        if basics and mri_protocol and pseud_pnums and participants and pseud_bids:
            button.configure(state="normal")
            return True
        else:
            button.configure(state="disabled")
            return False
    else:
        if basics:
            button.configure(state="normal")
            return True
        else:
            button.configure(state="disabled")
            return False

# Get absolute path to resource, works for dev and for PyInstaller
def resource_path(raw_path):
    relative_path = Path(raw_path)
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = Path(sys._MEIPASS)
    except Exception:
        base_path = Path.absolute(root_dir).resolve()

    return Path.joinpath(base_path, relative_path)

# create setup window
root = tk.Tk(screenName=None)
root.minsize(400, 300)
root.title("Ataxia 2024 Study BIDS Reformatter")
root.resizable(False, False)
root.iconbitmap(resource_path("mri_icon.ico"))
window = tk.Frame(root)
window.grid(sticky="nesw")
prog = tk.Frame(root)
progbar = ttk.Progressbar(prog, orient="horizontal", length=200, mode="indeterminate", maximum=100)
proglabel = Label(prog, text="Setting up...")
thread_event = Event()

def on_closing_during():
    if messagebox.askokcancel("Quit", "Do you want to quit?\n\nThis may interrupt the process before the directory is properly formatted, and the process may take a few minutes to stop safely. If you'd like to stop immediately, press Ctrl+C in the terminal."):
        thread_event.set()
        root.destroy()
        quit()

def on_closing_normal():
    root.destroy()
    quit()

def reformat_helper(progress_label: Label, to_format: list):
    global thread_event
    for session in to_format:
        if thread_event.is_set():
            return
        progress_label.config(text=f"Reformatting directories...", wraplength=350)
        progress_label.pack()
        # for each dest_ses (containing folders we extracted)...
        source_folder = session.parent
        # get to the root of it (where there be DICOMs)
        # FIXME: doesn't work if there's more than one folder in session folder?
        # (i.e. if there's already folders from a previous reformat)
        # COULD implement a DFS algo
        # or could just delete the whole folder before i start if I'm overwriting.
        while not any(Path.glob(source_folder, "*.dcm")):
            for subfolder in source_folder.iterdir():
                if Path.is_dir(subfolder):
                    source_folder = subfolder

        # the source_folder is the first MR... folder. go UP
        source_folder = source_folder.parent
        # now the source_folder is the folder with all the MR... folders in it

        # get path of destination subject folder
        subject = session.parent.parent
        
        for measurement in source_folder.iterdir():
            if thread_event.is_set():
                return
            # for each measurement of the session, create folder + compress
            if (not measurement.name.startswith("MR")) or measurement.name.startswith("MR localizer"):
                continue

            # create measurement folder inside session folder
            new_folder = Path.joinpath(session.parent, format_measurement_folder(measurement.name))
            if not Path.exists(new_folder):
                Path.mkdir(new_folder)
            else:
                rmtree(new_folder)
                Path.mkdir(new_folder)
            new_name = format_measurement_name(new_folder.name, session.parent.name, subject.name)
            # new_name_path = Path.joinpath(new_folder, new_name)
            # convert .dcm files to .nii - store alongside .json?
            # dcm2niix command:
            # dcm2niix -b y ba -z y -o [outputfolder] -f [name] [inputfolder]
            subprocess.run([resource_path("dcm2niix.exe"), "-b", "y", "ba", "-v", "n", "-z", "y", "-o", new_folder, "-f", new_name, measurement.absolute()], shell=False)

def do_extract_reformat(progress_label: Label, progress_bar: ttk.Progressbar,
                pnums_to_bids: dict, src_dir, dest_dir):
    # want to perform whole reformatting situation in here so mainloop can continue!
    global thread_event
    
    # if no derivatives folder in dest_dir, create one
    dest_derivs = Path.joinpath(dest_dir, "derivatives")
    if not Path.exists(dest_derivs):
        Path.mkdir(dest_derivs)

    # if no rawdata folder in dest_dir, create one
    dest_raw = Path.joinpath(dest_dir, "rawdata")
    if not Path.exists(dest_raw):
        Path.mkdir(dest_raw)

    #####
    #  find subject folder and extract .tar of each session
    #####

    missing_pnums = []
    to_format = []
    to_delete = []

    # TODO: if missing_pnums not empty, alert user at end that
    # there are sessions not in the spreadsheets!

    for file in src_dir.iterdir(): # sorted = chron. order
        if thread_event.is_set():
            return
        if file.is_file() and file.suffix == ".tar":
            # check if we have a subject folder for the correct BIDS ID/pseud
            pnum = file.stem.split('_')[0]
            if pnum in pnums_to_bids:
                dest_sub = Path.joinpath(dest_raw, pnums_to_bids[pnum])
            else:
                missing_pnums.append(pnum)
                dest_sub = Path.joinpath(dest_raw, "unknown_subject")

            # now we make a folder for the individual session.
            # might write a way to make it 01, 02, 03 and so on if helpful?
            # just gonna use the existing session IDs (P numbers) for now
            dest_ses = Path.joinpath(dest_sub, "ses-" + pnum)
            
            if not Path.exists(dest_sub):
                Path.mkdir(dest_sub)
                Path.mkdir(dest_ses)
            else:
                if not Path.exists(dest_ses):
                    Path.mkdir(dest_ses)
                elif not OVERWRITE_EXISTING.get():
                    # if it exists and we aren't overwriting, skip to next .tar
                    continue
                else:
                    rmtree(dest_ses)
                    Path.mkdir(dest_ses)

            progress_label.config(text=f"Extracting participant data for Session {pnum}...")
            progress_label.pack()

            # open and extract folders from .tar
            opened_tar = tarfile.open(file.absolute())
            opened_tar.extractall(dest_ses, filter=None)
            to_format.append(Path.joinpath(dest_ses, "ataxia_" + pnum))
            to_delete.append(Path.joinpath(dest_ses, "ataxia_" + pnum))
            opened_tar.close()

    #####
    #  start reformatting the extracted directories
    #####

    # for loop to split to_format into smaller lists for threads
    num_tasks = len(to_format)
    num_workers = min(num_tasks, 8)
    tasks_per = math.round(num_tasks / max(1, num_workers))
    threads = []
    for i in range(0,num_workers-1):
        start_index = i * tasks_per
        end_index = min(num_tasks, start_index + tasks_per)
        section = to_format[start_index:end_index]
        curr_thread = Thread(target=reformat_helper, args=(proglabel, section))
        threads.append(curr_thread)
        curr_thread.start()

    # use current thread as last worker?
    start_index = (num_workers - 1) * tasks_per
    end_index = num_tasks
    section = to_format[start_index:end_index]
    reformat_helper(proglabel, section)

    # for loop to wait for other threads to join
    for curr_thread in threads:
        curr_thread.join()

    # THEN go on to cleanup
    if DELETE_TEMPS.get():
        progress_label.config(text="Cleaning up...")
        progress_label.pack()
        for folder in to_format:
            rmtree(folder)

    # present "finished!" window
    progress_label.config(text="Reformatting complete!")
    print("\n Reformat complete! You may quit safely.")
    root.protocol("WM_DELETE_WINDOW", on_closing_normal)
    progress_label.pack()
    progress_bar.destroy()

    #### ideas: (# TODO)
    # tell them how many sessions were successfully formatted
    # tell them how many bids IDs were missing (so we used pseuds)
    # tell them how many PNums were missing from sheets entirely (would be under unknown_subject, bc we have no pseud for them).

def threading():
    global src_dir
    global dest_dir
    global thread_event

    # Call work function
    window.destroy()
    prog.place(relx=.5, rely=.5, anchor="c")
    progbar.pack()
    proglabel.pack()

    # if using participant data, map participants to sessions
    if WITH_PARTICIPANT_KEY.get():
        if not sheet_participants == None:
            resp_confirm = messagebox.askokcancel(title="Start reformatting", message="Reformatting this data may edit your Participant Data file to fill in missing BIDS IDs.\n\nPress OK to confirm and begin reformatting.")
            if not resp_confirm:
                return
            my_range = sheet_participants.range('B2')
            my_range.options(ndim=1, transpose=True).value = part_df["BIDS"].to_list()
            book_participants.save()
            book_participants.close()

        # map P numbers to BIDS ID of the patient in the session
        pnums_to_bids = {}
        for pseud, pnums in pseud_pnums.items():
            if pseud in pseud_bids:
                for pnum in pnums:
                    pnums_to_bids[pnum] = pseud_bids[pseud]
            else:
                for pnum in pnums:
                    pnums_to_bids[pnum] = pseud
    else:
        pnums_to_bids = {}
    
    progbar.start()
    root.protocol("WM_DELETE_WINDOW", on_closing_during)
    t1=Thread(target=do_extract_reformat, args=(proglabel, progbar, pnums_to_bids, src_dir, dest_dir))
    t1.start()

WITH_PARTICIPANT_KEY = tk.BooleanVar()
WITH_PARTICIPANT_KEY.set(True)
OVERWRITE_EXISTING = tk.BooleanVar()
DELETE_TEMPS = tk.BooleanVar()
DELETE_TEMPS.set(True)

# Start button
start_button = tk.Button(window, text="Reformat!", command=threading)

src_dest_frame = tk.Frame(window)
src_dest_frame["relief"] = "ridge"
src_dest_frame["borderwidth"] = 2
src_dest_frame.pack(expand=True, fill="x", anchor="ne", padx=5, pady=5)
src_dest_frame.columnconfigure(1, weight="1")

session_label = Label(src_dest_frame, text="Session Data", font=font.nametofont("TkHeadingFont"))
session_label.grid(row=0, column=1)

#### Directory selection for source folder
src_label = Label(src_dest_frame, text="Source Folder:", anchor="w", justify="left")
src_label.grid(row=1, column=0)

src_entry = tk.Entry(src_dest_frame)
# src_entry.config(state='readonly')
src_entry.insert(0, resp_src)
src_entry.grid(row=1, column=1, sticky="ew")

src_tip = Label(src_dest_frame, text="Select the directory containing the .tar files of unformatted imaging data.", fg="gray", font=font.nametofont("TkSmallCaptionFont"))
src_tip.grid(row=2, column=0, columnspan=3)

def ask_src_dir():
    global resp_src
    global src_dir
    global init_search_dir
    # ask user for path to source directory
    resp_src = filedialog.askdirectory(title="Choose source directory", initialdir=init_search_dir)
    if len(resp_src) > 0:
        src_entry.delete(0, tk.END)
        src_entry.insert(0, resp_src)
        src_dir = Path(resp_src)
        init_search_dir = src_dir
    check_ready(start_button)

src_browse_button = tk.Button(src_dest_frame, text="Browse...", command=ask_src_dir)
src_browse_button.grid(row=1, column=2, padx=10)

#### Directory selection for destination folder
dest_label = Label(src_dest_frame, text="Destination Folder:", anchor="w", justify="left")
dest_label.grid(row=3, column=0, sticky="w")

dest_entry = tk.Entry(src_dest_frame)
# dest_entry.config(state='readonly')
dest_entry.grid(row=3, column=1, sticky="ew")

dest_tip = Label(src_dest_frame, text="Select the directory where the reformatted files should be saved.", fg="gray", font=font.nametofont("TkSmallCaptionFont"))
dest_tip.grid(row=4, column=0, columnspan=3)

def ask_dest_dir():
    global resp_dest
    global dest_dir
    global init_search_dir
    # ask user for path to source directory
    response = filedialog.askdirectory(title="Choose destination directory", initialdir=init_search_dir)
    if len(response) > 0:
        resp_dest = response
        dest_entry.delete(0, tk.END)
        dest_entry.insert(0, resp_dest)
        dest_dir = Path(resp_dest)
        init_search_dir = dest_dir
    check_ready(start_button)

dest_browse_button = tk.Button(src_dest_frame, text="Browse...", command=ask_dest_dir)
dest_browse_button.grid(row=3, column=2, padx=10)

#### Participant Data selection
part_frame = tk.Frame(window)
part_frame["relief"] = "ridge"
part_frame["borderwidth"] = 2

part_label = Label(part_frame, text="Participant Data", font=font.nametofont("TkHeadingFont"))
part_label.grid(row=0, column=1)

#### Select MRI Protocol file
mri_prot_label = Label(part_frame, text="MRI Protocol:", anchor="w", justify="left")
mri_prot_label.grid(row=1, column=0)

mri_prot_entry = tk.Entry(part_frame)
# mri_prot_entry.config(state='readonly')
mri_prot_entry.grid(row=1, column=1, sticky="ew")

mri_prot_tip = Label(part_frame, text="Select the MRI Protocol file (.csv or .xlsx).", fg="gray", font=font.nametofont("TkSmallCaptionFont"))
mri_prot_tip.grid(row=2, column=0, columnspan=3)

resp_mri_protocol = ""

def ask_mri_prot():
    global mri_protocol
    global pseud_pnums
    global init_search_dir
    # ask user for path to source directory
    resp_mri_protocol = filedialog.askopenfilename(title="Select MRI Protocol", initialdir=init_search_dir)

    if len(resp_mri_protocol) > 0:
        mri_protocol = Path(resp_mri_protocol)

        # make sure user has picked a .xlsx/.csv file
        if not mri_protocol.suffix == ".xlsx" and not mri_protocol.suffix == ".csv":
            mri_protocol = None
            resp_mri_protocol = ""
            messagebox.showwarning(title="Incorrect filetype", message="File selected was not a .xlsx or .csv file.")
            check_ready(start_button)
            return
        
        # update entry box
        mri_prot_entry.delete(0, tk.END)
        mri_prot_entry.insert(0, resp_mri_protocol)

        # open mri sheet and add info to dict
        if mri_protocol.suffix == ".csv":
            mri_df = pd.read_csv(mri_protocol, usecols=[0, 3], names=["pseud", "pnum"], skiprows=[0,1,2])
        else:
            mri_df = pd.read_excel(mri_protocol, usecols="A,D", names=["pseud", "pnum"], skiprows=[0,1])

        pseud_pnums = dict()
        for row in mri_df.itertuples():
            if (row.pnum == ""):
                continue
            if row.pseud in pseud_pnums:
                pseud_pnums[row.pseud].append(row.pnum)
            else:
                pseud_pnums.update({row.pseud: [row.pnum]})
    check_ready(start_button)

mri_prot_browse_button = tk.Button(part_frame, text="Browse...", command=ask_mri_prot)
mri_prot_browse_button.grid(row=1, column=2, padx=10)

#### Select Participant Data
participant_label = Label(part_frame, text="Participant Data:", anchor="w", justify="left")
participant_label.grid(row=3, column=0, sticky="w")

participant_entry = tk.Entry(part_frame)
# participant_entry.config(state='readonly')
participant_entry.grid(row=3, column=1, sticky="ew")

participant_tip = Label(part_frame, text="Select the Participant Data (Teilnehmende) file, in .csv or .xlsx format. Excel may prompt you for the password. Please open the file in write mode and do not close it until after reformatting is complete: if there are missing BIDS IDs, pressing 'Reformat' will generate IDs and add them to the file.", wraplength="350p", padx=4, fg="gray", font=font.nametofont("TkSmallCaptionFont"))
participant_tip.grid(row=4, column=0, columnspan=3)

resp_participants = ""

def ask_participant():
    global participants
    global part_df
    global pseud_bids
    global sheet_participants
    global book_participants
    global init_search_dir
    # ask user for path to source directory
    resp_participants = filedialog.askopenfilename(title="Select Participants", initialdir=init_search_dir)

    if len(resp_participants) < 1:
        check_ready(start_button)
        return
    
    participants = Path(resp_participants)

    if not participants.suffix == ".xlsx" and not participants.suffix == ".csv":
        participants = None
        resp_participants = ""
        messagebox.showwarning(title="Incorrect filetype", message="File selected was not a .xlsx or .csv file.")
        check_ready(start_button)
        return
    
    #update entry box
    participant_entry.delete(0, tk.END)
    participant_entry.insert(0, resp_participants)

    # open participants sheet
    if participants.suffix == ".csv":
        part_df = pd.read_csv(participants, usecols=[0, 1], names=["Pseudonym", "BIDS"], skiprows=[0], encoding="latin-1")
    else:
        # xlwings opens excel and prompt password from user.
        # (or, if already open/unlocked, attaches to open workbook)
        try:
            if xw.apps.count > 0:
                curr_app = xw.apps.active
                if participants.name not in [i.fullname for i in curr_app.books]:
                    book_participants = curr_app.books.open(participants.name)
                else:
                    book_participants = xw.books[participants.name]
            else:
                curr_app = xw.App()
                book_participants = curr_app.books.open(participants)
        except:
            participants = None
            resp_participants = ""
            participant_entry.delete(0, tk.END)
            messagebox.showerror("Excel API Error", "An error occurred while trying to access the Excel file. Try closing the Excel App and try again.")
            check_ready(start_button)
            return
        # then need to use xlwings to read the sheet into pandas
        # because pandas can't use xlrd to read pw-protected sheets
        sheet_participants = book_participants.sheets[0]
        part_df = sheet_participants.range('A1').options(pd.DataFrame, header=1, index=1, expand='table').value

    # read sheet into dataframe and dict and generate BIDS IDs
    pseud_bids = dict()
    missing_bids = []
    highest_pat_bids = "sub_pat-00"
    highest_con_bids = "sub_con-00"
    for row in part_df.itertuples():
        if not ((type(row.BIDS) == str) and row.BIDS.startswith("sub")):
            missing_bids.append(row)
        else:
            pseud_bids[row[0]] = row.BIDS
            # if pseud starts with E, it's a control
            if str(row[0]).startswith("E"):
                highest_con_bids = max(highest_con_bids, str(row.BIDS))
            # if pseud starts with F, it's a patient
            elif str(row[0]).startswith("F"):
                highest_pat_bids = max(highest_pat_bids, str(row.BIDS))

    for subject_row in sorted(missing_bids):
        if (subject_row[0]).startswith("E"):
            # find the next control BIDS ID
            new_bids = find_next_bids(highest_con_bids)
            part_df.loc[subject_row[0], "BIDS"] = new_bids
            highest_con_bids = new_bids
            pseud_bids[subject_row[0]] = new_bids
        elif (subject_row[0]).startswith("F"):
            # find the next patient BIDS ID
            new_bids = find_next_bids(highest_pat_bids)
            part_df.loc[subject_row[0], "BIDS"] = new_bids
            highest_pat_bids = new_bids
            pseud_bids[subject_row[0]] = new_bids
    check_ready(start_button)

participant_browse_button = tk.Button(part_frame, text="Browse...", command=ask_participant)
participant_browse_button.grid(row=3, column=2, padx=10)

def activate_participant_data():
    if WITH_PARTICIPANT_KEY.get():
        # activate "participant data" section
        part_label.configure(state="normal")
        mri_prot_label.configure(state="normal")
        mri_prot_tip.configure(state="normal")
        mri_prot_entry.configure(state="normal")
        mri_prot_browse_button.configure(state="normal")
        participant_label.configure(state="normal")
        participant_tip.configure(state="normal")
        participant_entry.configure(state="normal")
        participant_browse_button.configure(state="normal")
    else:
        # grey out "participant data" section
        part_label.configure(state="disabled")
        mri_prot_label.configure(state="disabled")
        mri_prot_tip.configure(state="disabled")
        mri_prot_entry.configure(state="disabled")
        mri_prot_browse_button.configure(state="disabled")
        participant_label.configure(state="disabled")
        participant_tip.configure(state="disabled")
        participant_entry.configure(state="disabled")
        participant_browse_button.configure(state="disabled")
    check_ready(start_button)

# checkbox to toggle using participant data to format
pk_check = tk.Checkbutton(window, text="Use Participant Data to format sessions", variable=WITH_PARTICIPANT_KEY, onvalue=True, offvalue=False, command=activate_participant_data)
pk_check.select()
pk_check.pack(anchor="w")

part_frame.pack(expand=True, fill="x", anchor="ne", padx=5, pady=5)
part_frame.columnconfigure(1, weight="1")

# Overwrite settings
ow_check = tk.Checkbutton(window, text="Overwrite existing session files with same P number", variable=OVERWRITE_EXISTING, onvalue=True, offvalue=False)
ow_check.pack(anchor="w")

# Overwrite settings
deltemp_check = tk.Checkbutton(window, text="Delete extracted folders after reformatting is complete", variable=DELETE_TEMPS, onvalue=True, offvalue=False)
deltemp_check.pack(anchor="w")

# place start button
start_button.pack(anchor="e", padx=8, pady = 8)

check_ready(start_button)

window.mainloop()
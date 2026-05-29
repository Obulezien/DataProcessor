import glob
import os
import sys
import traceback
import linecache
from threading import *
import time
from prettytable import PrettyTable
import numpy
from dateutil.parser import parse
from dateutil.parser import ParserError
import pandas as pd
import openpyxl
import tkinter as tk
from tkinter import *
from tkinter import Tk, filedialog, messagebox as mb, ttk
from tkinter.filedialog import askopenfile
import customtkinter as ck
from customtkinter import CTkImage
from tkcalendar import Calendar, DateEntry
from PIL import ImageTk, Image
import xlrd
import datetime as dt
from datetime import date, datetime, timedelta
from dateutil.relativedelta import relativedelta
import numpy as np
import openpyxl



class DataExplorer(ck.CTk):
    def __init__(self):
        super().__init__()

        width = 850
        height = 400
        x = (self.winfo_screenwidth()//2-(width//2))
        y = (self.winfo_screenheight()//2-(height//2))
        self.geometry('{}x{}+{}+{}'.format(width, height, x, y))

        self.title('Data processor v1.0')
        # self.iconbitmap('images/icon.gif')
        self.frame_1 = ck.CTkFrame(self)
        self.frame_1.pack(pady=(20, 10), padx=20, fill='both', expand=True)

        self.progress_string = ck.StringVar()
        self.choose_button = ck.CTkButton(self.frame_1, command=lambda: Thread(target=self.load_excel_files).start(), text='Import files', width=120,
                                         font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white')
        self.choose_button.place(x=5, y=5)

        self.choose_button = ck.CTkButton(self.frame_1, command=lambda: Thread(target=self.convert_csv_to_xlsx).start(), text='csv_to_xlsx', width=120,
                                          font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white')
        self.choose_button.place(x=185, y=5)

        # self.analysis_lbl = ck.CTkLabel(self.frame_1, text='Analysis section', width=160, font=('Century Gothic', 15, 'bold'))
        # self.analysis_lbl.place(x=365, y=30)

        # create date choosers
        self.entry_status_date_range_lbl = ck.CTkLabel(self.frame_1, font=('Century Gothic', 12, 'bold'),
                                                       text='Pick a date range for analysis', width=210)
        self.entry_status_date_range_lbl.place(x=360, y=0)

        self.Startdate_lbl = ck.CTkLabel(self.frame_1, text='Startdate', font=('Century Gothic', 12, 'italic'), width=80)
        self.Startdate_lbl.place(x=370, y=20)

        self.startdate = ck.StringVar()
        self.Startdate_box = DateEntry(self.frame_1, date_pattern='dd/mm/yyyy', width=16, font=('Century Gothic', 12, 'bold'), background="magenta3",
                                       textvariable=self.startdate, foreground="white", bd=9)
        self.Startdate_box.place(x=565, y=58)

        self.Enddate_lbl = ck.CTkLabel(self.frame_1, text='Enddate', font=('Century Gothic', 12, 'italic'), width=80)
        self.Enddate_lbl.place(x=500, y=20)
        self.enddate = ck.StringVar()
        self.Enddate_box = DateEntry(self.frame_1, date_pattern='dd/mm/yyyy', width=16, font=('Century Gothic', 12, 'bold'),
                                     background="magenta3", textvariable=self.enddate, foreground="white", bd=5)
        self.Enddate_box.place(x=765, y=58)

        self.VLdate_lbl = ck.CTkLabel(self.frame_1, text='VL_Enddate', font=('Century Gothic', 12, 'italic'), width=80)
        self.VLdate_lbl.place(x=630, y=20)
        self.vldate = ck.StringVar()
        self.VLdate_box = DateEntry(self.frame_1, date_pattern='dd/mm/yyyy', width=16,
                                     font=('Century Gothic', 12, 'bold'),
                                     background="magenta3", textvariable=self.vldate, foreground="white", bd=5)
        self.VLdate_box.place(x=960, y=58)

        self.underline_hdl = ttk.Separator(self.frame_1, orient='horizontal')
        self.underline_hdl.place(x=530, y=95, width=650)

        self.file_combo_lbl = ck.CTkLabel(self.frame_1, text='View list of imported files:', width=160)
        self.file_combo_lbl.place(x=5, y=50)

        self.filenames = []
        self.file_combo_box = ck.CTkComboBox(self.frame_1, values=self.filenames, command=self.get_sheets, state='readonly', width=300)
        self.file_combo_box.place(x=5, y=75)

        search_icon = PhotoImage(file='images/search_icon.png')
        merge_icon = PhotoImage(file='images/merge_icon2.png')
        track_icon = PhotoImage(file='images/track_patient_icon2.png')
        self.download_icon = PhotoImage(file='images/download_icon4.png')
        # self.img_label = ck.CTkLabel(image=self.download_icon)
        # resize_search = search_icon.subsample(1,1)
        self.art_error_handler = ck.CTkButton(self.frame_1, image=search_icon, compound=LEFT, fg_color='#3495eb', text_color='white',
                                              command=lambda: Thread(target=self.find_art_error).start(),
                                              text='Find ART Errors', width=160, font=('Century Gothic', 13, 'bold'))
        self.art_error_handler.place(x=390, y=75)

        self.sheet_list = []
        # self.selected_sheet = ck.StringVar()
        self.sheet_combo_lbl = ck.CTkLabel(self.frame_1, text='View list of worksheets in selected file:', width=150)
        self.sheet_combo_lbl.place(x=5, y=120)
        self.sheet_combo_box = ck.CTkComboBox(self.frame_1, values=self.sheet_list, width=300, state='readonly')
        self.sheet_combo_box.place(x=5, y=145)

        self.hts_error_handler = ck.CTkButton(self.frame_1, image=search_icon, compound=LEFT, text='Find HTS Errors', width=160, fg_color='#3495eb',
                                              command=lambda: Thread(target=self.find_hts_error).start(), font=('Century Gothic', 13, 'bold'), text_color='white')
        self.hts_error_handler.place(x=390, y=118)

        self.update_col_btn = ck.CTkButton(self.frame_1, width=120, text='Update columns', font=('Century Gothic', 13, 'bold'),
                                              command=lambda: Thread(target=self.update_columns).start())
        self.update_col_btn.place(x=5, y=200)

        # self.merged_sheet = ck.StringVar()
        self.rename_sheets_btn = ck.CTkButton(self.frame_1, width=160, text='Rename Sheets', font=('Century Gothic', 13, 'bold'),
                                              command=lambda: Thread(target=self.rename_sheets).start())
        self.rename_sheets_btn.place(x=145, y=200)

        self.pmtct_error_handler = ck.CTkButton(self.frame_1, text='Find PMTCT Errors', width=160, image=search_icon, compound=LEFT,
                                         font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white',
                                                command=lambda: Thread(target=self.find_pmtct_error).start())
        self.pmtct_error_handler.place(x=390, y=161)

        self.patient_tracker = ck.CTkButton(self.frame_1, text='VL Eligible List', width=160, image=track_icon, compound=LEFT,
                                               font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white',
                                                command=lambda: Thread(target=self.VL_Eligibility_List).start())
        self.patient_tracker.place(x=390, y=204)

        self.nn_concurrence_handle = ck.CTkButton(self.frame_1, text='N-N Concurrence', width=160,
                                                   command=lambda: Thread(target=self.ndr_nmrs_concurrence).start(),
                                                   font=('Century Gothic', 13, 'bold'), fg_color='#3495eb',
                                                   text_color='white')
        self.nn_concurrence_handle.place(x=390, y=242)

        self.hts_pmtct_eid_ahd_handle = ck.CTkButton(self.frame_1, text='HTS_PMTCT_AHD',
                                                     width=160, command=lambda: Thread(target=self.HTS_PMTCT_AHD_entry_status).start(),
                                                   font=('Century Gothic', 13, 'bold'), fg_color='#3495eb',
                                                   text_color='white')
        self.hts_pmtct_eid_ahd_handle.place(x=390, y=282)

        self.hts_handle = ck.CTkButton(self.frame_1, text='HTS Entry Status', width=160,
                                       command=lambda: Thread(target=self.HTS_Entry_Status).start(),
                                       font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white')
        self.hts_handle.place(x=600, y=75)

        self.pmtct_handle = ck.CTkButton(self.frame_1, text='PMTCT Entry Status', width=160,
                                         command=lambda: Thread(target=self.PMTCT_Entry_Status).start(),
                                         font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white')
        self.pmtct_handle.place(x=600, y=118)

        self.ipt_handle = ck.CTkButton(self.frame_1, text='IPT Entry Status', width=160,
                                       command=lambda: Thread(target=self.IPT_Entry_Status).start(),
                                       font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white')
        self.ipt_handle.place(x=600, y=160)

        self.pending_vl_handle = ck.CTkButton(self.frame_1, text='Pending_vl', width=160,
                                       command=lambda: Thread(target=self.pending_vl).start(),
                                       font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white')
        self.pending_vl_handle.place(x=600, y=200)

        self.aggregate_report_handle = ck.CTkButton(self.frame_1, text='Aggregate Reports', width=160,
                                                    command=lambda: Thread(target=self.aggregate_reports).start(),
                                                    font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white')
        self.aggregate_report_handle.place(x=600, y=240)

        self.iit_vl_handle = ck.CTkButton(self.frame_1, text='Missed_VL', width=160,
                                                    command=lambda: Thread(target=self.vl_missed_opportunity).start(),
                                                    font=('Century Gothic', 13, 'bold'), fg_color='#3495eb',
                                                    text_color='white')
        self.iit_vl_handle.place(x=600, y=285)

        self.merge_button = ck.CTkButton(self.frame_1, command=lambda: Thread(target=self.merge).start(),
                                         text='merge files', image=merge_icon, compound=LEFT,
                                         width=120, font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white')
        self.merge_button.place(x=5, y=275)

        self.single_file_merger_lbl = ck.CTkLabel(self.frame_1, text='Used for merging sheets in a single\n workbook',
                                                  width=160, font=('Century Gothic', 10, 'normal'))
        self.single_file_merger_lbl.place(x=145, y=245)

        self.merge_sheets_btn = ck.CTkButton(self.frame_1, command=lambda: Thread(target=self.merge_sheets).start(),
                                             text='Merge sheets', width=160, image=merge_icon, compound=LEFT,
                                         font=('Century Gothic', 13, 'bold'), fg_color='#3495eb', text_color='white')
        self.merge_sheets_btn.place(x=145, y=275)
        self.filepath = []

    def convert_csv_to_xlsx(self):
        try:
            # Get the file extension
            folder_path = filedialog.askopenfilenames(filetypes=[("CSV files", "*.csv")])
            #create progress bar
            progressbar = ck.CTkProgressBar(self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....', font=('Century Gothic', 15, 'bold'),
                                       width=110)
            progress_lbl.place(x=5, y=320)
            progressbar.place(x=150, y=330)

            progressbar.start()
            self.filepath = [files for files in folder_path if files.endswith('.csv')]

            # Check the extension and return the file type
            for file in self.filepath:
                name, file_extension = os.path.splitext(file)
                if file_extension == '.csv':
                    # Load the CSV file into a DataFrame
                    df = pd.read_csv(file)
                    # Save the DataFrame to an Excel file
                    excel_file = f'{name}.xlsx'  # Specify the name for your .xlsx file
                    df.to_excel(excel_file, index=False, engine='openpyxl')

            progress_lbl.destroy()
            progressbar.destroy()
            mb.showinfo("file conversion!", "...Successful!")
        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()

    def load_excel_files(self):
        self.choose_button.configure(command=lambda: Thread(target=self.load_excel_files).start())
        try:
            folder_path = filedialog.askopenfilenames(filetypes=[("excel files", "*.xlsx")])
            # create progress bar
            progressbar = ck.CTkProgressBar(self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....', font=('Century Gothic', 15, 'bold'),
                                       width=110)
            progress_lbl.place(x=5, y=320)
            progressbar.place(x=150, y=330)

            progressbar.start()

            self.filenames = [files for files in folder_path if files.endswith('.xlsx')]

            self.file_combo_box.set('')
            self.sheet_combo_box.set('')
            self.sheet_list.clear()
            self.file_combo_box.configure(values=self.filenames)

            progress_lbl.destroy()
            progressbar.destroy()
            mb.showinfo("files upload!", "...Successful!")
        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()

    def get_sheets(self, event):
        wb = openpyxl.load_workbook(filename=self.file_combo_box.get())
        self.sheet_list = wb.sheetnames
        self.sheet_combo_box.configure(values=self.sheet_list)

    def remove_timestamp(self):
        # Replace 'your_excel_file.xlsx' with your actual file path
        excel_file_path = 'your_excel_file.xlsx'

        # Open the Excel file
        workbook = xlrd.open_workbook(excel_file_path)

        # Assuming your datetime values are in the first column of the first sheet
        sheet = workbook.sheet_by_index(0)

        # Extract and process datetime values
        for row_index in range(sheet.nrows):
            excel_datetime_value = sheet.cell_value(row_index, 0)

            # Convert Excel datetime to Python datetime
            python_datetime = datetime(*xlrd.xldate_as_tuple(excel_datetime_value, workbook.datemode))

            # Remove the timestamp (time part)
            date_only = python_datetime.date()

            return date_only

    def find_art_error(self):
        selected_file = self.file_combo_box.get()
        try:
            choosen_sheet = ""
            if self.sheet_combo_box.get() != "":
                choosen_sheet = self.sheet_combo_box.get()
            else:
                mb.showinfo(title='No sheet', message='Kindly select sheet to analyze!')
                return

            start_time = dt.datetime.now()

            progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....',
                                                  font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()
            df = pd.read_excel(selected_file, sheet_name=choosen_sheet)

            # count number of client(s) not transferred in who started ART before enrollment

            filter_art_b4_enrollment = df.loc[(df['ARTStartDate'] < df['Date_Enrolled']) & (df['TI'].isnull())]
            count_art_b4_enrollment = len(filter_art_b4_enrollment)
            self.art_b4_enrollment_df = pd.DataFrame(filter_art_b4_enrollment)
            self.art_b4_enrollment_df_pivot = self.art_b4_enrollment_df[['FacilityName', 'TI']]
            self.art_b4_enrollment_df_pivot.columns = ['FacilityName', 'No on ART B4 Enrollment']
            self.art_b4_enrollment_df_pivot_summary = self.art_b4_enrollment_df_pivot.pivot_table(index=['FacilityName'],
                                                                                                  values=['No on ART B4 Enrollment'],
                                                                                                  aggfunc='count')

            df['Eligible_For_IPT'] = df['Eligible_For_IPT'].fillna('Yes')
            filter_pickup_b4_commencement = df.loc[(df['ARTStartDate'] > df['LastPickupDate'])]
            count_pickup_b4_commencement = len(filter_pickup_b4_commencement)
            self.pickup_b4_commencement_df = pd.DataFrame(filter_pickup_b4_commencement)
            pickup_b4_commencement_pivot = self.pickup_b4_commencement_df[['FacilityName', 'Eligible_For_IPT']]
            pickup_b4_commencement_pivot.columns = ['FacilityName', '# of pickups b4 commencement']
            self.pickup_b4_commencement_pivot_summary = pickup_b4_commencement_pivot.pivot_table(index=['FacilityName'],
                                                                                                 values=['# of pickups b4 commencement'],
                                                                                                 aggfunc='count')

            # Total number of client(s) without ART Start Date
            filter_no_art_start_date = df.loc[(df['ARTStartDate'].isnull())]
            count_no_art_start_date = len(filter_no_art_start_date)
            self.no_art_start_date = pd.DataFrame(filter_no_art_start_date)
            no_art_start_date_pivot = self.no_art_start_date[['FacilityName', 'Sex']]
            no_art_start_date_pivot.columns = ['FacilityName', 'No without ArtStartDate']
            self.no_art_start_date_pivot_summary = no_art_start_date_pivot.pivot_table(index=['FacilityName'],
                                                                                            values=['No without ArtStartDate'],
                                                                                            aggfunc='count')

            # Total number of client(s) who picked up drug after discontinuation
            filter_refill_after_discont = df.loc[((df['CurrentARTStatus_28Days'] == 'Stopped') |
                                                  (df['CurrentARTStatus_28Days'] == 'Transferred Out'))
                                                 & (df['LastPickupDate'] > df['Date_of_Termination'])]
            count_refill_after_discont = len(filter_refill_after_discont)
            self.refill_after_discont_df = pd.DataFrame(filter_refill_after_discont)
            filter_refill_after_discont_pivot = self.refill_after_discont_df[['FacilityName', 'Eligible_For_IPT']]
            filter_refill_after_discont_pivot.columns = ['FacilityName', 'refilled after Discontinuation']
            self.refill_after_discont_pivot = filter_refill_after_discont_pivot.pivot_table(index=['FacilityName'],
                                                                                            values=['refilled after Discontinuation'],
                                                                                            aggfunc='count')

            # Total number of client(s) who had drug pickup after DEATH
            filter_refill_after_death = df.loc[((df['CurrentARTStatus_28Days'] == 'Dead') & (df['LastPickupDate'] > df['Date_of_Termination']))]
            count_refill_after_death = len(filter_refill_after_death)
            self.refill_after_death_df = pd.DataFrame(filter_refill_after_death)
            filter_refill_after_death_pivot = self.refill_after_death_df[['FacilityName', 'CurrentARTStatus_28Days']]
            filter_refill_after_death_pivot.columns = ['FacilityName', 'refilled after Death']
            self.refill_after_death_pivot = filter_refill_after_death_pivot.pivot_table(index=['FacilityName'],
                                                                                            values=['refilled after Death'],
                                                                                            aggfunc='count')

            # Total number of client(s) whose CTT Form are incomplete

            filter_incomplete_CTTF = df.loc[((df['Reason_for_Termination'].isnull()) & (df['Date_of_Termination'].notnull()))
                                            | ((df['Reason_for_Termination'].notnull()) & (df['Date_of_Termination'].isnull()))
                                            | ((df['Reason_for_Termination'] == 'Transferred out') & (df['Facility_Transferred_To'].isnull()))]
            count_incomplete_CTTF = len(filter_incomplete_CTTF)
            self.filter_incomplete_CTTF_df = pd.DataFrame(filter_incomplete_CTTF)
            filter_incomplete_CTTF_pivot = self.filter_incomplete_CTTF_df[['FacilityName', 'Eligible_For_IPT']]
            filter_incomplete_CTTF_pivot.columns = ['FacilityName', 'No. of Incomplete CTTF']
            self.filter_incomplete_CTTF_pivot_summary = filter_incomplete_CTTF_pivot.pivot_table(index=['FacilityName'],
                                                                                                    values=['No. of Incomplete CTTF'],
                                                                                                    aggfunc='count')

            # Total number of client(s) who do not have Phone number or Address
            filter_no_phone_address = df.loc[(df['Phone_No'].isnull()) | (df['Address'].isnull())]
            count_blank_phone_address = len(filter_no_phone_address)
            self.blank_phone_address_df = pd.DataFrame(filter_no_phone_address)
            blank_phone_address_pivot = self.blank_phone_address_df[['FacilityName', 'Eligible_For_IPT']]
            blank_phone_address_pivot.columns = ['FacilityName', 'blank phone or address']
            self.blank_phone_address_pivot_summary = blank_phone_address_pivot.pivot_table(index=['FacilityName'],
                                                                                           values=['blank phone or address'],
                                                                                           aggfunc='count')

            progress_lbl.destroy()
            progressbar.destroy()

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()
            return

        error_window = ck.CTkToplevel(None)
        error_window.geometry('800x400')
        error_window.title('Find ART Errors')
        error_window.wm_transient(self)

        art_b4_enrollment = ck.CTkLabel(error_window,width=400, text=f'Total number of client(s) not transferred in '
                                                                    f'who started ART before enrollment: {count_art_b4_enrollment}',
                                        font=('san serif', 13, 'normal'))
        art_b4_enrollment.place(x=5, y=20)
        art_b4_enrollment_pivot = ck.CTkButton(error_window, command=self.art_b4_enrollment_pivot_table,
                                               text='Summary by Facility', font=('san serif', 13, 'normal'))
        art_b4_enrollment_pivot.place(x=500, y=20)
        art_b4_enrollment_file = ck.CTkButton(error_window, command=self.art_b4_enrollment_file,
                                              text='Download file', width=100, font=('san serif', 13, 'normal'))
        art_b4_enrollment_file.place(x=650, y=20)

        no_art_start_date = ck.CTkLabel(error_window, width=280, text=f'Total number of client(s) without ART '
                                                                      f'Start Date: {count_no_art_start_date}',
                                      font=('san serif', 13, 'normal'))
        no_art_start_date.place(x=5, y=70)
        no_art_start_pivot = ck.CTkButton(error_window, command=self.no_art_start_pivot_funct,
                                               text='Summary by Facility', font=('san serif', 13, 'normal'))
        no_art_start_pivot.place(x=500, y=70)
        no_art_start_file = ck.CTkButton(error_window, command=self.no_art_start_file_funct,
                                              text='Download file', width=100, font=('san serif', 13, 'normal'))
        no_art_start_file.place(x=650, y=70)

        pickup_after_discontn = ck.CTkLabel(error_window, width=380, text=f'Total number of client(s) who picked up drug'
                                                                   f' after discontinuation: {count_refill_after_discont}', font=('san serif', 13, 'normal'))
        pickup_after_discontn.place(x=5, y=120)
        pickup_after_discontn_pivot = ck.CTkButton(error_window, command=self.refill_after_discont_pivot_funct,
                                          text='Summary by Facility', font=('san serif', 13, 'normal'))
        pickup_after_discontn_pivot.place(x=500, y=120)
        pickup_after_discontn_file = ck.CTkButton(error_window, command=self.refill_after_discont_file_funct,
                                         text='Download file', width=100, font=('san serif', 13, 'normal'))
        pickup_after_discontn_file.place(x=650, y=120)


        pickup_after_death = ck.CTkLabel(error_window, width=300, text=f'Total number of client(s) who had drug '
                                                                       f'pickup after DEATH: {count_refill_after_death}',
                                         font=('san serif', 13, 'normal'))
        pickup_after_death.place(x=5, y=170)
        pickup_after_death_pivot = ck.CTkButton(error_window, command=self.refill_after_death_pivot_funct,
                                                   text='Summary by Facility', font=('san serif', 13, 'normal'))
        pickup_after_death_pivot.place(x=500, y=170)
        pickup_after_death_file = ck.CTkButton(error_window, command=self.refill_after_death_file_funct,
                                                  text='Download file', width=100, font=('san serif', 13, 'normal'))
        pickup_after_death_file.place(x=650, y=170)

        incomplete_CTTF = ck.CTkLabel(error_window, width=300, text=f'Total number of client(s) whose CTT Form are'
                                                                    f' incomplete: {count_incomplete_CTTF}',
                                       font=('san serif', 13, 'normal'))
        incomplete_CTTF.place(x=5, y=220)
        incomplete_CTTF_pivot = ck.CTkButton(error_window, command=self.incomplete_CTTF_pivot_funct,
                                                text='Summary by Facility', font=('san serif', 13, 'normal'))
        incomplete_CTTF_pivot.place(x=500, y=220)
        incomplete_CTTF_file = ck.CTkButton(error_window, command=self.incomplete_CTTF_file_funct,
                                               text='Download file', width=100, font=('san serif', 13, 'normal'))
        incomplete_CTTF_file.place(x=650, y=220)

        pickup_b4_commencement = ck.CTkLabel(error_window, width=400,
                                      text=f'Total number of client(s) who had drug pickup before '
                                           f'ART Commencement: {count_pickup_b4_commencement}',
                                      font=('san serif', 13, 'normal'))
        pickup_b4_commencement.place(x=5, y=270)
        pickup_b4_commencement_pivot_btn = ck.CTkButton(error_window, command=self.pickup_b4_commencement_pivot_funct,
                                             text='Summary by Facility', font=('san serif', 13, 'normal'))
        pickup_b4_commencement_pivot_btn.place(x=500, y=270)
        pickup_b4_commencement_file_btn = ck.CTkButton(error_window, command=self.pickup_b4_commencement_file_funct,
                                            text='Download file', width=100, font=('san serif', 13, 'normal'))
        pickup_b4_commencement_file_btn.place(x=650, y=270)

        no_phone_or_address = ck.CTkLabel(error_window, width=400,
                                             text=f'Total number of client(s) who do not have Phone number'
                                                  f' or Address: {count_blank_phone_address}',
                                             font=('san serif', 13, 'normal'))
        no_phone_or_address.place(x=5, y=320)
        no_phone_or_address_pivot_btn = ck.CTkButton(error_window, command=self.no_phone_or_address_pivot_funct,
                                                        text='Summary by Facility', font=('san serif', 13, 'normal'))
        no_phone_or_address_pivot_btn.place(x=500, y=320)
        no_phone_or_address_file_btn = ck.CTkButton(error_window, command=self.no_phone_or_address_file_funct,
                                                       text='Download file', width=100,
                                                       font=('san serif', 13, 'normal'))
        no_phone_or_address_file_btn.place(x=650, y=320)

    def art_b4_enrollment_pivot_table(self):
        title = 'art_b4_enrollment_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.art_b4_enrollment_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def art_b4_enrollment_file(self):
        title = 'art_b4_enrollment_file.xlsx'
        save_to = filedialog.askdirectory()
        self.art_b4_enrollment_df.to_excel(save_to + '\\' + title, sheet_name='art_b4_enrollment_file', index=False)

    def no_art_start_pivot_funct(self):
        title = 'no_art_start_pivot.xlsx'
        save_to = filedialog.askdirectory()
        self.no_art_start_date_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def no_art_start_file_funct(self):
        title = 'no_art_start_file.xlsx'
        save_to = filedialog.askdirectory()
        self.no_art_start_date.to_excel(save_to + '\\' + title, sheet_name='no_art_start_date', index=False)

    def refill_after_discont_pivot_funct(self):
        title = 'refill_after_discont_pivot.xlsx'
        save_to = filedialog.askdirectory()
        self.refill_after_discont_pivot.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def refill_after_discont_file_funct(self):
        title = 'refill_after_discont_file.xlsx'
        save_to = filedialog.askdirectory()
        self.refill_after_discont_df.to_excel(save_to + '\\' + title, sheet_name='refill_after_discont', index=False)

    def refill_after_death_pivot_funct(self):
        title = 'refill_after_death_pivot.xlsx'
        save_to = filedialog.askdirectory()
        self.refill_after_death_pivot.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def refill_after_death_file_funct(self):
        title = 'refill_after_death_file.xlsx'
        save_to = filedialog.askdirectory()
        self.refill_after_death_df.to_excel(save_to + '\\' + title, sheet_name='refill_after_death', index=False)

    def incomplete_CTTF_pivot_funct(self):
        title = 'incomplete_CTTF_pivot.xlsx'
        save_to = filedialog.askdirectory()
        self.filter_incomplete_CTTF_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def incomplete_CTTF_file_funct(self):
        title = 'incomplete_CTTF_file.xlsx'
        save_to = filedialog.askdirectory()
        self.filter_incomplete_CTTF_df.to_excel(save_to + '\\' + title, sheet_name='incomplete_CTTF', index=False)

    def pickup_b4_commencement_pivot_funct(self):
        title = 'pickup_b4_commencement_pivot.xlsx'
        save_to = filedialog.askdirectory()
        self.pickup_b4_commencement_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def pickup_b4_commencement_file_funct(self):
        title = 'pickup_b4_commencement_file.xlsx'
        save_to = filedialog.askdirectory()
        self.pickup_b4_commencement_df.to_excel(save_to + '\\' + title, sheet_name='pickup_b4_commencement', index=False)

    def no_phone_or_address_pivot_funct(self):
        title = 'no_phone_or_address_pivot.xlsx'
        save_to = filedialog.askdirectory()
        self.blank_phone_address_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def no_phone_or_address_file_funct(self):
        title = 'no_phone_or_address_file.xlsx'
        save_to = filedialog.askdirectory()
        self.blank_phone_address_df.to_excel(save_to + '\\' + title, sheet_name='blank_phone_address', index=False)

    def find_duplicate_records(self, records, key):
        seen = set()
        duplicates = []

        for i in records.index:
            record = records.loc[i]
            record_key = record[key]
            if record_key in seen:
                duplicates.append(record)
            else:
                seen.add(record_key)

        return duplicates

    def find_hts_error(self):
        selected_file = self.file_combo_box.get()
        try:
            choosen_sheet = ""
            if self.sheet_combo_box.get() != "":
                choosen_sheet = self.sheet_combo_box.get()
            else:
                mb.showinfo(title='No sheet', message='Kindly select sheet to analyze!')
                return

            start_time = dt.datetime.now()

            progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....',
                                                  font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()
            df = pd.read_excel(selected_file, sheet_name=choosen_sheet)

            # filter records without client code
            df['FromIndex'] = df['FromIndex'].fillna('No')
            filter_blank_ClientCode = df.loc[(df['HTS_ClientCode'].isnull())]
            count_blank_ClientCode = len(filter_blank_ClientCode)
            self.blank_ClientCode_df = pd.DataFrame(filter_blank_ClientCode)
            self.blank_ClientCode_df_pivot = self.blank_ClientCode_df[['FacilityName', 'FromIndex']]
            self.blank_ClientCode_df_pivot.columns = ['FacilityName', 'blank ClientCode']
            self.blank_ClientCode_df_pivot_summary = self.blank_ClientCode_df_pivot.pivot_table(index=['FacilityName'],
                                                                                                  values=['blank ClientCode'],
                                                                                                  aggfunc='count')

            # filter records with duplicate HTS_ClientCode

            records = df.loc[(df['Datim_HTS_ClientCode'].notnull())]
            records_df = pd.DataFrame(records)

            key_to_check = 'Datim_HTS_ClientCode'
            duplicate_records = self.find_duplicate_records(records_df, key_to_check)

            if duplicate_records:
                number_of_duplicates = len(duplicate_records)
                self.duplicates_df = pd.DataFrame(duplicate_records)
                self.duplicates_df_pivot = self.duplicates_df[['FacilityName', 'FromIndex']]
                self.duplicates_df_pivot.columns = ['FacilityName', 'Duplicate ClientCode']
                self.duplicates_df_pivot_summary = self.duplicates_df_pivot.pivot_table(index=['FacilityName'],
                                                                                                    values=['Duplicate ClientCode'],
                                                                                                    aggfunc='count')
            else:
                number_of_duplicates = len(duplicate_records)

            # filter records without HIV_FinalResult
            filter_blank_FinalResult = df.loc[(df['HIV_FinalResult'].isnull())]
            count_blank_FinalResult = len(filter_blank_FinalResult)
            self.blank_FinalResult_df = pd.DataFrame(filter_blank_FinalResult)
            self.blank_FinalResult_df_pivot = self.blank_FinalResult_df[['FacilityName', 'FromIndex']]
            self.blank_FinalResult_df_pivot.columns = ['FacilityName', 'blank HIV_FinalResult']
            self.blank_FinalResult_df_pivot_summary = self.blank_FinalResult_df_pivot.pivot_table(index=['FacilityName'],
                                                                                                values=['blank HIV_FinalResult'],
                                                                                                aggfunc='count')

            # filter records having Pepid in PEPFAR_Number_IfOnART column, and a negative HIV_FinalResult
            filter_negs_with_pepid = df.loc[(df['PEPFAR_Number_IfOnART'].notnull()) & (df['HIV_FinalResult'] == 'Negative')]
            count_negs_with_pepid = len(filter_negs_with_pepid)
            self.negs_with_pepid_df = pd.DataFrame(filter_negs_with_pepid)
            self.negs_with_pepid_df_pivot = self.negs_with_pepid_df[['FacilityName', 'FromIndex']]
            self.negs_with_pepid_df_pivot.columns = ['FacilityName', 'Neg. HIV Results with Pepid']
            self.negs_with_pepid_df_pivot_summary = self.negs_with_pepid_df_pivot.pivot_table(index=['FacilityName'],
                                                                                              values=['Neg. HIV Results with Pepid'],
                                                                                              aggfunc='count')

            # filter clients whose Opt_Out_of_RTRI option is 'No' but without recency data
            filter_no_recency_data = df.loc[(df['Opt_Out_of_RTRI?'] == 'No') & (df['RecencyInterpretation'].isnull())]
            count_no_recency_data = len(filter_no_recency_data)
            self.no_recency_data_df = pd.DataFrame(filter_no_recency_data)
            self.no_recency_data_df_pivot = self.no_recency_data_df[['FacilityName', 'FromIndex']]
            self.no_recency_data_df_pivot.columns = ['FacilityName', 'no_recency_data']
            self.no_recency_data_df_pivot_summary = self.no_recency_data_df_pivot.pivot_table(index=['FacilityName'],
                                                                                              values=['no_recency_data'],
                                                                                              aggfunc='count')

            # filter clients whose Opt_Out_of_RTRI option is 'Yes' but are with recency data
            filter_with_recency_data = df.loc[(df['Opt_Out_of_RTRI?'] == 'Yes') & (df['RecencyInterpretation'].notnull())]
            count_with_recency_data = len(filter_with_recency_data)
            self.with_recency_data_df = pd.DataFrame(filter_with_recency_data)
            self.with_recency_data_df_pivot = self.with_recency_data_df[['FacilityName', 'FromIndex']]
            self.with_recency_data_df_pivot.columns = ['FacilityName', 'with_recency_data']
            self.with_recency_data_df_pivot_summary = self.with_recency_data_df_pivot.pivot_table(index=['FacilityName'],
                                                                                              values=['with_recency_data'],
                                                                                              aggfunc='count')

            # filter +ve clients whose Opt_Out_of_RTRI option is blank but are with recency data
            filter_no_Opt_Out_option = df.loc[((df['HIV_FinalResult'] == 'Positive') & (df['Opt_Out_of_RTRI?'].isnull()))
                                              & (df['RecencyInterpretation'].notnull())]
            count_no_Opt_Out_option = len(filter_no_Opt_Out_option)
            self.no_Opt_Out_option_df = pd.DataFrame(filter_no_Opt_Out_option)
            self.no_Opt_Out_option_df_pivot = self.no_Opt_Out_option_df[['FacilityName', 'FromIndex']]
            self.no_Opt_Out_option_df_pivot.columns = ['FacilityName', 'blank Opt_Out_option']
            self.no_Opt_Out_option_df_pivot_summary = self.no_Opt_Out_option_df_pivot.pivot_table(index=['FacilityName'],
                                                                                                  values=['blank Opt_Out_option'],
                                                                                                  aggfunc='count')

            # filter -ve clients who are with recency data
            filter_neg_with_recency_data = df.loc[(df['HIV_FinalResult'] == 'Negative')
                                                  & ((df['Opt_Out_of_RTRI?'].notnull()) | (df['RecencyInterpretation'].notnull()))]
            count_neg_with_recency_data = len(filter_neg_with_recency_data)
            self.neg_with_recency_data_df = pd.DataFrame(filter_neg_with_recency_data)
            self.neg_with_recency_data_df_pivot = self.neg_with_recency_data_df[['FacilityName', 'FromIndex']]
            self.neg_with_recency_data_df_pivot.columns = ['FacilityName', 'neg_with_recency_data']
            self.neg_with_recency_data_df_pivot_summary = self.neg_with_recency_data_df_pivot.pivot_table(index=['FacilityName'],
                                                                                                  values=['neg_with_recency_data'],
                                                                                                  aggfunc='count')

            progress_lbl.destroy()
            progressbar.destroy()
        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()
            return

        error_window = ck.CTkToplevel(None)
        error_window.geometry('800x450')
        error_window.title('HTS Errors')
        error_window.wm_transient(self)

        blank_ClientCode = ck.CTkLabel(error_window, width=400, text=f'Total number of records without '
                                                                      f'a client code: {count_blank_ClientCode}',
                                       font=('san serif', 13, 'normal'))
        blank_ClientCode.place(x=5, y=20)
        blank_ClientCode_pivot = ck.CTkButton(error_window, command=self.blank_ClientCode_pivot_table,
                                               text='Summary by Facility', font=('san serif', 13, 'normal'))
        blank_ClientCode_pivot.place(x=500, y=20)
        blank_ClientCode_file = ck.CTkButton(error_window, command=self.blank_ClientCode_file,
                                              text='Download file', width=100, font=('san serif', 13, 'normal'))
        blank_ClientCode_file.place(x=650, y=20)

        blank_FinalResult = ck.CTkLabel(error_window, width=400, text=f'Total number of records without '
                                                                     f'Final HIV Result: {count_blank_FinalResult}',
                                       font=('san serif', 13, 'normal'))
        blank_FinalResult.place(x=5, y=70)
        blank_FinalResult_pivot = ck.CTkButton(error_window, command=self.blank_FinalResult_pivot_table,
                                              text='Summary by Facility', font=('san serif', 13, 'normal'))
        blank_FinalResult_pivot.place(x=500, y=70)
        blank_FinalResult_file = ck.CTkButton(error_window, command=self.blank_FinalResult_file,
                                             text='Download file', width=100, font=('san serif', 13, 'normal'))
        blank_FinalResult_file.place(x=650, y=70)

        negs_with_pepid = ck.CTkLabel(error_window, width=400, text=f'Total number of records with negative HIV results '
                                                                      f'having Pepid: {count_negs_with_pepid}',
                                        font=('san serif', 13, 'normal'))
        negs_with_pepid.place(x=5, y=120)
        negs_with_pepid_pivot = ck.CTkButton(error_window, command=self.negs_with_pepid_pivot_table,
                                               text='Summary by Facility', font=('san serif', 13, 'normal'))
        negs_with_pepid_pivot.place(x=500, y=120)
        negs_with_pepid_file = ck.CTkButton(error_window, command=self.negs_with_pepid_file,
                                              text='Download file', width=100, font=('san serif', 13, 'normal'))
        negs_with_pepid_file.place(x=650, y=120)

        no_recency_data = ck.CTkLabel(error_window, width=400, text=f'Total number of clients whose Opt_Out_of_RTRI'
                                                                    f'option is "No" but are\n without recency data: {count_no_recency_data}',
                                      font=('san serif', 13, 'normal'))
        no_recency_data.place(x=5, y=170)
        no_recency_data_pivot = ck.CTkButton(error_window, command=self.no_recency_data_pivot_table,
                                             text='Summary by Facility', font=('san serif', 13, 'normal'))
        no_recency_data_pivot.place(x=500, y=170)
        no_recency_data_file = ck.CTkButton(error_window, command=self.no_recency_data_file,
                                            text='Download file', width=100, font=('san serif', 13, 'normal'))
        no_recency_data_file.place(x=650, y=170)

        with_recency_data = ck.CTkLabel(error_window, width=400, text=f'Total number of clients whose Opt_Out_of_RTRI '
                                                                    f'option is "Yes" but are\n with recency data: {count_with_recency_data}',
                                      font=('san serif', 13, 'normal'))
        with_recency_data.place(x=5, y=220)
        with_recency_data_pivot = ck.CTkButton(error_window, command=self.with_recency_data_pivot_table,
                                             text='Summary by Facility', font=('san serif', 13, 'normal'))
        with_recency_data_pivot.place(x=500, y=220)
        with_recency_data_file = ck.CTkButton(error_window, command=self.with_recency_data_file,
                                            text='Download file', width=100, font=('san serif', 13, 'normal'))
        with_recency_data_file.place(x=650, y=220)

        no_Opt_Out_option = ck.CTkLabel(error_window, width=400, text=f'Total number of +ve clients whose Opt_Out_of_RTRI '
                                                                      f'option is\n blank but are with recency data: {count_no_Opt_Out_option}',
                                        font=('san serif', 13, 'normal'))
        no_Opt_Out_option.place(x=5, y=270)
        no_Opt_Out_option_pivot = ck.CTkButton(error_window, command=self.no_Opt_Out_option_pivot_table,
                                               text='Summary by Facility', font=('san serif', 13, 'normal'))
        no_Opt_Out_option_pivot.place(x=500, y=270)
        no_Opt_Out_option_file = ck.CTkButton(error_window, command=self.no_Opt_Out_option_file,
                                              text='Download file', width=100, font=('san serif', 13, 'normal'))
        no_Opt_Out_option_file.place(x=650, y=270)

        neg_with_recency_data = ck.CTkLabel(error_window, width=400, text=f'Total number of -ve clients who are with '
                                                                          f'recency data: {count_neg_with_recency_data}',
                                        font=('san serif', 13, 'normal'))
        neg_with_recency_data.place(x=5, y=320)
        neg_with_recency_data_pivot = ck.CTkButton(error_window, command=self.neg_with_recency_data_pivot_table,
                                               text='Summary by Facility', font=('san serif', 13, 'normal'))
        neg_with_recency_data_pivot.place(x=500, y=320)
        neg_with_recency_data_file = ck.CTkButton(error_window, command=self.neg_with_recency_data_file,
                                              text='Download file', width=100, font=('san serif', 13, 'normal'))
        neg_with_recency_data_file.place(x=650, y=320)

        duplicate_clientcodes = ck.CTkLabel(error_window, width=400, text=f'Total number of  duplicate HTS_ClientCode:'
                                                                          f' {number_of_duplicates}',
                                            font=('san serif', 13, 'normal'))
        duplicate_clientcodes.place(x=5, y=370)
        duplicate_clientcodes_pivot = ck.CTkButton(error_window, command=self.duplicate_clientcodes_pivot_table,
                                                   text='Summary by Facility', font=('san serif', 13, 'normal'))
        duplicate_clientcodes_pivot.place(x=500, y=370)
        duplicate_clientcodes_file = ck.CTkButton(error_window, command=self.duplicate_clientcodes_file,
                                                  text='Download file', width=100, font=('san serif', 13, 'normal'))
        duplicate_clientcodes_file.place(x=650, y=370)

    def blank_ClientCode_pivot_table(self):
        title = 'blank_ClientCode_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.blank_ClientCode_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def blank_ClientCode_file(self):
        title = 'blank_ClientCode_file.xlsx'
        save_to = filedialog.askdirectory()
        self.blank_ClientCode_df.to_excel(save_to + '\\' + title, sheet_name='blank_ClientCode_file', index=False)

    def blank_FinalResult_pivot_table(self):
        title = 'blank_FinalResult_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.blank_FinalResult_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def blank_FinalResult_file(self):
        title = 'blank_FinalResult_file.xlsx'
        save_to = filedialog.askdirectory()
        self.blank_FinalResult_df.to_excel(save_to + '\\' + title, sheet_name='blank_FinalResult_file', index=False)

    def negs_with_pepid_pivot_table(self):
        title = 'negs_with_pepid_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.negs_with_pepid_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def negs_with_pepid_file(self):
        title = 'negs_with_pepid_file.xlsx'
        save_to = filedialog.askdirectory()
        self.negs_with_pepid_df.to_excel(save_to + '\\' + title, sheet_name='negs_with_pepid_file', index=False)

    def no_recency_data_pivot_table(self):
        title = 'no_recency_data_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.no_recency_data_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def no_recency_data_file(self):
        title = 'no_recency_data_file.xlsx'
        save_to = filedialog.askdirectory()
        self.no_recency_data_df.to_excel(save_to + '\\' + title, sheet_name='no_recency_data_file', index=False)

    def with_recency_data_pivot_table(self):
        title = 'with_recency_data_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.with_recency_data_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def with_recency_data_file(self):
        title = 'with_recency_data_file.xlsx'
        save_to = filedialog.askdirectory()
        self.with_recency_data_df.to_excel(save_to + '\\' + title, sheet_name='with_recency_data_file', index=False)

    def no_Opt_Out_option_pivot_table(self):
        title = 'no_Opt_Out_option_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.no_Opt_Out_option_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def no_Opt_Out_option_file(self):
        title = 'no_Opt_Out_option_file.xlsx'
        save_to = filedialog.askdirectory()
        self.no_Opt_Out_option_df.to_excel(save_to + '\\' + title, sheet_name='no_Opt_Out_option_file', index=False)

    def neg_with_recency_data_pivot_table(self):
        title = 'neg_with_recency_data_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.neg_with_recency_data_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def neg_with_recency_data_file(self):
        title = 'neg_with_recency_data_file.xlsx'
        save_to = filedialog.askdirectory()
        self.neg_with_recency_data_df.to_excel(save_to + '\\' + title, sheet_name='neg_with_recency_data_file', index=False)

    def duplicate_clientcodes_pivot_table(self):
        title = 'duplicate_clientcodes_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.duplicates_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def duplicate_clientcodes_file(self):
        title = 'duplicate_clientcodes_file.xlsx'
        save_to = filedialog.askdirectory()
        self.duplicates_df.to_excel(save_to + '\\' + title, sheet_name='duplicates_data_file', index=False)

    def find_pmtct_error(self):
        selected_file = self.file_combo_box.get()
        try:
            choosen_sheet = ""
            if self.sheet_combo_box.get() != "":
                choosen_sheet = self.sheet_combo_box.get()
            else:
                mb.showinfo(title='No sheet', message='Kindly select sheet to analyze!')
                return

            start_time = dt.datetime.now()

            progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....',
                                       font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()
            df = pd.read_excel(selected_file, sheet_name=choosen_sheet)

            # filter records with blank ResultOfHIVTest
            filter_blank_ResultOfHIVTest = df.loc[(df['ResultOfHIVTest'].isnull())]
            count_blank_ResultOfHIVTest = len(filter_blank_ResultOfHIVTest)
            self.blank_ResultOfHIVTest_df = pd.DataFrame(filter_blank_ResultOfHIVTest)
            self.blank_ResultOfHIVTest_df_pivot = self.blank_ResultOfHIVTest_df[['FacilityName', 'Gender']]
            self.blank_ResultOfHIVTest_df_pivot.columns = ['FacilityName', 'blank_ResultOfHIVTest']
            self.blank_ResultOfHIVTest_df_pivot_summary = self.blank_ResultOfHIVTest_df_pivot.pivot_table(index=['FacilityName'],
                                                                                                          values=['blank_ResultOfHIVTest'],
                                                                                                          aggfunc='count')

            # filter records with -ve ResultOfHIVTest having pepid
            filter_neg_Result_with_Pepid = df.loc[(df['ResultOfHIVTest'] == 'Negative') & (df['PEPFAR_Number(IfOnART)'].notnull())]
            count_neg_Result_with_Pepid = len(filter_neg_Result_with_Pepid)
            self.neg_Result_with_Pepid_df = pd.DataFrame(filter_neg_Result_with_Pepid)
            self.neg_Result_with_Pepid_df_pivot = self.neg_Result_with_Pepid_df[['FacilityName', 'Gender']]
            self.neg_Result_with_Pepid_df_pivot.columns = ['FacilityName', 'neg_Result_with_Pepid']
            self.neg_Result_with_Pepid_df_pivot_summary = self.neg_Result_with_Pepid_df_pivot.pivot_table(index=['FacilityName'],
                                                                                                          values=['neg_Result_with_Pepid'],
                                                                                                          aggfunc='count')

            progress_lbl.destroy()
            progressbar.destroy()
        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()
            return

        error_window = ck.CTkToplevel(None)
        error_window.geometry('800x400')
        error_window.title('Find PMTCT Errors')
        error_window.wm_transient(self)

        blank_ResultOfHIVTest = ck.CTkLabel(error_window, width=400, text=f'Total number of records with blank '
                                                                          f'ResultOfHIVTest: {count_blank_ResultOfHIVTest}',
                                       font=('san serif', 13, 'normal'))
        blank_ResultOfHIVTest.place(x=5, y=20)
        blank_ResultOfHIVTest_pivot = ck.CTkButton(error_window, command=self.blank_ResultOfHIVTest_pivot_table,
                                              text='Summary by Facility', font=('san serif', 13, 'normal'))
        blank_ResultOfHIVTest_pivot.place(x=500, y=20)

        blank_ResultOfHIVTest_file = ck.CTkButton(error_window, command=self.blank_ResultOfHIVTest_file,
                                             text='Download file', width=100, font=('san serif', 13, 'normal'),
                                                  border_width=0)
        blank_ResultOfHIVTest_file.place(x=650, y=20)

        neg_Result_with_Pepid = ck.CTkLabel(error_window, width=400, text=f'Total number with Pepid whose ResultOfHIVTest is negative '
                                                                          f': {count_neg_Result_with_Pepid}',
                                            font=('san serif', 13, 'normal'))
        neg_Result_with_Pepid.place(x=5, y=70)
        neg_Result_with_Pepid_pivot = ck.CTkButton(error_window, command=self.neg_Result_with_Pepid_pivot_table,
                                                   text='Summary by Facility', font=('san serif', 13, 'normal'))
        neg_Result_with_Pepid_pivot.place(x=500, y=70)
        neg_Result_with_Pepid_file = ck.CTkButton(error_window, command=self.neg_Result_with_Pepid_file,
                                                  text='Download file', width=100, font=('san serif', 13, 'normal'))
        neg_Result_with_Pepid_file.place(x=650, y=70)

    def blank_ResultOfHIVTest_pivot_table(self):
        title = 'blank_ResultOfHIVTest_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.blank_ResultOfHIVTest_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def blank_ResultOfHIVTest_file(self):
        title = 'blank_ResultOfHIVTest_file.xlsx'
        save_to = filedialog.askdirectory()
        self.blank_ResultOfHIVTest_df.to_excel(save_to + '\\' + title, sheet_name='blank_ResultOfHIVTest', index=False)

    def neg_Result_with_Pepid_pivot_table(self):
        title = 'neg_Result_with_Pepid_pivot_file.xlsx'
        save_to = filedialog.askdirectory()
        self.neg_Result_with_Pepid_df_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='pivot_file', index=True)

    def neg_Result_with_Pepid_file(self):
        title = 'neg_Result_with_Pepid_file.xlsx'
        save_to = filedialog.askdirectory()
        self.neg_Result_with_Pepid_df.to_excel(save_to + '\\' + title, sheet_name='neg_Result_with_Pepid', index=False)

    def VL_Eligibility_List(self):
        selected_file = self.file_combo_box.get()

        # get threshold date
        vdate = self.VLdate_box.get()
        #print("Selected date: "+ vdate+"\n")
        # get past 3 months' date from threshold date
        vdate_obj = datetime.strptime(vdate, "%d/%m/%Y")
        months_back_3 = vdate_obj - relativedelta(months=3)
        months_back_3 = months_back_3.strftime("%d/%m/%Y")
        print("three months' back: "+ months_back_3+"\n")
        # get past 9 months date from threshold
        months_back_9 = vdate_obj - relativedelta(months=9)
        months_back_9 = months_back_9.strftime("%d/%m/%Y")
        print("nine months' back: "+months_back_9+"\n")
        vldate = date.strftime(vdate_obj, "%d/%m/%Y")

        try:
            choosen_sheet = ""
            if self.sheet_combo_box.get() != "":
                choosen_sheet = self.sheet_combo_box.get()
            else:
                mb.showinfo(title='No sheet', message='Kindly select sheet to analyze!')
                return

            # start_time = datetime.now()
            progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....',
                                       font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()
            df = pd.read_excel(selected_file, sheet_name=choosen_sheet)

            #filter eligibility list
            vL_Elig_lst = df.loc[(((df['ARTStartDate'] <= months_back_3)
                                  | ((df['LastPickupDate'] <= months_back_3) & (df['ARTStartDate'].isnull())))
                                  & (df['CurrentARTStatus_28Days'] == 'Active'))]
            vL_Elig_lst_df = pd.DataFrame(vL_Elig_lst)

            #filter adults eligible for sample collection
            adult_sample_elig_lst = vL_Elig_lst_df.loc[(((vL_Elig_lst_df['DateOfCurrentVL'].isnull())
                                                        | (vL_Elig_lst_df['DateOfCurrentVL'] <= months_back_9))
                                                        & ((vL_Elig_lst_df['Last_VL_Sample_Date'].isnull())
                                                        | (vL_Elig_lst_df['Last_VL_Sample_Date'] <= months_back_3)))]
            sample_elig_lst_df = pd.DataFrame(adult_sample_elig_lst)

            # filter pead eligible for sample collection
            # pead_sample_elig_lst = vL_Elig_lst_df.loc[((vL_Elig_lst_df['CurrentAge'] <= 19)
            #                                             & ((vL_Elig_lst_df['DateOfCurrentVL'].isnull())
            #                                             | (vL_Elig_lst_df['DateOfCurrentVL'] <= months_back_3))
            #                                             & ((vL_Elig_lst_df['Last_VL_Sample_Date'].isnull())
            #                                             | (vL_Elig_lst_df['Last_VL_Sample_Date'] <= months_back_3)))]
            # pead_sample_elig_lst_df = pd.DataFrame(pead_sample_elig_lst)
            #
            # sample_elig_lst = pd.concat([adult_sample_elig_lst_df, pead_sample_elig_lst_df], ignore_index=True, sort=False)
            # sample_elig_lst_df = sample_elig_lst.drop_duplicates(subset=['Pepid_datim'])

            #print(sample_elig_lst_df.head(5))
            title = 'VL_Eligible_lst' + '.xlsx'
            save_to = filedialog.askdirectory()
            progress_lbl.destroy()
            progress_lbl1 = ck.CTkLabel(self.frame_1, text='Saving file...', font=('Century Gothic', 15, 'bold'),
                                        width=110)
            progress_lbl1.place(x=400, y=320)
            sample_elig_lst_df.to_excel(save_to + '\\' + title, sheet_name='VL_Eligible_lst', index=False)
            mb.showinfo("...Saving data!", "Done saving data... ")
            progressbar.destroy()
            progress_lbl1.destroy()

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')

    def vl_missed_opportunity(self):
        selected_file = self.file_combo_box.get()

        # get threshold date
        vdate = self.VLdate_box.get()
        vdate_obj = datetime.strptime(vdate, "%d/%m/%Y")
        months_back_3 = vdate_obj - relativedelta(months=3)
        months_back_3 = months_back_3.strftime("%d/%m/%Y")
        months_back_9 = vdate_obj - relativedelta(months=9)
        months_back_9 = months_back_9.strftime("%d/%m/%Y")
        next_3_months = vdate_obj + relativedelta(months=3)
        next_3_months = next_3_months.strftime("%d/%m/%Y")
        vldate = date.strftime(vdate_obj, "%d/%m/%Y")
        progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
        progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....',
                                   font=('Century Gothic', 15, 'bold'), width=110)

        try:

            # start_time = datetime.now()
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()

            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['Linelist_Merged', 'Eligibility_list']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            curr_llst = pd.read_excel(selected_file, sheet_name='Linelist_Merged')
            elig_lst = pd.read_excel(selected_file, sheet_name='Eligibility_list')

            elig_lst.rename(columns={'LastPickupDate': 'LastPickupDate_e', 'DateOfCurrentVL': 'DateOfCurrentVL_e',
                                             'Last_VL_Sample_Date': 'Last_VL_Sample_Date_e'}, inplace=True)

            #merge the llsts
            merged_llst = pd.merge(curr_llst, elig_lst[['Pepid_datim', 'LastPickupDate_e','DateOfCurrentVL_e','Last_VL_Sample_Date_e']],
                                   on='Pepid_datim', how='inner')
            merged_llst_df = pd.DataFrame(merged_llst)
            #print(merged_llst_df[['Pepid_datim','LastPickupDate','LastPickupDate_e']].head(10))

            # filter VL missed opportunity
            missed_opport = merged_llst_df.loc[((merged_llst_df['LastPickupDate'] > vdate_obj)
                                            & (merged_llst_df['NextAppmt'] > next_3_months)
                                            & ((merged_llst_df['Last_VL_Sample_Date'] <= merged_llst_df['Last_VL_Sample_Date_e'])
                                            | (merged_llst_df['Last_VL_Sample_Date'].isnull()))
                                            & ((merged_llst_df['DateOfCurrentVL'] <= merged_llst_df['DateOfCurrentVL_e'])
                                            | (merged_llst_df['DateOfCurrentVL'].isnull())))]
            missed_opport_df = pd.DataFrame(missed_opport)

            title = 'VL_missed_opport' + '.xlsx'
            save_to = filedialog.askdirectory()
            progress_lbl.destroy()
            progress_lbl1 = ck.CTkLabel(self.frame_1, text='Saving file...', font=('Century Gothic', 15, 'bold'),
                                        width=110)
            progress_lbl1.place(x=400, y=320)
            missed_opport_df.to_excel(save_to + '\\' + title, sheet_name='VL_missed_opport', index=False)
            mb.showinfo("...Saving data!", "Done saving data... ")
            progressbar.destroy()
            progress_lbl1.destroy()

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progressbar.destroy()

    def pending_vl(self):
        selected_file = self.file_combo_box.get()
        # get threshold date
        vdate = self.VLdate_box.get()
        vdate_obj = datetime.strptime(vdate, "%d/%m/%Y")
        months_back_3 = vdate_obj - relativedelta(months=3)
        months_back_3 = months_back_3.strftime("%d/%m/%Y")
        months_back_9 = vdate_obj - relativedelta(months=9)
        months_back_9 = months_back_9.strftime("%d/%m/%Y")
        next_3_months = vdate_obj + relativedelta(months=3)
        next_3_months = next_3_months.strftime("%d/%m/%Y")
        vldate = date.strftime(vdate_obj, "%d/%m/%Y")
        progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
        progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....',
                                   font=('Century Gothic', 15, 'bold'), width=110)

        try:

            # start_time = datetime.now()
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()

            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['Linelist_Merged', 'Eligibility_list']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            curr_llst = pd.read_excel(selected_file, sheet_name='Linelist_Merged')
            elig_lst = pd.read_excel(selected_file, sheet_name='Eligibility_list')

            elig_lst.rename(columns={'LastPickupDate': 'LastPickupDate_e', 'DateOfCurrentVL': 'DateOfCurrentVL_e',
                                             'Last_VL_Sample_Date': 'Last_VL_Sample_Date_e'}, inplace=True)

            #merge the llsts
            merged_llst = pd.merge(curr_llst, elig_lst[['Pepid_datim', 'LastPickupDate_e','DateOfCurrentVL_e','Last_VL_Sample_Date_e']],
                                   on='Pepid_datim', how='inner')
            merged_llst_df = pd.DataFrame(merged_llst)
            #print(merged_llst_df[['Pepid_datim','LastPickupDate','LastPickupDate_e']].head(10))

            # filter pending vl
            pending_vl = merged_llst_df.loc[(((merged_llst_df['Last_VL_Sample_Date'] <= merged_llst_df['Last_VL_Sample_Date_e'])
                                            | (merged_llst_df['Last_VL_Sample_Date'].isnull()))
                                            & ((merged_llst_df['DateOfCurrentVL'] <= merged_llst_df['DateOfCurrentVL_e'])
                                            | (merged_llst_df['DateOfCurrentVL'].isnull()))
                                            & ((merged_llst_df['LastPickupDate'] > merged_llst_df['Date_of_Termination'])
                                            | (merged_llst_df['Date_of_Termination'].isnull())))]

            pending_vl_df = pd.DataFrame(pending_vl)

            title = 'pending_vl' + '.xlsx'
            save_to = filedialog.askdirectory()
            progress_lbl.destroy()
            progress_lbl1 = ck.CTkLabel(self.frame_1, text='Saving file...', font=('Century Gothic', 15, 'bold'),
                                        width=110)
            progress_lbl1.place(x=400, y=320)
            pending_vl_df.to_excel(save_to + '\\' + title, sheet_name='pending_vl', index=False)
            mb.showinfo("...Saving data!", "Done saving data... ")
            progressbar.destroy()
            progress_lbl1.destroy()

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progressbar.destroy()

    def merge_sheets(self):
        try:
            selected_file = self.file_combo_box.get()
            start_time = dt.datetime.now()
            datestring = start_time.strftime("%Y-%m-%d")
            title = 'Merged_file_' + datestring + '.xlsx'
            excel_file = pd.read_excel(selected_file, sheet_name=None)
            wb = openpyxl.load_workbook(selected_file)
            dtframe = pd.concat(excel_file.values(), ignore_index=True)
            end_time = dt.datetime.now()
            total_time_spent = end_time - start_time

            mb.showinfo("Merging status!",
                        f"All worksheets merged Successfully! \n Number of sheets merged: {len(wb.sheetnames)}\n\n File merged:\n "
                        f"{selected_file}\n\nTotal time spent: {total_time_spent}.")
            save_to = filedialog.askdirectory()
            dtframe.to_excel(save_to + '\\' + title, sheet_name='Merged_CSV_Results', index=False)
            mb.showinfo("...Saving data!", "Done saving data... ")

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')

    def merge(self):
        try:
            choosen_sheet = ""
            if self.sheet_combo_box.get() != "":
                choosen_sheet = self.sheet_combo_box.get()
            else:
                mb.showinfo(title='No sheet', message='Kindly select or enter sheet to merge!')
                return

            # merged_sheet_title = self.mergedSheet_box.get()
            # if self.mergedSheet_box.get() == "":
            merged_sheet_title = choosen_sheet
            #mb.showinfo(title='No sheet title', message=f'Note that {choosen_sheet} will be used in the absence of merged sheet_name!')

            start_time = dt.datetime.now()

            progressbar = ck.CTkProgressBar(self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....', font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=5, y=320)
            progressbar.place(x=150, y=330)

            progressbar.start()

            df_list = []

            for file in self.filenames:
                temp_df = pd.read_excel(file)
                # Extract just the filename (e.g., 'sales_jan.xlsx')
                #temp_df['Source_File'] = os.path.basename(file)
                df_list.append(temp_df)

            combined_df = pd.concat(df_list, ignore_index=True)
            datestring = start_time.strftime("%Y-%m-%d")
            title = 'CIHP_' + choosen_sheet + '_' + datestring + '_Mushin_Isolo.xlsx'
            end_time = dt.datetime.now()
            total_time_spent = end_time - start_time
            # l2.setvar('')
            # self.merge_progress_lbl.configure(text='')
            progress_lbl.destroy()
            progress_lbl1 = ck.CTkLabel(self.frame_1, text='Saving file....', font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl1.place(x=5, y=320)
            mb.showinfo("Merging status!",
                        f"...Successful! \n Number of files merged: {len(self.filenames)}\n\n Files merged:\n "
                        f"{self.filenames}\n\nTotal time spent: {total_time_spent}.")
            save_to = filedialog.askdirectory()
            combined_df.to_excel(save_to + '\\' + title, sheet_name=merged_sheet_title, index=False)

            mb.showinfo("...Saving data!", "Done saving data...! ")
            progressbar.destroy()
            progress_lbl1.destroy()
        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')

    def rename_sheets(self):
        try:
            progressbar = ck.CTkProgressBar(self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....', font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=5, y=320)
            progressbar.place(x=150, y=330)

            progressbar.start()
            for file in self.filenames:
                wb = openpyxl.load_workbook(file)
                for sheet in wb.sheetnames:
                    sheet_name = wb[sheet]
                    # Get the header row (assumed to be the first row)
                    header_row = sheet_name[1]
                    # Create a list to store column names
                    new_list = [cell.value for cell in header_row]

                    if 'HTS_ClientCode' in new_list and wb[sheet].title != 'HTS_Linelist':
                        wb[sheet].title = 'HTS_Linelist'
                    elif 'ANC_Number' in new_list and wb[sheet].title != 'PMTCT_Linelist':
                        wb[sheet].title = 'PMTCT_Linelist'
                    elif 'HEI_Number' in new_list and wb[sheet].title != 'EID_Linelist':
                        wb[sheet].title = 'EID_Linelist'
                    elif 'CurrentARTStatus_28Days' in new_list and wb[sheet].title != 'Treatment_Linelist':
                        wb[sheet].title = 'Treatment_Linelist'
                    elif 'Versioning' in new_list and wb[sheet].title != 'NMRS_Mobile_HTS_Tracker':
                        wb[sheet].title = 'NMRS_Mobile_HTS_Tracker'
                    elif 'Manifest_id' in new_list and wb[sheet].title != 'LIMS_EMR_Linelist':
                        wb[sheet].title = 'LIMS_EMR_Linelist'
                    elif 'Date_Recapture' in new_list and wb[sheet].title != 'PBS_Linelist':
                        wb[sheet].title = 'PBS_Linelist'
                    elif 'Indication_for_AHD' in new_list and wb[sheet].title != 'AHD_Linelist':
                        wb[sheet].title = 'AHD_Linelist'
                    elif 'HYPERTENSIVE' in new_list and wb[sheet].title != 'NCD_Linelist':
                        wb[sheet].title = 'NCD_Linelist'
                    elif 'Date_Enrolled_Into_OTZ' in new_list and wb[sheet].title != 'OTZ_Linelist':
                        wb[sheet].title = 'OTZ_Linelist'
                    elif 'DSD_Model' in new_list and wb[sheet].title != 'Full_Pharmacy':
                        wb[sheet].title = 'Full_Pharmacy'
                    elif 'Suggested_Next_Appt_Date' in new_list and wb[sheet].title != 'Service_Integrator':
                        wb[sheet].title = 'Service_Integrator'
                    elif '2nd_Last_VLDate' in new_list and wb[sheet].title != 'Historical_VL':
                        wb[sheet].title = 'Historical_VL'

                wb.save(file)
            progress_lbl.destroy()
            progressbar.destroy()
            mb.showinfo("Sheets renamed!", "...Successful!")
        except Exception as e:
            progress_lbl.destroy()
            progressbar.destroy()
            mb.showerror(e.__class__.__name__, f'{e}')

    def update_columns(self):
        try:
            progressbar = ck.CTkProgressBar(self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....', font=('Century Gothic', 15, 'bold'),   width=110)
            progress_lbl.place(x=5, y=320)
            progressbar.place(x=150, y=330)

            progressbar.start()
            fac_name_dictionary = {'a9EDyKYjIlc': ['Ayantuga Primary Health Center','Mushin'],
                                   'AUIjfqeZEFH': ['la Alimosho','Alimosho'],
                                   'HOJVVYgS5vV': ['la Amuwo Odofin','Amuwo Odofin'],
                                   'VHITI10xoZc': ['la Eti-Osa','Eti Osa'],
                                   'sSg7pUov51f': ['la Ifako-Ijaiye','ifako-ijaiye'],
                                   'u8skYaLV6QF': ['la Ikeja','Ikeja'],
                                   'DvkBcDk4DRQ': ['la Mushin','Mushin'],
                                   'qEW4Bhjh7Lv': ['Mushin KP One Stop Shop', 'Mushin'],
                                   'PdTC8ihrFRQ': ['Ajeabo Primary Health Center','Mushin'],
                                   'CHqAwjTU2Jc': ['General Hospital Isolo','Oshodi_Isolo'],
                                   'gFlvov8GYAp': ['St. Catherine of Siena Medical Centre – Mafoluku','Oshodi_Isolo'],
                                   'BODWX46tM9Y': ['Isolo OSS','Oshodi_Isolo'],
                                   'bjExvCDZVsB': ['Mushin General Hospital','Mushin'],
                                   'WlXQVJSBvrn': ['Lagos University Teaching Hospital','Mushin'],
                                   'LZC72BhBZBd': ['Palm Avenue Primary Health Center','Mushin']}
            datim = ''
            for file in self.filenames:
                wb = openpyxl.load_workbook(file)
                sheet_name = wb['HTS_Linelist']
                header_row = sheet_name[1]
                # Create a list to store column names
                new_list = [cell.value for cell in header_row]
                if sheet_name:
                    for col in sheet_name.iter_cols():
                        col_name = col[0].value

                        if col_name == 'State':
                            row_list = list(col[1:])
                            for cell in row_list:
                                cell.value = 'Lagos'
                        if col_name == 'SurgeCommand':
                            row_list = list(col[1:])
                            for cell in row_list:
                                cell.value = 'Mushin_Isolo'
                        if col_name == 'City':
                            row_list = list(col[1:])
                            for cell in row_list:
                                cell.value = 'Lagos'
                        if (col_name == 'FacilityName' or col_name == 'Facility') and col[1].value == 'NigeriaMRS Development Server':
                            row_list = list(col[1:])
                            for cell in row_list:
                                cell.value = fac_name_dictionary[datim][0]
                else:
                    mb.showerror('Not found!','HTS_Linelist sheet not found!')
                wb.save(file)
            progressbar.destroy()
            mb.showinfo("columns updated!", "...Successful!")
        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()

    # fetch selected dates
    def selected_dates(self):
        startdate = dt.datetime.strptime(self.Startdate_box.get(), '%d/%m/%Y')
        enddate = dt.datetime.strptime(self.Enddate_box.get(), '%d/%m/%Y')
        dates = (startdate, enddate)
        return dates

    def identify_datetime_format(self, datetime_string):
        possible_formats = [
            "%Y-%m-%d %H:%M:%S",  # YYYY-MM-DD HH:MM:SS
            "%Y-%m-%d %I:%M:%S %p",  # YYYY-MM-DD hh:mm:ss AM/PM
            "%Y-%m-%d %H:%M",  # YYYY-MM-DD HH:MM
            "%Y-%m-%d %I:%M %p",  # YYYY-MM-DD hh:mm AM/PM
            "%Y-%m-%d",  # YYYY-MM-DD
            "%d-%m-%Y %H:%M:%S",  # DD-MM-YYYY HH:MM:SS
            "%d-%m-%Y %I:%M:%S %p",  # DD-MM-YYYY hh:mm:ss AM/PM
            "%d-%m-%Y %H:%M",  # DD-MM-YYYY HH:MM
            "%d-%m-%Y %I:%M %p",  # DD-MM-YYYY hh:mm AM/PM
            "%d-%m-%Y",  # DD-MM-YYYY
            "%m-%d-%Y %H:%M:%S",  # MM-DD-YYYY HH:MM:SS
            "%m-%d-%Y %I:%M:%S %p",  # MM-DD-YYYY hh:mm:ss AM/PM
            "%m-%d-%Y %H:%M",  # MM-DD-YYYY HH:MM
            "%m-%d-%Y %I:%M %p",  # MM-DD-YYYY hh:mm AM/PM
            "%m-%d-%Y",  # MM-DD-YYYY
            "%Y/%m/%d %H:%M:%S",  # YYYY/MM/DD HH:MM:SS
            "%Y/%m/%d %I:%M:%S %p",  # YYYY/MM/DD hh:mm:ss AM/PM
            "%Y/%m/%d %H:%M",  # YYYY/MM/DD HH:MM
            "%Y/%m/%d %I:%M %p",  # YYYY/MM/DD hh:mm AM/PM
            "%Y/%m/%d",  # YYYY/MM/DD
        ]

        for format in possible_formats:
            try:
                parsed_datetime = datetime.strptime(datetime_string, format)
                if parsed_datetime:
                    return format
            except ParserError:
                pass

        return None

    def HTS_Entry_Status(self):
        selected_file = self.file_combo_box.get()
        try:
            choosen_sheet = ""
            if self.sheet_combo_box.get() != "":
                choosen_sheet = self.sheet_combo_box.get()
            else:
                mb.showinfo(title='No sheet', message='Kindly select sheet to analyze!')
                return

            # start_time = datetime.now()

            progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....',
                                       font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()
            df = pd.read_excel(selected_file, sheet_name=choosen_sheet)
            # df['VisitDate'] = pd.to_datetime(df['VisitDate'], format='%d/%m/%Y', exact=False)

            # filter selected dates
            period = ((df['VisitDate'] >= self.selected_dates()[0]) & (df['VisitDate'] <= self.selected_dates()[1]))

            # filter hts negatives
            filter_HTS_Negatives = df.loc[(df['HIV_FinalResult'] == 'Negative') & period]
            HTS_Negatives_df = pd.DataFrame(filter_HTS_Negatives)
            HTS_Negatives_df_pivot = HTS_Negatives_df[['FacilityName', 'Sex']]
            HTS_Negatives_df_pivot = HTS_Negatives_df_pivot.groupby('FacilityName').count()
            HTS_Negatives_df_pivot.columns = ['HTS_NEG']

            # filter hts positives
            filter_HTS_Positives = df.loc[(df['HIV_FinalResult'] == 'Positive') & period]
            HTS_Positives_df = pd.DataFrame(filter_HTS_Positives)
            HTS_Positives_df_pivot = HTS_Positives_df[['FacilityName', 'Sex']]
            HTS_Positives_df_pivot = HTS_Positives_df_pivot.groupby('FacilityName').count()
            HTS_Positives_df_pivot.columns = ['HTS_POS']
            HIV_FinalResult_pivot = pd.merge(HTS_Negatives_df_pivot, HTS_Positives_df_pivot, how='outer', on='FacilityName').fillna(0).astype(int)

            # filter RTRI recent from RecencyInterpretation column
            filter_hts_recent = df.loc[(df['RecencyInterpretation'] == 'Recent') & period]
            hts_recent_df = pd.DataFrame(filter_hts_recent)
            hts_recent_pivot = hts_recent_df[['FacilityName', 'Sex']]
            hts_recent_pivot = hts_recent_pivot.groupby('FacilityName').count()
            hts_recent_pivot.columns = ['RTRI_Recent']

            HIV_FinalResult_Recent_pivot = HIV_FinalResult_pivot.join(hts_recent_pivot).fillna(0).astype(int)

            # filter RTRI long term from RecencyInterpretation column
            filter_hts_long_term = df.loc[(df['RecencyInterpretation'] == 'Long Term') & period]
            hts_long_term_df = pd.DataFrame(filter_hts_long_term)
            hts_long_term_pivot = hts_long_term_df[['FacilityName', 'Sex']]
            hts_long_term_pivot = hts_long_term_pivot.groupby('FacilityName').count()
            hts_long_term_pivot.columns = ['RTRI_Long_Term']

            HIV_FinalResult_Long_Term_pivot = HIV_FinalResult_Recent_pivot.join(hts_long_term_pivot).fillna(0).astype(int)

            # filter RITA Recent from HIV_ViralLoad column
            filter_RITA_Recent = df.loc[(df['HIV_ViralLoad'] >= 1000) & period]
            RITA_Recent_df = pd.DataFrame(filter_RITA_Recent)
            RITA_Recent_df_pivot = RITA_Recent_df[['FacilityName', 'Sex']]
            RITA_Recent_df_pivot = RITA_Recent_df_pivot.groupby('FacilityName').count()
            RITA_Recent_df_pivot.columns = ['RITA_R']

            HIV_FinalResult_RITA_R_pivot = HIV_FinalResult_Long_Term_pivot.join(RITA_Recent_df_pivot).fillna(0).astype(int)

            # filter RITA long term from HIV_ViralLoad column
            filter_RITA_LT = df.loc[(df['HIV_ViralLoad'] < 1000) & period]
            RITA_LT_df = pd.DataFrame(filter_RITA_LT)
            RITA_LT_df_pivot = RITA_LT_df[['FacilityName', 'Sex']]
            RITA_LT_df_pivot = RITA_LT_df_pivot.groupby('FacilityName').count()
            RITA_LT_df_pivot.columns = ['RITA_LT']

            HIV_FinalResult_RITA_LT_pivot = HIV_FinalResult_RITA_R_pivot.join(RITA_LT_df_pivot).fillna(0).astype(int)

            progress_lbl.destroy()
            progressbar.destroy()
            date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
            date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
            title = 'HTS_Entry_Status_'+date1+'_to_'+date2+'.xlsx'
            save_to = filedialog.askdirectory()
            HIV_FinalResult_RITA_LT_pivot.to_excel(save_to + '\\' + title, sheet_name='HTS_Entry_Pivot', index=True, engine='openpyxl')
        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()

    def PMTCT_Entry_Status(self):
        selected_file = self.file_combo_box.get()
        try:
            choosen_sheet = ""
            if self.sheet_combo_box.get() != "":
                choosen_sheet = self.sheet_combo_box.get()
            else:
                mb.showinfo(title='No sheet', message='Kindly select sheet to analyze!')
                return

            # start_time = datetime.now()

            progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....',
                                       font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()
            df = pd.read_excel(selected_file, sheet_name=choosen_sheet)
            # GeneralANC_VisitDate_format = self.identify_datetime_format(df['GeneralANC_VisitDate'])
            # print(GeneralANC_VisitDate_format)
            # parsed_date = datetime.strptime(df['GeneralANC_VisitDate'], GeneralANC_VisitDate_format)
            # df['GeneralANC_VisitDate'] = pd.to_datetime(df['GeneralANC_VisitDate'], format="%Y/%m/%d")

            # filter selected dates
            period = ((df['GeneralANC_VisitDate'] >= self.selected_dates()[0]) & (df['GeneralANC_VisitDate'] <= self.selected_dates()[1]))

            # filter pmtct stat
            filter_PMTCT_STAT = df.loc[period]
            PMTCT_STAT_df = pd.DataFrame(filter_PMTCT_STAT)
            PMTCT_STAT_df_pivot = PMTCT_STAT_df[['FacilityName', 'Gender']]
            PMTCT_STAT_df_pivot = PMTCT_STAT_df_pivot.groupby('FacilityName').count()
            PMTCT_STAT_df_pivot.columns = ['PMTCT_STAT']

            # filter pmtct pos
            filter_PMTCT_POS = df.loc[period & (df['ResultOfHIVTest'] == 'Positive')]
            PMTCT_POS_df = pd.DataFrame(filter_PMTCT_POS)
            PMTCT_POS_df_pivot = PMTCT_POS_df[['FacilityName', 'Gender']]
            PMTCT_POS_df_pivot = PMTCT_POS_df_pivot.groupby('FacilityName').count()
            PMTCT_POS_df_pivot.columns = ['PMTCT_POS']

            PMTCT_STAT_POS_pivot = PMTCT_STAT_df_pivot.join(PMTCT_POS_df_pivot).fillna(0).astype(int)

            # filter pmtct art
            filter_PMTCT_ART = df.loc[period & (df['PEPFAR_Number(IfOnART)'].notnull())]
            PMTCT_ART_df = pd.DataFrame(filter_PMTCT_ART)
            PMTCT_ART_df_pivot = PMTCT_ART_df[['FacilityName', 'Gender']]
            PMTCT_ART_df_pivot = PMTCT_ART_df_pivot.groupby('FacilityName').count()
            PMTCT_ART_df_pivot.columns = ['PMTCT_ART']

            PMTCT_STAT_POS_ART_pivot = PMTCT_STAT_POS_pivot.join(PMTCT_ART_df_pivot).fillna(0).astype(int)

            progress_lbl.destroy()
            progressbar.destroy()
            date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
            date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
            title = 'PMTCT_Entry_Status_' + date1 + '_to_' + date2 + '.xlsx'
            save_to = filedialog.askdirectory()
            PMTCT_STAT_POS_ART_pivot.to_excel(save_to + '\\' + title, sheet_name='PMTCT_Entry_Pivot', index=True,
                                                   engine='openpyxl')

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()

    def IPT_Entry_Status(self):
        selected_file = self.file_combo_box.get()
        try:
            choosen_sheet = ""
            if self.sheet_combo_box.get() != "":
                choosen_sheet = self.sheet_combo_box.get()
            else:
                mb.showinfo(title='No sheet', message='Kindly select sheet to analyze!')
                return

            # start_time = datetime.now()

            progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....',
                                       font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()
            df = pd.read_excel(selected_file, sheet_name=choosen_sheet)
            # df['Date_IPT_start'] = pd.to_datetime(df['Date_IPT_start'], format='%d/%m/%Y', exact=False)

            # filter selected dates
            period = ((df['Date_IPT_start'] >= self.selected_dates()[0]) & (df['Date_IPT_start'] <= self.selected_dates()[1]))

            # filter IPT start
            filter_IPT_Start = df.loc[period]
            IPT_Start_df = pd.DataFrame(filter_IPT_Start)
            IPT_Start_df_pivot = IPT_Start_df[['FacilityName', 'Sex']]
            IPT_Start_df_pivot = IPT_Start_df_pivot.groupby('FacilityName').count()
            IPT_Start_df_pivot.columns = ['IPT_Start']

            # filter complete IPT
            filter_complete_IPT = df.loc[(period & ((((df['Outcome_of_IPT'].notnull()) & (df['Outcome_of_IPT'] != 'IPT Completed')) &
                                                    (df['Date_of_Outcome'] >= df['Date_IPT_start'])) |
                                                     ((df['Outcome_of_IPT'] == 'IPT Completed') &
                                                       ((df['Date_IPT_start'] + pd.DateOffset(months=5)) <= df['Date_of_Outcome']))))]
            Complete_IPT_df = pd.DataFrame(filter_complete_IPT)
            Complete_IPT_df_pivot = Complete_IPT_df[['FacilityName', 'Sex']]
            Complete_IPT_df_pivot = Complete_IPT_df_pivot.groupby('FacilityName').count()
            Complete_IPT_df_pivot.columns = ['Complete_IPT']

            IPT_Start_Complete = IPT_Start_df_pivot.join(Complete_IPT_df_pivot).fillna(0).astype(int)

            # filter incomplete IPT
            filter_Incomplete_IPT = df.loc[(period & (df['Outcome_of_IPT'].isnull() | df['Date_of_Outcome'].isnull() |
                                                     ((df['Outcome_of_IPT'] == 'IPT Completed') &
                                                       ((df['Date_IPT_start'] + pd.DateOffset(months=5)) > df['Date_of_Outcome'])) |
                                                     (df['Date_of_Outcome'] < df['Date_IPT_start'])))]
            self.Incomplete_IPT_df = pd.DataFrame(filter_Incomplete_IPT)
            Incomplete_IPT_df_pivot = self.Incomplete_IPT_df[['FacilityName', 'Sex']]
            Incomplete_IPT_df_pivot = Incomplete_IPT_df_pivot.groupby('FacilityName').count()
            Incomplete_IPT_df_pivot.columns = ['Incomplete_IPT']

            self.IPT_Completion_pivot = IPT_Start_Complete.join(Incomplete_IPT_df_pivot).fillna(0).astype(int)

            progress_lbl.destroy()
            progressbar.destroy()

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()
            return

        width = 500
        height = 100
        x = (self.winfo_screenwidth() // 2 - (width // 2))
        y = (self.winfo_screenheight() // 2 - (height // 2))
        top_window = ck.CTkToplevel(None)
        top_window.geometry('{}x{}+{}+{}'.format(width, height, x, y))
        top_window.title('IPT Completion')
        top_window.wm_transient(self)

        ipt_completion_lbl = ck.CTkLabel(top_window, width=200, text='IPT Completion Status: ', font=('san serif', 13, 'normal'))
        ipt_completion_lbl.place(x=5, y=20)
        ipt_completion_pivot = ck.CTkButton(top_window, command=self.IPT_Completion_pt,
                                                   text='Summary by Facility', font=('san serif', 13, 'normal'))
        ipt_completion_pivot.place(x=230, y=20)

        ipt_Completion_file = ck.CTkButton(top_window, command=self.IPT_Completion_file,
                                                  text='Download file', width=100, font=('san serif', 13, 'normal'),
                                                  border_width=0)
        ipt_Completion_file.place(x=380, y=20)

    def IPT_Completion_pt(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'IPT_Entry_Status_' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.IPT_Completion_pivot.to_excel(save_to + '\\' + title, sheet_name='IPT_Entry_Pivot', index=True, engine='openpyxl')

    def IPT_Completion_file(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'Incomplete_IPT_file' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.Incomplete_IPT_df.to_excel(save_to + '\\' + title, sheet_name='Incomplete_IPT', index=False)

    def ndr_nmrs_concurrence(self):

        selected_file = self.file_combo_box.get()
        # print(selected_file)
        try:
            # start_time = datetime.now()
            progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....', font=('Century Gothic', 15, 'bold'), width=110)
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['NMRS_Treatment_Linelist', 'NDR_Treatment_Linelist', 'NMRS_HTS_Linelist',
                                 'NDR_HTS_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            nmrs_hts = pd.read_excel(selected_file, sheet_name='NMRS_HTS_Linelist')
            ndr_hts = pd.read_excel(selected_file, sheet_name='NDR_HTS_Linelist')
            nmrs_llist = pd.read_excel(selected_file, sheet_name='NMRS_Treatment_Linelist')
            ndr_llist = pd.read_excel(selected_file, sheet_name='NDR_Treatment_Linelist')

            # Rename column and cell values
            ndr_hts.rename(columns={'facility_name':'FacilityName'}, inplace=True)
            ndr_hts['FacilityName'].replace(to_replace='la Eti Osa',value='la Eti-Osa', inplace=True)
            ndr_hts['FacilityName'].replace(to_replace='la Ifako Ijaiye', value='la Ifako-Ijaiye', inplace=True)
            ndr_hts['FacilityName'].replace(to_replace='St. Catherine of Siena Medical Centre - Mafoluku',
                                              value='St. Catherine of Siena Medical Centre – Mafoluku', inplace=True)
            ndr_llist.rename(columns={'Facility':'FacilityName'}, inplace=True)
            ndr_llist['FacilityName'].replace(to_replace='St. Catherine of Siena Medical Centre - Mafoluku', value='St. Catherine of Siena Medical Centre – Mafoluku', inplace=True)
            # ndr_llist['Patient Transferred In'].replace(to_replace='FALSE', value='No', inplace=True)
            # ndr_llist['Patient Transferred In'].replace(to_replace='TRUE', value='Yes', inplace=True)


            # filter selected dates
            nmrs_hts_period = ((nmrs_hts['VisitDate'] >= self.selected_dates()[0]) & (nmrs_hts['VisitDate'] <= self.selected_dates()[1]))
            ndr_hts_period = ((ndr_hts['visit_date'] >= self.selected_dates()[0]) & (ndr_hts['visit_date'] <= self.selected_dates()[1]))
            nmrs_llist_period = ((nmrs_llist['ARTStartDate'] >= self.selected_dates()[0]) & (nmrs_llist['ARTStartDate'] <= self.selected_dates()[1]))
            ndr_llist_period = ((ndr_llist['ART Start Date'] >= self.selected_dates()[0]) & (ndr_llist['ART Start Date'] <= self.selected_dates()[1]))

            # filter nmrs tx_curr
            filter_nmrs_tx_curr = nmrs_llist.loc[nmrs_llist['CurrentARTStatus_28Days'] == 'Active']
            nmrs_tx_curr_df = pd.DataFrame(filter_nmrs_tx_curr)
            nmrs_tx_curr_df_pivot = nmrs_tx_curr_df[['FacilityName', 'CurrentARTStatus_28Days']]
            nmrs_tx_curr_df_pivot = nmrs_tx_curr_df_pivot.groupby('FacilityName').count()
            nmrs_tx_curr_df_pivot.columns = ['nmTx_Curr']

            # filter ndr tx_curr
            filter_ndr_tx_curr = ndr_llist.loc[ndr_llist['Current Status (28 Days)'] == 'Active']
            ndr_tx_curr_df = pd.DataFrame(filter_ndr_tx_curr)
            ndr_tx_curr_df_pivot = ndr_tx_curr_df[['FacilityName', 'Current Status (28 Days)']]
            ndr_tx_curr_df_pivot = ndr_tx_curr_df_pivot.groupby('FacilityName').count()
            ndr_tx_curr_df_pivot.columns = ['ndTx_Curr']

            tx_curr_conc = pd.merge(nmrs_tx_curr_df_pivot, ndr_tx_curr_df_pivot, how='left', on='FacilityName').fillna(0).astype(int)
            tx_curr_conc['% Conc'] = (tx_curr_conc['ndTx_Curr'] / tx_curr_conc['nmTx_Curr']) * 100
            tx_curr_conc['% Conc'] = round(tx_curr_conc['% Conc'])
            #print('tx_curr_conc\n', tx_curr_conc[['nmTx_Curr', 'ndTx_Curr', '% Conc']])

            # extract records in nmrs tx_curr not found in ndr tx_curr
            nmrs_tx_curr_file = nmrs_tx_curr_df[['FacilityName', 'Pepid_datim', 'Pepid', 'ARTStartDate', 'CurrentARTStatus_28Days']]
            #print('nmrs_tx_curr_file\n', nmrs_tx_curr_file)
            # filter_ndr_inactive = ndr_llist.loc[ndr_llist['Current Status (28 Days)'] == 'Inactive']
            ndr_tx_curr_df['Pepid_datim'] = ndr_tx_curr_df['Patient Identifier'].astype(str) + "-" + ndr_tx_curr_df['DATIM Code']
            ndr_tx_curr_file = ndr_tx_curr_df[['FacilityName', 'Pepid_datim', 'Patient Identifier', 'ART Start Date', 'Current Status (28 Days)']]
            ndr_tx_curr_file.rename(columns={'Patient Identifier': 'Pepid', 'ART Start Date': 'ARTStartDate', 'Current Status (28 Days)':'CurrentARTStatus_28Days'},
                                   inplace=True)
            #print('ndr_tx_curr_file.columns\n', ndr_tx_curr_file.columns)
            #print('ndr_tx_curr_file\n', ndr_tx_curr_file)

            nmrs_ndr_tx_curr = nmrs_tx_curr_file.merge(ndr_tx_curr_file.drop_duplicates(),
                                                     on=['FacilityName', 'Pepid_datim'], how='left', indicator=True)

            #print('nmrs_ndr_tx_curr\n', nmrs_ndr_tx_curr)
            nmrs_tx_curr_file_only = nmrs_ndr_tx_curr[nmrs_ndr_tx_curr['_merge'] == 'left_only']
            nmrs_tx_curr_file_only = nmrs_tx_curr_file_only.drop('_merge', axis=1)

            count_nmrs_tx_curr_file_only = len(nmrs_tx_curr_file_only)
            self.nmrs_tx_curr_file_only_df = pd.DataFrame(nmrs_tx_curr_file_only)
            nmrs_tx_curr_file_only_pivot = self.nmrs_tx_curr_file_only_df[['FacilityName', 'Pepid_datim']]
            nmrs_tx_curr_file_only_pivot.columns = ['FacilityName', 'Tx_Curr_not_on_NDR']
            self.nmrs_tx_curr_file_only_pivot_summary = nmrs_tx_curr_file_only_pivot.pivot_table(index=['FacilityName'],
                                                                                               values=['Tx_Curr_not_on_NDR'],
                                                                                             aggfunc='count')

            # filter nmrs tx_pvls
            # get threshold date
            vdate = self.VLdate_box.get()
            vdate_obj = datetime.strptime(vdate, "%d/%m/%Y")
            months_back_3 = vdate_obj - relativedelta(months=3)
            months_back_3 = months_back_3.strftime("%d/%m/%Y")
            # get past 9 months date from threshold
            months_back_9 = vdate_obj - relativedelta(months=9)
            months_back_9 = months_back_9.strftime("%d/%m/%Y")
            vldate = date.strftime(vdate_obj, "%d/%m/%Y")

            #Active clients with vl results (denominator)
            nmrs_tx_pvls_Den = nmrs_llist.loc[((nmrs_llist['ARTStartDate'] <= months_back_3)
                                        & (nmrs_llist['CurrentARTStatus_28Days'] == 'Active')
                                        & (nmrs_llist['CurrentVL'].isnull()))] #Active clients with vl results
            nmrs_tx_pvls_Den_df = pd.DataFrame(nmrs_tx_pvls_Den)

            #filter suppressed vl
            nmrs_tx_pvls_Num = nmrs_tx_pvls_Den_df.loc[(nmrs_tx_pvls_Den_df['CurrentVL'] < 1000)]
            nmrs_tx_pvls_Num_df = pd.DataFrame(nmrs_tx_pvls_Num)

            # nmrs_tx_pvls_Den_df
            nmrs_tx_pvls_Den_df_pivot = nmrs_tx_pvls_Den_df[['FacilityName', 'CurrentARTStatus_28Days']]
            nmrs_tx_pvls_Den_df_pivot = nmrs_tx_pvls_Den_df_pivot.groupby('FacilityName').count()
            nmrs_tx_pvls_Den_df_pivot.columns = ['nmTx_PVLS_Den']

            nmTx_PVLS_Den_column = pd.merge(tx_curr_conc, nmrs_tx_pvls_Den_df_pivot, how='outer',
                                            on='FacilityName').fillna(0).astype(int)

            # nmrs_tx_pvls_Num_df = pd.DataFrame(filter_nmrs_tx_pvls_Num)
            nmrs_tx_pvls_Num_df_pivot = nmrs_tx_pvls_Num_df[['FacilityName', 'CurrentARTStatus_28Days']]
            nmrs_tx_pvls_Num_df_pivot = nmrs_tx_pvls_Num_df_pivot.groupby('FacilityName').count()
            nmrs_tx_pvls_Num_df_pivot.columns = ['nmTx_PVLS_Num']

            nmTx_PVLS_Num_column = pd.merge(nmTx_PVLS_Den_column, nmrs_tx_pvls_Num_df_pivot, how='outer', on='FacilityName').fillna(0).astype(int)

            nmTx_PVLS_Num_column['nmTx_PVLS'] = (nmTx_PVLS_Num_column['nmTx_PVLS_Num'] / nmTx_PVLS_Num_column[
                'nmTx_PVLS_Den']) * 100
            nmTx_PVLS_Num_column['nmTx_PVLS'] = round(nmTx_PVLS_Num_column['nmTx_PVLS'])

            # filter ndr tx_pvls
            # Active clients with vl results (denominator)
            ndr_tx_pvls_Den = ndr_llist.loc[((ndr_llist['ART Start Date'] <= months_back_3)
                                               & (ndr_llist['Current Status (28 Days)'] == 'Active')
                                               & (ndr_llist['Current Viral Load'].isnull()))]  # Active clients with vl results
            ndr_tx_pvls_Den_df = pd.DataFrame(ndr_tx_pvls_Den)

            # filter suppressed vl
            ndr_tx_pvls_Num = ndr_tx_pvls_Den_df.loc[(ndr_tx_pvls_Den_df['CurrentVL'] < 1000)]
            ndr_tx_pvls_Num_df = pd.DataFrame(ndr_tx_pvls_Num)

            # ndr_tx_pvls_Den_df
            ndr_tx_pvls_Den_df_pivot = ndr_tx_pvls_Den_df[['FacilityName', 'CurrentARTStatus_28Days']]
            ndr_tx_pvls_Den_df_pivot = ndr_tx_pvls_Den_df_pivot.groupby('FacilityName').count()
            ndr_tx_pvls_Den_df_pivot.columns = ['ndTx_PVLS_Den']

            ndTx_PVLS_Den_column = pd.merge(nmTx_PVLS_Num_column, ndr_tx_pvls_Den_df_pivot, how='outer',
                                            on='FacilityName').fillna(0).astype(int)

            # nmrs_tx_pvls_Num_df = pd.DataFrame(filter_nmrs_tx_pvls_Num)
            ndr_tx_pvls_Num_df_pivot = ndr_tx_pvls_Num_df[['FacilityName', 'CurrentARTStatus_28Days']]
            ndr_tx_pvls_Num_df_pivot = ndr_tx_pvls_Num_df_pivot.groupby('FacilityName').count()
            ndr_tx_pvls_Num_df_pivot.columns = ['ndTx_PVLS_Num']

            ndTx_PVLS_Num_column = pd.merge(ndTx_PVLS_Den_column, ndr_tx_pvls_Num_df_pivot, how='outer',
                                            on='FacilityName').fillna(0).astype(int)

            ndTx_PVLS_Num_column['ndTx_PVLS'] = (ndTx_PVLS_Num_column['ndTx_PVLS_Num'] / ndTx_PVLS_Num_column[
                'ndTx_PVLS_Den']) * 100
            ndTx_PVLS_Num_column['ndTx_PVLS'] = round(ndTx_PVLS_Num_column['ndTx_PVLS'])

            ndTx_PVLS_Num_column['PVLS_conc'] = (ndTx_PVLS_Num_column['ndTx_PVLS']/ndTx_PVLS_Num_column['nmTx_PVLS'])*100
            ndTx_PVLS_Num_column['PVLS_conc'] = round(ndTx_PVLS_Num_column['PVLS_conc'])

            # extract records in nmrs tx_pvls_Den not found in ndr tx_pvls_Den
            nmrs_tx_pvls_file = nmrs_tx_pvls_Den_df[['FacilityName', 'Pepid_datim', 'Pepid', 'ARTStartDate', 'CurrentARTStatus_28Days']]
            # print('nmrs_tx_curr_file\n', nmrs_tx_pvls_file)
            # filter_ndr_inactive = ndr_llist.loc[ndr_llist['Current Status (28 Days)'] == 'Inactive']

            ndr_tx_pvls_file = ndr_tx_pvls_Den_df[['FacilityName', 'Pepid_datim', 'Patient Identifier', 'ART Start Date', 'Current Status (28 Days)']]
            ndr_tx_pvls_file.rename(columns={'Patient Identifier': 'Pepid', 'ART Start Date': 'ARTStartDate',
                                             'Current Status (28 Days)': 'CurrentARTStatus_28Days'}, inplace=True)
            # print('ndr_tx_curr_file.columns\n', ndr_tx_curr_file.columns)
            # print('ndr_tx_curr_file\n', ndr_tx_curr_file)

            nmrs_ndr_tx_pvls_den = nmrs_tx_pvls_file.merge(ndr_tx_pvls_file.drop_duplicates(),
                                                       on=['FacilityName', 'Pepid_datim'], how='left', indicator=True)

            # print('nmrs_ndr_tx_curr\n', nmrs_ndr_tx_curr)
            nmrs_tx_pvls_den_file_only = nmrs_ndr_tx_pvls_den[nmrs_ndr_tx_pvls_den['_merge'] == 'left_only']
            nmrs_tx_pvls_den_file_only = nmrs_tx_pvls_den_file_only.drop('_merge', axis=1)

            count_nmrs_tx_pvls_den_file_only = len(nmrs_tx_pvls_den_file_only)
            self.nmrs_tx_pvls_den_file_only_df = pd.DataFrame(nmrs_tx_pvls_den_file_only)
            nmrs_tx_pvls_den_file_only_pivot = self.nmrs_tx_pvls_den_file_only_df[['FacilityName', 'Pepid_datim']]
            nmrs_tx_pvls_den_file_only_pivot.columns = ['FacilityName', 'Tx_PVLS_Den_not_on_NDR']
            self.nmrs_tx_pvls_den_file_only_pivot_summary = nmrs_tx_pvls_den_file_only_pivot.pivot_table(index=['FacilityName'],
                                                                                                 values=['Tx_PVLS_Den_not_on_NDR'],
                                                                                                 aggfunc='count')

            # filter nmrs hts pos
            filter_nmrs_hts_pos = nmrs_hts.loc[nmrs_hts_period & (nmrs_hts['HIV_FinalResult'] == 'Positive')]
            nmrs_hts_pos_df = pd.DataFrame(filter_nmrs_hts_pos)
            nmrs_hts_pos_df_pivot = nmrs_hts_pos_df[['FacilityName', 'HIV_FinalResult']]
            nmrs_hts_pos_df_pivot = nmrs_hts_pos_df_pivot.groupby('FacilityName').count()
            nmrs_hts_pos_df_pivot.columns = ['nmHTS_POS']

            nmrs_hts_pos_column = pd.merge(ndTx_PVLS_Num_column, nmrs_hts_pos_df_pivot, how='outer', on='FacilityName').fillna(0).astype(int)

            # filter ndr hts pos
            filter_ndr_hts_pos = ndr_hts.loc[ndr_hts_period & (ndr_hts['hts_test_result'] == 'Pos')]
            ndr_hts_pos_df = pd.DataFrame(filter_ndr_hts_pos)
            ndr_hts_pos_df_pivot = ndr_hts_pos_df[['FacilityName', 'hts_test_result']]
            ndr_hts_pos_df_pivot = ndr_hts_pos_df_pivot.groupby('FacilityName').count()
            ndr_hts_pos_df_pivot.columns = ['ndHTS_POS']

            # extract records in nmrs hts pos not found in ndr hts pos
            nmrs_hts_pos_file = nmrs_hts_pos_df[['FacilityName', 'Datim_HTS_ClientCode', 'HTS_ClientCode', 'VisitDate', 'HIV_FinalResult']]
            ndr_hts_pos_df['Datim_HTS_ClientCode'] = ndr_hts_pos_df['datim_code'].astype(str) +"_"+ ndr_hts_pos_df['client_code'].astype(str)
            ndr_hts_pos_file = ndr_hts_pos_df[['FacilityName', 'Datim_HTS_ClientCode','client_code','visit_date','hts_test_result']]
            ndr_hts_pos_file.rename(columns={'client_code': 'HTS_ClientCode','visit_date':'VisitDate','hts_test_result':'HIV_FinalResult'}, inplace=True)

            nmrs_ndr_pos = nmrs_hts_pos_file.merge(ndr_hts_pos_file.drop_duplicates(), on=['FacilityName', 'Datim_HTS_ClientCode'], how='left', indicator=True)

            nmrs_hts_pos_file_only = nmrs_ndr_pos[nmrs_ndr_pos['_merge'] == 'left_only']
            nmrs_hts_pos_file_only = nmrs_hts_pos_file_only.drop('_merge', axis=1)

            count_nmrs_hts_pos_file_only = len(nmrs_hts_pos_file_only)
            self.nmrs_hts_pos_file_only_df = pd.DataFrame(nmrs_hts_pos_file_only)
            nmrs_hts_pos_file_only_pivot = self.nmrs_hts_pos_file_only_df[['FacilityName', 'Datim_HTS_ClientCode']]
            nmrs_hts_pos_file_only_pivot.columns = ['FacilityName', 'HTS_POS_not_on_NDR']
            self.nmrs_hts_pos_file_only_pivot_summary = nmrs_hts_pos_file_only_pivot.pivot_table(index=['FacilityName'],
                                                                                               values=['HTS_POS_not_on_NDR'],
                                                                                               aggfunc='count')

            ndr_nmrs_hts_conc = pd.merge(nmrs_hts_pos_column, ndr_hts_pos_df_pivot, how='outer', on='FacilityName').fillna(0).astype(int)
            ndr_nmrs_hts_conc['% HTS_Conc'] = (ndr_nmrs_hts_conc['ndHTS_POS']/ndr_nmrs_hts_conc['nmHTS_POS']) * 100
            ndr_nmrs_hts_conc['% HTS_Conc'] = round(ndr_nmrs_hts_conc['% HTS_Conc'])
            ndr_nmrs_hts_conc['% HTS_Conc'] = numpy.nan_to_num(ndr_nmrs_hts_conc['% HTS_Conc'], posinf=0, neginf=0).astype(int)
            #print('ndr_nmrs_hts_conc:\n', ndr_nmrs_hts_conc)

            # filter nmrs hts neg
            filter_nmrs_hts_neg = nmrs_hts.loc[nmrs_hts_period & (nmrs_hts['HIV_FinalResult'] == 'Negative')]
            nmrs_hts_neg_df = pd.DataFrame(filter_nmrs_hts_neg)
            nmrs_hts_neg_df_pivot = nmrs_hts_neg_df[['FacilityName', 'HIV_FinalResult']]
            nmrs_hts_neg_df_pivot = nmrs_hts_neg_df_pivot.groupby('FacilityName').count()
            nmrs_hts_neg_df_pivot.columns = ['nmHTS_Neg']

            nmrs_hts_neg_column = pd.merge(ndr_nmrs_hts_conc, nmrs_hts_neg_df_pivot, how='outer',
                                           on='FacilityName').fillna(0).astype(int)

            # filter ndr hts neg
            filter_ndr_hts_neg = ndr_hts.loc[ndr_hts_period & (ndr_hts['hts_test_result'] == 'Neg')]
            ndr_hts_neg_df = pd.DataFrame(filter_ndr_hts_neg)
            ndr_hts_neg_df_pivot = ndr_hts_neg_df[['FacilityName', 'hts_test_result']]
            ndr_hts_neg_df_pivot = ndr_hts_neg_df_pivot.groupby('FacilityName').count()
            ndr_hts_neg_df_pivot.columns = ['ndHTS_Neg']

            # extract records in nmrs hts neg not found in ndr hts neg
            nmrs_hts_neg_file = nmrs_hts_neg_df[
                ['FacilityName', 'Datim_HTS_ClientCode', 'HTS_ClientCode', 'VisitDate', 'HIV_FinalResult']]
            ndr_hts_neg_df['Datim_HTS_ClientCode'] = ndr_hts_neg_df['datim_code'].astype(str) + "_" + ndr_hts_neg_df[
                'client_code'].astype(str)
            ndr_hts_neg_file = ndr_hts_neg_df[
                ['FacilityName', 'Datim_HTS_ClientCode', 'client_code', 'visit_date', 'hts_test_result']]
            ndr_hts_neg_file.rename(columns={'client_code': 'HTS_ClientCode', 'visit_date': 'VisitDate',
                                             'hts_test_result': 'HIV_FinalResult'}, inplace=True)

            nmrs_ndr_neg = nmrs_hts_neg_file.merge(ndr_hts_neg_file.drop_duplicates(),
                                                   on=['FacilityName', 'Datim_HTS_ClientCode'], how='left',
                                                   indicator=True)

            nmrs_hts_neg_file_only = nmrs_ndr_neg[nmrs_ndr_neg['_merge'] == 'left_only']
            nmrs_hts_neg_file_only = nmrs_hts_neg_file_only.drop('_merge', axis=1)

            count_nmrs_hts_neg_file_only = len(nmrs_hts_neg_file_only)
            self.nmrs_hts_neg_file_only_df = pd.DataFrame(nmrs_hts_neg_file_only)
            nmrs_hts_neg_file_only_pivot = self.nmrs_hts_neg_file_only_df[['FacilityName', 'Datim_HTS_ClientCode']]
            nmrs_hts_neg_file_only_pivot.columns = ['FacilityName', 'HTS_Neg_not_on_NDR']
            self.nmrs_hts_neg_file_only_pivot_summary = nmrs_hts_neg_file_only_pivot.pivot_table(index=['FacilityName'],
                                                                                                 values=[
                                                                                                     'HTS_Neg_not_on_NDR'],
                                                                                                 aggfunc='count')

            ndr_nmrs_hts_neg_conc = pd.merge(nmrs_hts_neg_column, ndr_hts_neg_df_pivot, how='outer',
                                         on='FacilityName').fillna(0).astype(int)
            ndr_nmrs_hts_neg_conc['% HTS_Neg_Conc'] = (ndr_nmrs_hts_neg_conc['ndHTS_Neg'] / ndr_nmrs_hts_neg_conc['nmHTS_Neg']) * 100
            ndr_nmrs_hts_neg_conc['% HTS_Neg_Conc'] = round(ndr_nmrs_hts_neg_conc['% HTS_Neg_Conc'])
            ndr_nmrs_hts_neg_conc['% HTS_Neg_Conc'] = numpy.nan_to_num(ndr_nmrs_hts_neg_conc['% HTS_Neg_Conc'], posinf=0,
                                                               neginf=0).astype(int)
            #print('ndr_nmrs_hts_conc:\n', ndr_nmrs_hts_neg_conc)

            # filter nmrs tx_new
            filter_nmrs_tx_new = nmrs_llist.loc[nmrs_llist_period & nmrs_llist['TI'].isnull()]
            nmrs_tx_new_df = pd.DataFrame(filter_nmrs_tx_new)
            # print(nmrs_tx_new_df[['FacilityName', 'Pepid_datim', 'Pepid', 'ARTStartDate', 'TI']].to_string(index=False))
            nmrs_tx_new_df_pivot = nmrs_tx_new_df[['FacilityName', 'Sex']]
            nmrs_tx_new_df_pivot = nmrs_tx_new_df_pivot.groupby('FacilityName').count()
            nmrs_tx_new_df_pivot.columns = ['nmTx_New']
            # print('nmrs_tx_new_df_pivot:\n', nmrs_tx_new_df_pivot)

            nmTx_New_column = pd.merge(ndr_nmrs_hts_neg_conc, nmrs_tx_new_df_pivot, how='outer', on='FacilityName').fillna(0).astype(int)
            # print('nmTx_New_column:\n', nmTx_New_column)

            # filter ndr tx_new
            filter_ndr_tx_new = ndr_llist.loc[ndr_llist_period & (ndr_llist['Patient Transferred In'].isnull())]
            ndr_tx_new_df = pd.DataFrame(filter_ndr_tx_new)
            #print(ndr_tx_new_df[['FacilityName', 'Patient Identifier', 'ART Start Date','Patient Transferred In']].to_string(index=False))
            ndr_tx_new_df_pivot = ndr_tx_new_df[['FacilityName', 'Sex']]
            ndr_tx_new_df_pivot = ndr_tx_new_df_pivot.groupby('FacilityName').count()
            ndr_tx_new_df_pivot.columns = ['ndTx_New']
            # print('ndr_tx_new_df_pivot:\n', ndr_tx_new_df_pivot)

            ndTx_New_column = pd.merge(nmTx_New_column, ndr_tx_new_df_pivot, how='outer', on='FacilityName').fillna(0).astype(int)
            # print('ndTx_New_column:\n', ndTx_New_column)

            ndTx_New_column['% Tx_New Conc'] = (ndTx_New_column['ndTx_New']/ndTx_New_column['nmTx_New']) * 100

            ndTx_New_column['% Tx_New Conc'] = round(ndTx_New_column['% Tx_New Conc'])

            # extract records in nmrs tx_new not found in ndr tx_new
            nmrs_tx_new_file = nmrs_tx_new_df[['FacilityName', 'Pepid_datim', 'Pepid', 'ARTStartDate']]
            ndr_tx_new_df['Pepid_datim'] = ndr_tx_new_df['Patient Identifier'].astype(str) + "-" + ndr_tx_new_df['DATIM Code'].astype(str)
            ndr_tx_new_file = ndr_tx_new_df[['FacilityName', 'Pepid_datim', 'Patient Identifier', 'ART Start Date']]
            ndr_tx_new_file.rename(columns={'Patient Identifier': 'Pepid', 'ART Start Date': 'ARTStartDate'}, inplace=True)

            nmrs_ndr_tx_new = nmrs_tx_new_file.merge(ndr_tx_new_file.drop_duplicates(), on=['FacilityName', 'Pepid_datim'], how='left', indicator=True)
            nmrs_tx_new_file_only = nmrs_ndr_tx_new[nmrs_ndr_tx_new['_merge'] == 'left_only']
            nmrs_tx_new_file_only = nmrs_tx_new_file_only.drop('_merge', axis=1)

            count_nmrs_tx_new_file_only = len(nmrs_tx_new_file_only)
            self.nmrs_tx_new_file_only_df = pd.DataFrame(nmrs_tx_new_file_only)
            nmrs_tx_new_file_only_pivot = self.nmrs_tx_new_file_only_df[['FacilityName', 'Pepid_datim']]
            nmrs_tx_new_file_only_pivot.columns = ['FacilityName', 'Tx_New_not_on_NDR']
            self.nmrs_tx_new_file_only_pivot_summary = nmrs_tx_new_file_only_pivot.pivot_table(index=['FacilityName'],
                                                                                                 values=['Tx_New_not_on_NDR'],
                                                                                                 aggfunc='count')

            # filter NMRS HTS Recent
            filter_nmHTS_Recent = nmrs_hts.loc[nmrs_hts_period & (nmrs_hts['HIVRecencyTestName'] == 'Asante')]
            nmHTS_Recent_df = pd.DataFrame(filter_nmHTS_Recent)
            nmHTS_Recent_df_pivot = nmHTS_Recent_df[['FacilityName', 'HIVRecencyTestName']]
            nmHTS_Recent_df_pivot = nmHTS_Recent_df_pivot.groupby('FacilityName').count()
            nmHTS_Recent_df_pivot.columns = ['nmHTS_Recent']
            nmHTS_Recent_column = pd.merge(ndTx_New_column, nmHTS_Recent_df_pivot, how='outer', on='FacilityName').fillna(0).astype(int)
            #print('nmHTS_Recent_column:\n', nmHTS_Recent_column)

            # filter NDR HTS Recent
            filter_ndHTS_Recent = ndr_hts.loc[ndr_hts_period & ((ndr_hts['recency_test_name'] == 'Asante') |
                                                                  (ndr_hts['recency_test_name'] == 'AS'))]
            ndHTS_Recent_df = pd.DataFrame(filter_ndHTS_Recent)
            ndHTS_Recent_df_pivot = ndHTS_Recent_df[['FacilityName', 'recency_test_name']]
            ndHTS_Recent_df_pivot = ndHTS_Recent_df_pivot.groupby('FacilityName').count()
            ndHTS_Recent_df_pivot.columns = ['ndHTS_Recent']
            #print('ndHTS_Recent_df_pivot:\n', ndHTS_Recent_df_pivot)

            ndHTS_Recent_column = pd.merge(nmHTS_Recent_column, ndHTS_Recent_df_pivot, how='left', on='FacilityName').fillna(0).astype(int)
            ndHTS_Recent_column.replace(np.inf, 0, inplace=True)

            #print('ndHTS_Recent_column1:\n', ndHTS_Recent_column)
            ndHTS_Recent_column['% HTS R Conc'] = ((ndHTS_Recent_column['ndHTS_Recent'] / ndHTS_Recent_column['nmHTS_Recent'])) * 100
            ndHTS_Recent_column['% HTS R Conc'].replace(np.inf, np.nan, inplace=True)
            ndHTS_Recent_column['% HTS R Conc'].fillna(0).astype(int)
            ndHTS_Recent_column['% HTS R Conc'] = round(ndHTS_Recent_column['% HTS R Conc'])
            #print('ndHTS_Recent_column:\n', ndHTS_Recent_column)

            # extract records in nmrs hts recent not found in ndr hts recent
            nmHTS_Recent_file = nmHTS_Recent_df[['FacilityName', 'Datim_HTS_ClientCode', 'HTS_ClientCode', 'VisitDate', 'HIVRecencyTestName']]
            ndHTS_Recent_df['Datim_HTS_ClientCode'] = ndHTS_Recent_df['datim_code'].astype(str) + "_" + ndHTS_Recent_df['client_code'].astype(str)
            ndHTS_Recent_file = ndHTS_Recent_df[['FacilityName', 'Datim_HTS_ClientCode', 'client_code', 'visit_date', 'recency_test_name']]
            ndHTS_Recent_file.rename(columns={'client_code': 'HTS_ClientCode', 'visit_date': 'VisitDate',
                                             'recency_test_name': 'HIVRecencyTestName'}, inplace=True)

            nmrs_ndr_recent = nmHTS_Recent_file.merge(ndHTS_Recent_file.drop_duplicates(), on=['FacilityName', 'Datim_HTS_ClientCode'], how='left', indicator=True)
            nmHTS_Recent_file_only = nmrs_ndr_recent[nmrs_ndr_recent['_merge'] == 'left_only']
            nmHTS_Recent_file_only = nmHTS_Recent_file_only.drop('_merge', axis=1)

            count_nmHTS_Recent_file_only = len(nmHTS_Recent_file_only)
            self.nmHTS_Recent_file_only_df = pd.DataFrame(nmHTS_Recent_file_only)
            nmHTS_Recent_file_only_pivot = self.nmHTS_Recent_file_only_df[['FacilityName', 'Datim_HTS_ClientCode']]
            nmHTS_Recent_file_only_pivot.columns = ['FacilityName', 'HTS_Recent_not_on_NDR']
            self.nmHTS_Recent_file_only_pivot_summary = nmHTS_Recent_file_only_pivot.pivot_table(index=['FacilityName'],
                                                                                                          values=['HTS_Recent_not_on_NDR'],
                                                                                                          aggfunc='count')

            # filter nmRTRI Recent
            filter_nmRTRI_Recent = nmrs_hts.loc[nmrs_hts_period & (nmrs_hts['RecencyInterpretation'] == 'Recent')]
            nmRTRI_Recent_df = pd.DataFrame(filter_nmRTRI_Recent)
            nmRTRI_Recent_df_pivot = nmRTRI_Recent_df[['FacilityName', 'RecencyInterpretation']]
            nmRTRI_Recent_df_pivot = nmRTRI_Recent_df_pivot.groupby('FacilityName').count()
            nmRTRI_Recent_df_pivot.columns = ['nmRTRI_Recent']
            #print('nmRTRI_Recent_df_pivot:\n', nmRTRI_Recent_df_pivot)
            nmRTRI_Recent_column = ndHTS_Recent_column.join(nmRTRI_Recent_df_pivot).fillna(0).astype(int)
            #print('nmRTRI_Recent_column:\n', nmRTRI_Recent_column)

            # filter ndRTRI Recent
            filter_ndRTRI_Recent = ndr_hts.loc[ndr_hts_period & ((ndr_hts['recency_interpretation'] == 'Recent') |
                                                                 (ndr_hts['recency_interpretation'] == 'R'))]
            ndRTRI_Recent_df = pd.DataFrame(filter_ndRTRI_Recent)
            ndRTRI_Recent_df_pivot = ndRTRI_Recent_df[['FacilityName', 'recency_interpretation']]
            ndRTRI_Recent_df_pivot = ndRTRI_Recent_df_pivot.groupby('FacilityName').count()
            ndRTRI_Recent_df_pivot.columns = ['ndRTRI_Recent']

            ndRTRI_Recent_column = nmRTRI_Recent_column.join(ndRTRI_Recent_df_pivot).fillna(0).astype(int)
            ndRTRI_Recent_column['% RTRI Conc'] = (ndRTRI_Recent_column['ndRTRI_Recent']/ndRTRI_Recent_column['nmRTRI_Recent']) * 100
            ndRTRI_Recent_column['% RTRI Conc'] = round(ndRTRI_Recent_column['% RTRI Conc'])

            # filter nmrs RITA Recent
            filter_nmRITA_Recent = nmrs_hts.loc[(nmrs_hts['HIV_ViralLoad'] >= 1000) & nmrs_hts_period]
            nmRITA_Recent_df = pd.DataFrame(filter_nmRITA_Recent)
            nmRITA_Recent_df_pivot = nmRITA_Recent_df[['FacilityName', 'Sex']]
            nmRITA_Recent_df_pivot = nmRITA_Recent_df_pivot.groupby('FacilityName').count()
            nmRITA_Recent_df_pivot.columns = ['nmRITA_R']

            nmRITA_R_column = ndRTRI_Recent_column.join(nmRITA_Recent_df_pivot).fillna(0).astype(int)

            # filter ndr RITA Recent
            filter_ndRITA_Recent = ndr_hts.loc[(ndr_hts['viral_load_result'] >= 1000) & ndr_hts_period]
            ndRITA_Recent_df = pd.DataFrame(filter_ndRITA_Recent)
            ndRITA_Recent_df_pivot = ndRITA_Recent_df[['FacilityName', 'Sex']]
            ndRITA_Recent_df_pivot = ndRITA_Recent_df_pivot.groupby('FacilityName').count()
            ndRITA_Recent_df_pivot.columns = ['ndRITA_R']

            ndRITA_R_column = nmRITA_R_column.join(ndRITA_Recent_df_pivot).fillna(0).astype(int)
            ndRITA_R_column['% RITA_R Conc'] = (ndRITA_R_column['ndRITA_R'] /
                                                   ndRITA_R_column['nmRITA_R']) * 100
            ndRITA_R_column['% RITA_R Conc'] = round(ndRITA_R_column['% RITA_R Conc'])

            # filter nmrs RITA long term
            filter_nmRITA_lt = nmrs_hts.loc[(nmrs_hts['HIV_ViralLoad'] < 1000) & nmrs_hts_period]
            nmRITA_lt_df = pd.DataFrame(filter_nmRITA_lt)
            nmRITA_lt_df_pivot = nmRITA_lt_df[['FacilityName', 'Sex']]
            nmRITA_lt_df_pivot = nmRITA_lt_df_pivot.groupby('FacilityName').count()
            nmRITA_lt_df_pivot.columns = ['nmRITA_LT']

            nmRITA_lt_column = ndRITA_R_column.join(nmRITA_lt_df_pivot).fillna(0).astype(int)

            # filter ndr RITA long term
            filter_ndRITA_lt = ndr_hts.loc[(ndr_hts['viral_load_result'] < 1000) & ndr_hts_period]
            ndRITA_lt_df = pd.DataFrame(filter_ndRITA_lt)
            ndRITA_lt_df_pivot = ndRITA_lt_df[['FacilityName', 'Sex']]
            ndRITA_lt_df_pivot = ndRITA_lt_df_pivot.groupby('FacilityName').count()
            ndRITA_lt_df_pivot.columns = ['ndRITA_LT']

            self.ndRITA_lt_column = nmRITA_lt_column.join(ndRITA_lt_df_pivot).fillna(0).astype(int)
            self.ndRITA_lt_column['% RITA_LT Conc'] = (self.ndRITA_lt_column['ndRITA_LT'] /
                                                self.ndRITA_lt_column['nmRITA_LT']) * 100
            self.ndRITA_lt_column['% RITA_LT Conc'] = round(self.ndRITA_lt_column['% RITA_LT Conc'])


            progress_lbl.destroy()
            progressbar.destroy()
        except Exception as e:
            exc_type, exc_value, exc_tb = sys.exc_info()
            tb_frame = traceback.extract_tb(exc_tb)[-1]
            filename = tb_frame.filename
            line_no = tb_frame.lineno
            func_name = tb_frame.name
            # Read the line manually from the file
            code_line = linecache.getline(filename, line_no).strip()
            mb.showerror(e.__class__.__name__, f"Error: {e}\n"f"Location: {filename}, "
                                              f"line {line_no}, in {func_name}\n"f"Code: {code_line}")
            print(f"Error: {e}")
            print(f"File: {filename}")
            print(f"Line: {line_no}")
            print(f"Function: {func_name}")
            print(f"Code: {code_line if code_line else '(code line not available)'}")

            progress_lbl.destroy()
            progressbar.destroy()
            return

        width = 600
        height = 400
        x = (self.winfo_screenwidth() // 2 - (width // 2))
        y = (self.winfo_screenheight() // 2 - (height // 2))
        top_window = ck.CTkToplevel(None)
        top_window.geometry('{}x{}+{}+{}'.format(width, height, x, y))
        top_window.title('NMRS-NDR Concurrence')
        top_window.wm_transient(self)

        N_N_Concurrence_lbl = ck.CTkLabel(top_window, width=200, text='N_N_Concurrence table: ', font=('san serif', 13, 'normal'))
        N_N_Concurrence_lbl.place(x=5, y=20)
        N_N_Concurrence_pivot = ck.CTkButton(top_window, command=self.N_N_Concurrence_pt,
                                            text='Summary by Facility', width=100, font=('san serif', 13, 'normal'))
        N_N_Concurrence_pivot.place(x=230, y=20)

        hts_pos_non_conc_lbl = ck.CTkLabel(top_window, width=200, text=f'NMRS HTS POS not on NDR: {count_nmrs_hts_pos_file_only}', font=('san serif', 13, 'normal'))
        hts_pos_non_conc_lbl.place(x=5, y=70)
        hts_pos_non_conc_pivot = ck.CTkButton(top_window, command=self.hts_pos_non_conc_pt,
                                            text='Summary by Facility', width=100, font=('san serif', 13, 'normal'),
                                            border_width=0)
        hts_pos_non_conc_pivot.place(x=230, y=70)
        hts_pos_non_conc_df = ck.CTkButton(top_window, command=self.hts_pos_non_conc_file,
                                            text='Download file', width=100, font=('san serif', 13, 'normal'),
                                            border_width=0)
        hts_pos_non_conc_df.place(x=380, y=70)
        tx_new_non_conc_lbl = ck.CTkLabel(top_window, width=200, text=f'Tx_New not on NDR: {count_nmrs_tx_new_file_only}',
                                           font=('san serif', 13, 'normal'))
        tx_new_non_conc_lbl.place(x=5, y=120)
        tx_new_non_conc_pivot = ck.CTkButton(top_window, command=self.tx_new_non_conc_pt,
                                              text='Summary by Facility', width=100, font=('san serif', 13, 'normal'),
                                              border_width=0)
        tx_new_non_conc_pivot.place(x=230, y=120)
        tx_new_non_conc_df = ck.CTkButton(top_window, command=self.tx_new_non_conc_file,
                                           text='Download file', width=100, font=('san serif', 13, 'normal'),
                                           border_width=0)
        tx_new_non_conc_df.place(x=380, y=120)
        hts_recent_non_conc_lbl = ck.CTkLabel(top_window, width=200, text=f'HTS recent not on NDR: {count_nmHTS_Recent_file_only}',
                                          font=('san serif', 13, 'normal'))
        hts_recent_non_conc_lbl.place(x=5, y=170)
        hts_recent_non_conc_pivot = ck.CTkButton(top_window, command=self.hts_recent_non_conc_pt,
                                             text='Summary by Facility', width=100, font=('san serif', 13, 'normal'),
                                             border_width=0)
        hts_recent_non_conc_pivot.place(x=230, y=170)
        hts_recent_non_conc_df = ck.CTkButton(top_window, command=self.hts_recent_non_conc_file,
                                          text='Download file', width=100, font=('san serif', 13, 'normal'),
                                          border_width=0)
        hts_recent_non_conc_df.place(x=380, y=170)

        tx_curr_non_conc_lbl = ck.CTkLabel(top_window, width=200,
                                              text=f'Tx_Curr not Processed: {count_nmrs_tx_curr_file_only}',
                                              font=('san serif', 13, 'normal'))
        tx_curr_non_conc_lbl.place(x=5, y=220)
        tx_curr_non_conc_pivot = ck.CTkButton(top_window, command=self.tx_curr_non_conc_pt,
                                                 text='Summary by Facility', width=100,
                                                 font=('san serif', 13, 'normal'),
                                                 border_width=0)
        tx_curr_non_conc_pivot.place(x=230, y=220)
        tx_curr_non_conc_df = ck.CTkButton(top_window, command=self.tx_curr_non_conc_file,
                                              text='Download file', width=100, font=('san serif', 13, 'normal'),
                                              border_width=0)
        tx_curr_non_conc_df.place(x=380, y=220)

        tx_pvls_den_non_conc_lbl = ck.CTkLabel(top_window, width=200,
                                           text=f'Tx_PVLS_Den not Processed: {count_nmrs_tx_pvls_den_file_only}',
                                           font=('san serif', 13, 'normal'))
        tx_pvls_den_non_conc_lbl.place(x=5, y=270)
        tx_pvls_den_non_conc_pivot = ck.CTkButton(top_window, command=self.tx_pvls_den_non_conc_pt,
                                              text='Summary by Facility', width=100,
                                              font=('san serif', 13, 'normal'),
                                              border_width=0)
        tx_pvls_den_non_conc_pivot.place(x=230, y=270)
        tx_pvls_den_non_conc_df = ck.CTkButton(top_window, command=self.tx_pvls_den_non_conc_file,
                                           text='Download file', width=100, font=('san serif', 13, 'normal'),
                                           border_width=0)
        tx_pvls_den_non_conc_df.place(x=380, y=270)

        hts_neg_non_conc_lbl = ck.CTkLabel(top_window, width=200,
                                               text=f'NMRS HTS Neg not on NDR: {count_nmrs_hts_neg_file_only}',
                                               font=('san serif', 13, 'normal'))
        hts_neg_non_conc_lbl.place(x=5, y=320)
        hts_neg_non_conc_pivot = ck.CTkButton(top_window, command=self.hts_neg_non_conc_pt,
                                                  text='Summary by Facility', width=100,
                                                  font=('san serif', 13, 'normal'),
                                                  border_width=0)
        hts_neg_non_conc_pivot.place(x=230, y=320)
        hts_neg_non_conc_df = ck.CTkButton(top_window, command=self.hts_neg_non_conc_file,
                                               text='Download file', width=100, font=('san serif', 13, 'normal'),
                                               border_width=0)
        hts_neg_non_conc_df.place(x=380, y=320)


    def N_N_Concurrence_pt(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'NMRS-NDR Concurrence_' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.ndRITA_lt_column.to_excel(save_to + '\\' + title, sheet_name='NMRS_NDR_Pivot', index=True, engine='openpyxl')

    def hts_pos_non_conc_pt(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'hts_pos_non_conc_table' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_hts_pos_file_only_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='hts_pos_not_on_ndr_pt', index=True)

    def hts_pos_non_conc_file(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'hts_pos_non_conc_file' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_hts_pos_file_only_df.to_excel(save_to + '\\' + title, sheet_name='hts_pos_not_on_ndr_file', index=False)

    def hts_neg_non_conc_pt(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'hts_neg_non_conc_table' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_hts_neg_file_only_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='hts_neg_not_on_ndr_pt', index=True)

    def hts_neg_non_conc_file(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'hts_neg_non_conc_file' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_hts_neg_file_only_df.to_excel(save_to + '\\' + title, sheet_name='hts_neg_not_on_ndr_file', index=False)

    def tx_new_non_conc_pt(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'tx_new_non_conc_table' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_tx_new_file_only_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='tx_new_not_on_ndr_pt', index=True)

    def tx_new_non_conc_file(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'tx_new_non_conc_file' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_tx_new_file_only_df.to_excel(save_to + '\\' + title, sheet_name='tx_new_not_on_ndr_file', index=False)

    def hts_recent_non_conc_pt(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'hts_recent_non_conc_table' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.nmHTS_Recent_file_only_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='hts_recent_not_on_ndr_pt', index=True)

    def hts_recent_non_conc_file(self):
        date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
        date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
        title = 'hts_recent_non_conc_file' + date1 + '_to_' + date2 + '.xlsx'
        save_to = filedialog.askdirectory()
        self.nmHTS_Recent_file_only_df.to_excel(save_to + '\\' + title, sheet_name='hts_recent_not_on_ndr_file', index=False)

    def tx_curr_non_conc_pt(self):
        title = 'tx_curr_non_conc_table.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_tx_curr_file_only_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='tx_curr_not_on_ndr', index=True)

    def tx_curr_non_conc_file(self):
        title = 'tx_curr_non_conc_file.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_tx_curr_file_only_df.to_excel(save_to + '\\' + title, sheet_name='tx_curr_not_on_ndr', index=False)

    def tx_pvls_den_non_conc_pt(self):
        title = 'tx_pvls_den_non_conc_table.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_tx_pvls_den_file_only_pivot_summary.to_excel(save_to + '\\' + title, sheet_name='tx_pvls_den_not_on_ndr', index=True)

    def tx_pvls_den_non_conc_file(self):
        title = 'tx_pvls_den_non_conc_file.xlsx'
        save_to = filedialog.askdirectory()
        self.nmrs_tx_pvls_den_file_only_df.to_excel(save_to + '\\' + title, sheet_name='tx_pvls_den_not_on_ndr', index=False)

    def HTS_PMTCT_AHD_entry_status(self):
        selected_file = self.file_combo_box.get()
        # print(selected_file)
        try:
            # start_time = datetime.now()
            progressbar = ck.CTkProgressBar(master=self.frame_1, mode='indeterminate', width=160)
            progress_lbl = ck.CTkLabel(self.frame_1, text='Please wait....', font=('Century Gothic', 15, 'bold'),
                                       width=110)
            progress_lbl.place(x=400, y=320)
            progressbar.place(x=520, y=330)

            progressbar.start()
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            hts_linelist = pd.read_excel(selected_file, sheet_name='HTS_Linelist')
            pmtct_linelist = pd.read_excel(selected_file, sheet_name='PMTCT_Linelist')
            ahd_linelist = pd.read_excel(selected_file, sheet_name='AHD_Linelist')

            # filter selected dates
            hts_period = ((hts_linelist['VisitDate'] >= self.selected_dates()[0]) & (
                        hts_linelist['VisitDate'] <= self.selected_dates()[1]))
            pmtct_period = ((pmtct_linelist['GeneralANC_VisitDate'] >= self.selected_dates()[0]) & (
                    pmtct_linelist['GeneralANC_VisitDate'] <= self.selected_dates()[1]))
            ahd_period = ((ahd_linelist['ARTStartDate'] >= self.selected_dates()[0]) & (
                    ahd_linelist['ARTStartDate'] <= self.selected_dates()[1]))

            # filter nmrs hts neg
            filter_nmrs_hts_neg = hts_linelist.loc[hts_period & (hts_linelist['HIV_FinalResult'] == 'Negative')]
            nmrs_hts_neg_df = pd.DataFrame(filter_nmrs_hts_neg)
            nmrs_hts_neg_df_pivot = nmrs_hts_neg_df[['FacilityName', 'HIV_FinalResult']]
            nmrs_hts_neg_df_pivot = nmrs_hts_neg_df_pivot.groupby('FacilityName').count()
            nmrs_hts_neg_df_pivot.columns = ['HTS_NEG']

            # filter nmrs hts pos
            filter_nmrs_hts_pos = hts_linelist.loc[hts_period & (hts_linelist['HIV_FinalResult'] == 'Positive')]
            nmrs_hts_pos_df = pd.DataFrame(filter_nmrs_hts_pos)
            nmrs_hts_pos_df_pivot = nmrs_hts_pos_df[['FacilityName', 'HIV_FinalResult']]
            nmrs_hts_pos_df_pivot = nmrs_hts_pos_df_pivot.groupby('FacilityName').count()
            nmrs_hts_pos_df_pivot.columns = ['HTS_POS']

            hts_tst = pd.merge(nmrs_hts_neg_df_pivot, nmrs_hts_pos_df_pivot, how='outer', on='FacilityName').fillna(
                0).astype(int)

            # filter pmtct stat
            filter_PMTCT_STAT = pmtct_linelist.loc[pmtct_period]
            PMTCT_STAT_df = pd.DataFrame(filter_PMTCT_STAT)
            PMTCT_STAT_df_pivot = PMTCT_STAT_df[['FacilityName', 'Gender']]
            PMTCT_STAT_df_pivot = PMTCT_STAT_df_pivot.groupby('FacilityName').count()
            PMTCT_STAT_df_pivot.columns = ['PMTCT_STAT']

            pmtct_stat_column = pd.merge(hts_tst, PMTCT_STAT_df_pivot, how='outer', on='FacilityName').fillna(
                0).astype(int)

            # filter pmtct pos
            filter_PMTCT_POS = pmtct_linelist.loc[pmtct_period & (pmtct_linelist['ResultOfHIVTest'] == 'Positive')]
            PMTCT_POS_df = pd.DataFrame(filter_PMTCT_POS)
            PMTCT_POS_df_pivot = PMTCT_POS_df[['FacilityName', 'Gender']]
            PMTCT_POS_df_pivot = PMTCT_POS_df_pivot.groupby('FacilityName').count()
            PMTCT_POS_df_pivot.columns = ['PMTCT_POS']

            pmtct_pos_column = pmtct_stat_column.join(PMTCT_POS_df_pivot).fillna(0).astype(int)

            # filter pmtct art
            filter_PMTCT_ART = pmtct_linelist.loc[pmtct_period & (pmtct_linelist['PEPFAR_Number(IfOnART)'].notnull())]
            PMTCT_ART_df = pd.DataFrame(filter_PMTCT_ART)
            PMTCT_ART_df_pivot = PMTCT_ART_df[['FacilityName', 'Gender']]
            PMTCT_ART_df_pivot = PMTCT_ART_df_pivot.groupby('FacilityName').count()
            PMTCT_ART_df_pivot.columns = ['PMTCT_ART']

            pmtct_art_column = pmtct_pos_column.join(PMTCT_ART_df_pivot).fillna(0).astype(int)

            # filter ahd entry status
            filter_ahd_entry_status = ahd_linelist.loc[ahd_period]
            ahd_status_df = pd.DataFrame(filter_ahd_entry_status)
            ahd_status_df_pivot = ahd_status_df[['FacilityName', 'ARTStartDate']]
            ahd_status_df_pivot = ahd_status_df_pivot.groupby('FacilityName').count()
            ahd_status_df_pivot.columns = ['AHD_Entry']

            ahd_column = pd.merge(pmtct_art_column, ahd_status_df_pivot, how='outer', on='FacilityName').fillna(0).astype(int)

            # filter HTS Recent
            filter_HTS_Recent = hts_linelist.loc[hts_period & (hts_linelist['HIVRecencyTestName'] == 'Asante')]
            HTS_Recent_df = pd.DataFrame(filter_HTS_Recent)
            HTS_Recent_df_pivot = HTS_Recent_df[['FacilityName', 'HIVRecencyTestName']]
            HTS_Recent_df_pivot = HTS_Recent_df_pivot.groupby('FacilityName').count()
            HTS_Recent_df_pivot.columns = ['HTS_Recent']
            # print('nmRTRI_Recent_df_pivot:\n', nmRTRI_Recent_df_pivot)

            HTS_Recent_column = ahd_column.join(HTS_Recent_df_pivot).fillna(0).astype(int)

            # filter RTRI Recent
            filter_RTRI_Recent = hts_linelist.loc[hts_period & (hts_linelist['RecencyInterpretation'] == 'Recent')]
            RTRI_Recent_df = pd.DataFrame(filter_RTRI_Recent)
            RTRI_Recent_df_pivot = RTRI_Recent_df[['FacilityName', 'RecencyInterpretation']]
            RTRI_Recent_df_pivot = RTRI_Recent_df_pivot.groupby('FacilityName').count()
            RTRI_Recent_df_pivot.columns = ['RTRI_Recent']
            # print('nmRTRI_Recent_df_pivot:\n', nmRTRI_Recent_df_pivot)

            RTRI_Recent_column = HTS_Recent_column.join(RTRI_Recent_df_pivot).fillna(0).astype(int)

            # print('nmRITA_Recent_column:\n', nmRITA_Recent_column)

            progress_lbl.destroy()
            progressbar.destroy()
            date1 = self.selected_dates()[0].strftime("%Y-%m-%d")
            date2 = self.selected_dates()[1].strftime("%Y-%m-%d")
            title = 'HTS_PMTCT_AHD_Status_' + date1 + '_to_' + date2 + '.xlsx'
            save_to = filedialog.askdirectory()
            RTRI_Recent_column.to_excel(save_to + '\\' + title, sheet_name='Status_Pivot', index=True, engine='openpyxl')

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            progress_lbl.destroy()
            progressbar.destroy()
            return

    def aggregate_reports(self):
        width = 500
        height = 300
        x = (self.winfo_screenwidth() // 2 - (width // 2))
        y = (self.winfo_screenheight() // 2 - (height // 2))
        top_window = ck.CTkToplevel(None)
        top_window.geometry('{}x{}+{}+{}'.format(width, height, x, y))
        top_window.title('Aggregate Data Reports')
        top_window.wm_transient(self)

        tx_new_pivot = ck.CTkButton(top_window, width=180, command=lambda: Thread(target=self.tx_new_report).start(),
                                             text='Tx_New_report', font=('san serif', 13, 'normal'))
        tx_new_pivot.place(x=15, y=20)

        hts_pos_pivot = ck.CTkButton(top_window, command=lambda: Thread(target=self.hts_pos_report).start(),
                                              text='HTS_Pos_report', width=180, font=('san serif', 13, 'normal'))
        hts_pos_pivot.place(x=15, y=70)

        pmtct_pos_pivot = ck.CTkButton(top_window, width=180, command=lambda: Thread(target=self.pmtct_pos_report).start(),
                                       text='PMTCT_Pos_report', font=('san serif', 13, 'normal'))
        pmtct_pos_pivot.place(x=15, y=120)

        ipt_start_completion_pivot = ck.CTkButton(top_window, command=lambda: Thread(target=self.ipt_report).start(),
                                          text='IPT_report', width=180, font=('san serif', 13, 'normal'))

        ipt_start_completion_pivot.place(x=15, y=170)

        hts_tst_pivot = ck.CTkButton(top_window, command=lambda: Thread(target=self.hts_report).start(),
                                                  text='HTS_TST_report', width=180, font=('san serif', 13, 'normal'))

        hts_tst_pivot.place(x=15, y=220)

        ahd_pivot = ck.CTkButton(top_window, command=lambda: Thread(target=self.ahd_report).start(),
                                     text='AHD_report', width=180, font=('san serif', 13, 'normal'))

        ahd_pivot.place(x=250, y=20)

        pmtct_pivot = ck.CTkButton(top_window, command=lambda: Thread(target=self.pmtct_report).start(),
                                     text='PMTCT_report', width=180, font=('san serif', 13, 'normal'))

        pmtct_pivot.place(x=250, y=70)

        eid_pivot = ck.CTkButton(top_window, command=lambda: Thread(target=self.eid_report).start(),
                                   text='EID_report', width=180, font=('san serif', 13, 'normal'))

        eid_pivot.place(x=250, y=120)

        hei_pivot = ck.CTkButton(top_window, command=lambda: Thread(target=self.hei_report).start(),
                                 text='HEI_report', width=180, font=('san serif', 13, 'normal'))

        hei_pivot.place(x=250, y=170)

        tx_curr_pivot = ck.CTkButton(top_window, command=lambda: Thread(target=self.tx_curr_report).start(),
                                 text='Tx_Curr_report', width=180, font=('san serif', 13, 'normal'))

        tx_curr_pivot.place(x=250, y=220)

    #generate tx_new entry rate by age group
    def tx_new_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist', 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            treatment_linelist = pd.read_excel(selected_file, sheet_name='Treatment_Linelist')

            #filter ARTStartDate months to analyse
            llst_period = ((treatment_linelist['ARTStartDate'] >= self.selected_dates()[0]) & (
                    treatment_linelist['ARTStartDate'] <= self.selected_dates()[1]))

            filter_data = treatment_linelist.loc[llst_period & treatment_linelist['TI'].isnull()]
            data = pd.DataFrame(filter_data)

            # Define all age groups
            all_age_groups = ["0<1", "1-4", "5-9", "10-14", "15-19", "20-24", "25-29", "30-34", "35-39", "40-44",
                              "45-49", "50+"]
            # Define age groups
            age_groups = {
                "0<1": {"Male": 0, "Female": 0},
                "1-4": {"Male": 0, "Female": 0},
                "5-9": {"Male": 0, "Female": 0},
                "10-14": {"Male": 0, "Female": 0},
                "15-19": {"Male": 0, "Female": 0},
                "20-24": {"Male": 0, "Female": 0},
                "25-29": {"Male": 0, "Female": 0},
                "30-34": {"Male": 0, "Female": 0},
                "35-39": {"Male": 0, "Female": 0},
                "40-44": {"Male": 0, "Female": 0},
                "45-49": {"Male": 0, "Female": 0},
                "50+": {"Male": 0, "Female": 0}
            }

            # Extract month from the ARTStartDate column
            data['Month'] = pd.DatetimeIndex(data['ARTStartDate']).month_name()

            # Initialize a list to store data for each row
            rows = []

            # Iterate over each row of data
            for index, row in data.iterrows():
                month = row['Month']
                category = row['FacilityName']

                age = row['AgeAtStartofART']
                gender = row['Sex']

                # Find the corresponding age group
                if age < 1:
                    age_group = "0<1"
                elif 1 <= age <= 4:
                    age_group = "1-4"
                elif 5 <= age <= 9:
                    age_group = "5-9"
                elif 10 <= age <= 14:
                    age_group = "10-14"
                elif 15 <= age <= 19:
                    age_group = "15-19"
                elif 20 <= age <= 24:
                    age_group = "20-24"
                elif 25 <= age <= 29:
                    age_group = "25-29"
                elif 30 <= age <= 34:
                    age_group = "30-34"
                elif 35 <= age <= 39:
                    age_group = "35-39"
                elif 40 <= age <= 44:
                    age_group = "40-44"
                elif 45 <= age <= 49:
                    age_group = "45-49"
                else:
                    age_group = "50+"

                # Append the data for the row
                rows.append([month, category, age_group, gender])

            # Create a DataFrame from the rows
            df = pd.DataFrame(rows, columns=['Month', 'FacilityName', 'Age_Group', 'Sex'])

            # Create a new DataFrame with all possible combinations of 'Facility', 'Age Group', and 'Gender'
            all_combinations = pd.MultiIndex.from_product([data['Month'].unique(), data['FacilityName'].unique(), all_age_groups],
                names=['Month','FacilityName', 'Age_Group'])

            df_all_combinations = pd.DataFrame(index=all_combinations).reset_index()

            # Merge the new DataFrame with the original data
            df_merged = pd.merge(df_all_combinations, df, on=['Month', 'FacilityName', 'Age_Group'], how='left').fillna(0)

            # Pivot the DataFrame to get counts for each age group and gender
            df_pivot = df_merged.groupby(['Month', 'FacilityName', 'Age_Group', 'Sex']).size().unstack(
                fill_value=0).reset_index()

            # Rename the columns
            df_pivot.columns.name = None

            # Define the order of months
            month_order = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September',
                           'October', 'November', 'December']

            # Define the order of age groups
            age_group_order = ["0<1", "1-4", "5-9", "10-14", "15-19", "20-24", "25-29", "30-34", "35-39", "40-44",
                               "45-49", "50+"]

            # Convert 'Month' column to categorical with ordered categories
            df_pivot['Month'] = pd.Categorical(df_pivot['Month'], categories=month_order, ordered=True)

            # Convert 'Age Group' column to categorical with ordered categories
            df_pivot['Age_Group'] = pd.Categorical(df_pivot['Age_Group'], categories=age_group_order, ordered=True)

            # Sort the DataFrame based on 'Month', 'Facility', and 'Age Group'
            sorted_data = df_pivot.sort_values(by=['Month', 'FacilityName', 'Age_Group'])
            #print(sorted_data.columns)

            #delete column '0'
            tx_new_aggregate_data = sorted_data.drop(columns=[0])

            # Export the DataFrame to excel file
            title = 'tx_new_aggregate_data' + '.xlsx'
            save_to = filedialog.askdirectory()
            tx_new_aggregate_data.to_excel(save_to + '\\' + title, sheet_name='aggregate_data', index=False)
        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return

    # generate tx_curr entry rate by age group
    def tx_curr_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist',
                                 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            treatment_linelist = pd.read_excel(selected_file, sheet_name='Treatment_Linelist')



            filter_data = treatment_linelist.loc[treatment_linelist['CurrentARTStatus_28Days'] == 'Active']
            data = pd.DataFrame(filter_data)

            # Define all age groups
            all_age_groups = ["0<1", "1-4", "5-9", "10-14", "15-19", "20-24", "25-29", "30-34", "35-39", "40-44",
                              "45-49", "50+"]
            # Define age groups
            age_groups = {
                "0<1": {"Male": 0, "Female": 0},
                "1-4": {"Male": 0, "Female": 0},
                "5-9": {"Male": 0, "Female": 0},
                "10-14": {"Male": 0, "Female": 0},
                "15-19": {"Male": 0, "Female": 0},
                "20-24": {"Male": 0, "Female": 0},
                "25-29": {"Male": 0, "Female": 0},
                "30-34": {"Male": 0, "Female": 0},
                "35-39": {"Male": 0, "Female": 0},
                "40-44": {"Male": 0, "Female": 0},
                "45-49": {"Male": 0, "Female": 0},
                "50+": {"Male": 0, "Female": 0}
            }

            # Initialize a list to store data for each row
            rows = []

            # Iterate over each row of data
            for index, row in data.iterrows():
                category = row['FacilityName']

                age = row['CurrentAge']
                gender = row['Sex']

                # Find the corresponding age group
                if age < 1:
                    age_group = "0<1"
                elif 1 <= age <= 4:
                    age_group = "1-4"
                elif 5 <= age <= 9:
                    age_group = "5-9"
                elif 10 <= age <= 14:
                    age_group = "10-14"
                elif 15 <= age <= 19:
                    age_group = "15-19"
                elif 20 <= age <= 24:
                    age_group = "20-24"
                elif 25 <= age <= 29:
                    age_group = "25-29"
                elif 30 <= age <= 34:
                    age_group = "30-34"
                elif 35 <= age <= 39:
                    age_group = "35-39"
                elif 40 <= age <= 44:
                    age_group = "40-44"
                elif 45 <= age <= 49:
                    age_group = "45-49"
                else:
                    age_group = "50+"

                # Append the data for the row
                rows.append([category, age_group, gender])

            # Create a DataFrame from the rows
            df = pd.DataFrame(rows, columns=['FacilityName', 'Age_Group', 'Sex'])

            # Create a new DataFrame with all possible combinations of 'Facility', 'Age Group', and 'Gender'
            all_combinations = pd.MultiIndex.from_product(
                [data['FacilityName'].unique(), all_age_groups], names=['FacilityName', 'Age_Group'])

            df_all_combinations = pd.DataFrame(index=all_combinations).reset_index()

            # Merge the new DataFrame with the original data
            df_merged = pd.merge(df_all_combinations, df, on=['FacilityName', 'Age_Group'], how='left').fillna(0)

            # Pivot the DataFrame to get counts for each age group and gender
            df_pivot = df_merged.groupby(['FacilityName', 'Age_Group', 'Sex']).size().unstack(
                fill_value=0).reset_index()

            # Rename the columns
            df_pivot.columns.name = None

            # Define the order of age groups
            age_group_order = ["0<1", "1-4", "5-9", "10-14", "15-19", "20-24", "25-29", "30-34", "35-39", "40-44",
                               "45-49", "50+"]

            # Convert 'Age Group' column to categorical with ordered categories
            df_pivot['Age_Group'] = pd.Categorical(df_pivot['Age_Group'], categories=age_group_order, ordered=True)

            # Sort the DataFrame based on 'Month', 'Facility', and 'Age Group'
            sorted_data = df_pivot.sort_values(by=['FacilityName', 'Age_Group'])
            # print(sorted_data.columns)

            # delete column '0'
            tx_new_aggregate_data = sorted_data.drop(columns=[0])

            # Export the DataFrame to excel file
            title = 'tx_curr_aggregate_data' + '.xlsx'
            save_to = filedialog.askdirectory()
            tx_new_aggregate_data.to_excel(save_to + '\\' + title, sheet_name='aggregate_data', index=False)
        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return

    # generate hts_pos entry rate by age group
    def hts_pos_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist', 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            hts_linelist = pd.read_excel(selected_file, sheet_name='HTS_Linelist')

            # filter HIVScreeningTestDate months to analyse
            llst_period = ((hts_linelist['HIVScreeningTestDate'] >= self.selected_dates()[0]) & (
                    hts_linelist['HIVScreeningTestDate'] <= self.selected_dates()[1]))

            filter_data = hts_linelist.loc[llst_period & (hts_linelist['HIV_FinalResult'] == 'Positive')]
            data = pd.DataFrame(filter_data)

            # Define all age groups
            all_age_groups = ["0<1", "1-4", "5-9", "10-14", "15-19", "20-24", "25-29", "30-34", "35-39",
                              "40-44", "45-49", "50+"]
            # Define age groups
            age_groups = {
                "0<1": {"Male": 0, "Female": 0},
                "1-4": {"Male": 0, "Female": 0},
                "5-9": {"Male": 0, "Female": 0},
                "10-14": {"Male": 0, "Female": 0},
                "15-19": {"Male": 0, "Female": 0},
                "20-24": {"Male": 0, "Female": 0},
                "25-29": {"Male": 0, "Female": 0},
                "30-34": {"Male": 0, "Female": 0},
                "35-39": {"Male": 0, "Female": 0},
                "40-44": {"Male": 0, "Female": 0},
                "45-49": {"Male": 0, "Female": 0},
                "50+": {"Male": 0, "Female": 0}
            }

            # Extract month from the HIVScreeningTestDate column
            data['Month'] = pd.DatetimeIndex(data['HIVScreeningTestDate']).month_name()

            # Initialize a list to store data for each row
            rows = []

            # Iterate over each row of data
            for index, row in data.iterrows():
                month = row['Month']
                category = row['FacilityName']

                age = row['CurrentAge']
                gender = row['Sex']

                # Find the corresponding age group
                if age < 1:
                    age_group = "0<1"
                elif 1 <= age <= 4:
                    age_group = "1-4"
                elif 5 <= age <= 9:
                    age_group = "5-9"
                elif 10 <= age <= 14:
                    age_group = "10-14"
                elif 15 <= age <= 19:
                    age_group = "15-19"
                elif 20 <= age <= 24:
                    age_group = "20-24"
                elif 25 <= age <= 29:
                    age_group = "25-29"
                elif 30 <= age <= 34:
                    age_group = "30-34"
                elif 35 <= age <= 39:
                    age_group = "35-39"
                elif 40 <= age <= 44:
                    age_group = "40-44"
                elif 45 <= age <= 49:
                    age_group = "45-49"
                else:
                    age_group = "50+"

                # Append the data for the row
                rows.append([month, category, age_group, gender])

            # Create a DataFrame from the rows
            df = pd.DataFrame(rows, columns=['Month', 'FacilityName', 'Age_Group', 'Sex'])

            # Create a new DataFrame with all possible combinations of 'Facility', 'Age Group', and 'Gender'
            all_combinations = pd.MultiIndex.from_product(
                [data['Month'].unique(), data['FacilityName'].unique(), all_age_groups],
                names=['Month', 'FacilityName', 'Age_Group'])

            df_all_combinations = pd.DataFrame(index=all_combinations).reset_index()

            # Merge the new DataFrame with the original data
            df_merged = pd.merge(df_all_combinations, df, on=['Month', 'FacilityName', 'Age_Group'],
                                 how='left').fillna(0)

            # Pivot the DataFrame to get counts for each age group and gender
            df_pivot = df_merged.groupby(['Month', 'FacilityName', 'Age_Group', 'Sex']).size().unstack(
                fill_value=0).reset_index()

            # Rename the columns
            df_pivot.columns.name = None

            # Define the order of months
            month_order = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
                           'September', 'October', 'November', 'December']

            # Define the order of age groups
            age_group_order = ["0<1", "1-4", "5-9", "10-14", "15-19", "20-24", "25-29", "30-34", "35-39",
                               "40-44", "45-49", "50+"]

            # Convert 'Month' column to categorical with ordered categories
            df_pivot['Month'] = pd.Categorical(df_pivot['Month'], categories=month_order, ordered=True)

            # Convert 'Age Group' column to categorical with ordered categories
            df_pivot['Age_Group'] = pd.Categorical(df_pivot['Age_Group'], categories=age_group_order, ordered=True)

            # Sort the DataFrame based on 'Month', 'Facility', and 'Age Group'
            sorted_data = df_pivot.sort_values(by=['Month', 'FacilityName', 'Age_Group'])
            # print(sorted_data.columns)

            # delete column '0'
            hts_pos_aggregate_data = sorted_data.drop(columns=[0])

            # Export the DataFrame to excel file
            title = 'hts_pos_aggregate_data' + '.xlsx'
            save_to = filedialog.askdirectory()
            hts_pos_aggregate_data.to_excel(save_to + '\\' + title, sheet_name='aggregate_data', index=False)

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return

    # generate pmtct_pos entry rate by age group
    def pmtct_pos_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist', 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            pmtct_linelist = pd.read_excel(selected_file, sheet_name='PMTCT_Linelist')

            # filter PMTCT_HTS_Date months to analyse
            llst_period = ((pmtct_linelist['PMTCT_HTS_Date'] >= self.selected_dates()[0]) & (
                    pmtct_linelist['PMTCT_HTS_Date'] <= self.selected_dates()[1]))

            filter_data = pmtct_linelist.loc[llst_period & ((pmtct_linelist['ResultOfHIVTest'] == 'Positive')
                                                            & (pmtct_linelist['Previously_Known_HIV_Status'] == 'No'))]
            data = pd.DataFrame(filter_data)

            # Define all age groups
            all_age_groups = ["0<1", "1-4", "5-9", "10-14", "15-19", "20-24", "25-29", "30-34", "35-39",
                              "40-44", "45-49", "50+"]
            # Define age groups
            age_groups = {"0<1": 0, "1-4": 0, "5-9": 0, "10-14": 0, "15-19": 0, "20-24": 0, "25-29": 0, "30-34": 0,
                "35-39": 0, "40-44": 0, "45-49": 0, "50+": 0}

            # Extract month from the PMTCT_HTS_Date column
            data['Month'] = pd.DatetimeIndex(data['PMTCT_HTS_Date']).month_name()

            # Initialize a list to store data for each row
            rows = []

            # Iterate over each row of data
            for index, row in data.iterrows():
                month = row['Month']
                category = row['FacilityName']

                age = row['CurrentAge']
                gender = row['Gender']

                # Find the corresponding age group
                if age < 1:
                    age_group = "0<1"
                elif 1 <= age <= 4:
                    age_group = "1-4"
                elif 5 <= age <= 9:
                    age_group = "5-9"
                elif 10 <= age <= 14:
                    age_group = "10-14"
                elif 15 <= age <= 19:
                    age_group = "15-19"
                elif 20 <= age <= 24:
                    age_group = "20-24"
                elif 25 <= age <= 29:
                    age_group = "25-29"
                elif 30 <= age <= 34:
                    age_group = "30-34"
                elif 35 <= age <= 39:
                    age_group = "35-39"
                elif 40 <= age <= 44:
                    age_group = "40-44"
                elif 45 <= age <= 49:
                    age_group = "45-49"
                else:
                    age_group = "50+"

                # Append the data for the row
                rows.append([month, category, age_group, gender])

            # Create a DataFrame from the rows
            df = pd.DataFrame(rows, columns=['Month', 'FacilityName', 'Age_Group', 'Gender'])

            # Create a new DataFrame with all possible combinations of 'Facility', 'Age Group', and 'Gender'
            all_combinations = pd.MultiIndex.from_product(
                [data['Month'].unique(), data['FacilityName'].unique(), all_age_groups],
                names=['Month', 'FacilityName', 'Age_Group'])

            df_all_combinations = pd.DataFrame(index=all_combinations).reset_index()

            # Merge the new DataFrame with the original data
            df_merged = pd.merge(df_all_combinations, df, on=['Month', 'FacilityName', 'Age_Group'],
                                 how='left').fillna(0)

            # Pivot the DataFrame to get counts for each age group and gender
            df_pivot = df_merged.groupby(['Month', 'FacilityName', 'Age_Group', 'Gender']).size().unstack(
                fill_value=0).reset_index()

            # Rename the columns
            df_pivot.columns.name = None

            # Define the order of months
            month_order = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
                           'September', 'October', 'November', 'December']

            # Define the order of age groups
            age_group_order = ["0<1", "1-4", "5-9", "10-14", "15-19", "20-24", "25-29", "30-34", "35-39",
                               "40-44", "45-49", "50+"]

            # Convert 'Month' column to categorical with ordered categories
            df_pivot['Month'] = pd.Categorical(df_pivot['Month'], categories=month_order, ordered=True)

            # Convert 'Age Group' column to categorical with ordered categories
            df_pivot['Age_Group'] = pd.Categorical(df_pivot['Age_Group'], categories=age_group_order, ordered=True)

            # Sort the DataFrame based on 'Month', 'Facility', and 'Age Group'
            sorted_data = df_pivot.sort_values(by=['Month', 'FacilityName', 'Age_Group'])
            # print(sorted_data.columns)

            # delete column '0'
            pmtct_pos_aggregate_data = sorted_data.drop(columns=[0])

            # Export the DataFrame to excel file
            title = 'pmtct_pos_aggregate_data' + '.xlsx'
            save_to = filedialog.askdirectory()
            pmtct_pos_aggregate_data.to_excel(save_to + '\\' + title, sheet_name='aggregate_data', index=False)

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return

    # generate ipt entry rate by age group
    def ipt_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist', 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            ipt_linelist = pd.read_excel(selected_file, sheet_name='Treatment_Linelist')

            # filter selected dates
            period = ((ipt_linelist['Date_IPT_start'] >= self.selected_dates()[0]) & (
                        ipt_linelist['Date_IPT_start'] <= self.selected_dates()[1]))

            # filter IPT start
            filter_IPT_Start = ipt_linelist.loc[period]
            IPT_Start_df = pd.DataFrame(filter_IPT_Start)

            # Extract month from the Date_IPT_start column
            IPT_Start_df['Month'] = pd.DatetimeIndex(IPT_Start_df['Date_IPT_start']).month_name()

            # IPT_Start_df.Month = (datetime.strptime(IPT_Start_df.Month, format='%d-%B'))

            IPT_Start_df_pivot = IPT_Start_df[['Month', 'FacilityName', 'Pepid_datim']]
            # print(IPT_Start_df_pivot)
            IPT_Start_df_pivot = IPT_Start_df_pivot.groupby(['Month', 'FacilityName']).count()
            IPT_Start_df_pivot.columns = ['IPT_Start']

            filter_complete_IPT = IPT_Start_df.loc[((IPT_Start_df['Outcome_of_IPT'] == 'IPT Completed') &
                            ((IPT_Start_df['Date_IPT_start'] + pd.DateOffset(months=3)) <= IPT_Start_df['Date_of_Outcome']))]
            Complete_IPT_df = pd.DataFrame(filter_complete_IPT)
            Complete_IPT_df_pivot = Complete_IPT_df[['Month', 'FacilityName', 'Pepid_datim']]

            Complete_IPT_df_pivot = Complete_IPT_df_pivot.groupby(['Month', 'FacilityName']).count()
            Complete_IPT_df_pivot.columns = ['IPT_Completed']

            IPT_Start_Complete = IPT_Start_df_pivot.join(Complete_IPT_df_pivot).fillna(0).astype(int)

            # Export the DataFrame to excel file
            title = 'ipt_start_completion_data' + '.xlsx'
            save_to = filedialog.askdirectory()
            IPT_Start_Complete.to_excel(save_to + '\\' + title, sheet_name='ipt_completion_data', index=True, merge_cells=False)

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return

    # generate ipt entry rate by age group
    def hts_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist', 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            hts_linelist = pd.read_excel(selected_file, sheet_name='HTS_Linelist')

            # filter selected dates
            period = ((hts_linelist['HIVScreeningTestDate'] >= self.selected_dates()[0]) & (
                    hts_linelist['HIVScreeningTestDate'] <= self.selected_dates()[1]))

            # filter hts test negative
            hts_test_neg = hts_linelist.loc[period & (hts_linelist['HIV_FinalResult'] == 'Negative')]
            hts_test_neg_df = pd.DataFrame(hts_test_neg)

            # Extract month from the HIVScreeningTestDate column
            hts_test_neg_df['Month'] = pd.DatetimeIndex(hts_test_neg_df['HIVScreeningTestDate']).month_name()

            hts_test_neg_df_pivot = hts_test_neg_df[['Month', 'FacilityName', 'HIV_FinalResult']]

            hts_test_neg_df_pivot = hts_test_neg_df_pivot.groupby(['Month', 'FacilityName']).count()
            hts_test_neg_df_pivot.columns = ['HTS_Neg']

            # filter hts test positive
            hts_test_pos = hts_linelist.loc[period & (hts_linelist['HIV_FinalResult'] == 'Positive')]
            hts_test_pos_df = pd.DataFrame(hts_test_pos)

            # Extract month from the HIVScreeningTestDate column
            hts_test_pos_df['Month'] = pd.DatetimeIndex(hts_test_pos_df['HIVScreeningTestDate']).month_name()
            hts_test_pos_df_pivot = hts_test_pos_df[['Month', 'FacilityName', 'HIV_FinalResult']]

            hts_test_pos_df_pivot = hts_test_pos_df_pivot.groupby(['Month', 'FacilityName']).count()
            hts_test_pos_df_pivot.columns = ['HTS_Pos']

            # HTS_TST = hts_test_neg_df_pivot.join(hts_test_pos_df_pivot).fillna(0).astype(int)
            HTS_TST = pd.merge(hts_test_neg_df_pivot, hts_test_pos_df_pivot, how='outer', on=['Month', 'FacilityName'], sort=True).fillna(0).astype(int)

            # filter hts recent
            hts_test_recent = hts_linelist.loc[period & (hts_linelist['RecencyInterpretation'] == 'Recent')]
            hts_test_recent_df = pd.DataFrame(hts_test_recent)

            # Extract month from the HIVScreeningTestDate column
            hts_test_recent_df['Month'] = pd.DatetimeIndex(hts_test_recent_df['HIVScreeningTestDate']).month_name()
            hts_test_recent_df_pivot = hts_test_recent_df[['Month', 'FacilityName', 'RecencyInterpretation']]

            hts_test_recent_df_pivot = hts_test_recent_df_pivot.groupby(['Month', 'FacilityName']).count()
            hts_test_recent_df_pivot.columns = ['HTS_R']

            HTS_Recent = HTS_TST.join(hts_test_recent_df_pivot).fillna(0).astype(int)

            # filter hts longterm
            hts_test_longterm = hts_linelist.loc[period & (hts_linelist['RecencyInterpretation'] == 'Long Term')]
            hts_test_longterm_df = pd.DataFrame(hts_test_longterm)

            # Extract month from the HIVScreeningTestDate column
            hts_test_longterm_df['Month'] = pd.DatetimeIndex(hts_test_longterm_df['HIVScreeningTestDate']).month_name()
            hts_test_longterm_df_pivot = hts_test_longterm_df[['Month', 'FacilityName', 'RecencyInterpretation']]

            hts_test_longterm_df_pivot = hts_test_longterm_df_pivot.groupby(['Month', 'FacilityName']).count()
            hts_test_longterm_df_pivot.columns = ['HTS_LT']

            HTS_LT = HTS_Recent.join(hts_test_longterm_df_pivot).fillna(0).astype(int)

            # Export the DataFrame to excel file
            title = 'HTS_TST_RECENCY_Report' + '.xlsx'
            save_to = filedialog.askdirectory()
            HTS_LT.to_excel(save_to + '\\' + title, sheet_name='HTS_Report', index=True, merge_cells=False)

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return

    # generate ipt entry rate by age group
    def ahd_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist', 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            ahd_linelist = pd.read_excel(selected_file, sheet_name='AHD_Linelist')
            tx_new_llst = pd.read_excel(selected_file, sheet_name='Treatment_Linelist')

            # filter selected dates
            period = ((ahd_linelist['Date_of_CD4_LFA_Result'] >= self.selected_dates()[0]) & (
                    ahd_linelist['Date_of_CD4_LFA_Result'] <= self.selected_dates()[1]))
            tx_new_period = ((tx_new_llst['ARTStartDate'] >= self.selected_dates()[0]) & (
                    tx_new_llst['ARTStartDate'] <= self.selected_dates()[1]))

            # filter Date_Enrolled
            date_enrolled = ahd_linelist.loc[period & (ahd_linelist['Date_of_CD4_LFA_Result'].notnull())]
            date_enrolled_df = pd.DataFrame(date_enrolled)

            # Extract month from the Date_Enrolled column
            date_enrolled_df['Month'] = pd.DatetimeIndex(date_enrolled_df['Date_of_CD4_LFA_Result']).month_name()

            date_enrolled_df_pivot = date_enrolled_df[['Month', 'FacilityName', 'Pepid_datim']]
            # print(CD4_LFA_Result)
            date_enrolled_df_pivot = date_enrolled_df_pivot.groupby(['Month', 'FacilityName']).count()
            date_enrolled_df_pivot.columns = ['CD4_Test']

            #filter cd4 results > 200
            cda_gt_200 = date_enrolled_df.loc[period & (date_enrolled_df['CD4_LFA_Result'] == '>200')]

            cda_gt_200_df = pd.DataFrame(cda_gt_200)
            cda_gt_200_df_pivot = cda_gt_200_df[['Month', 'FacilityName', 'Pepid_datim']]

            cda_gt_200_df_pivot = cda_gt_200_df_pivot.groupby(['Month', 'FacilityName']).count()
            cda_gt_200_df_pivot.columns = ['CD4>200']

            cd4_result_gt_200 = date_enrolled_df_pivot.join(cda_gt_200_df_pivot).fillna(0).astype(int)

            #filter cd4 results < 200
            cda_lt_200 = date_enrolled_df.loc[period & (date_enrolled_df['CD4_LFA_Result'] == '<200')]

            cda_lt_200_df = pd.DataFrame(cda_lt_200)
            cda_lt_200_df_pivot = cda_lt_200_df[['Month', 'FacilityName', 'Pepid_datim']]

            cda_lt_200_df_pivot = cda_lt_200_df_pivot.groupby(['Month', 'FacilityName']).count()
            cda_lt_200_df_pivot.columns = ['CD4<200']

            cd4_result_lt_200 = cd4_result_gt_200.join(cda_lt_200_df_pivot).fillna(0).astype(int)

            #filter cd4 results < 200 with TB_LF_LAM test done
            cda_lt_200_lflam = date_enrolled_df.loc[period & (date_enrolled_df['CD4_LFA_Result'] == '<200')
                                                & (date_enrolled_df['TB_LF_LAM_Result'].notnull())]

            cda_lt_200_lflam_df = pd.DataFrame(cda_lt_200_lflam)
            cda_lt_200_lflam_df_pivot = cda_lt_200_lflam_df[['Month', 'FacilityName', 'Pepid_datim']]

            cda_lt_200_lflam_df_pivot = cda_lt_200_lflam_df_pivot.groupby(['Month', 'FacilityName']).count()
            cda_lt_200_lflam_df_pivot.columns = ['CD4<200_LFLAM_Test']

            cd4_lt_200_lflam_col = cd4_result_lt_200.join(cda_lt_200_lflam_df_pivot).fillna(0).astype(int)

            # filter cd4 results < 200 with TB_LF_LAM test and positive
            cda_lt_200_positive_lflam = date_enrolled_df.loc[period & (date_enrolled_df['CD4_LFA_Result'] == '<200')
                                                    & (date_enrolled_df['TB_LF_LAM_Result'] == 'Positive')]

            cda_lt_200_positive_lflam_df = pd.DataFrame(cda_lt_200_positive_lflam)
            cda_lt_200_positive_lflam_df_pivot = cda_lt_200_positive_lflam_df[['Month', 'FacilityName', 'Pepid_datim']]

            cda_lt_200_positive_lflam_df_pivot = cda_lt_200_positive_lflam_df_pivot.groupby(['Month', 'FacilityName']).count()
            cda_lt_200_positive_lflam_df_pivot.columns = ['CD4<200_Positive_LFLAM']

            cd4_lt_200_pos_lflam = cd4_lt_200_lflam_col.join(cda_lt_200_positive_lflam_df_pivot).fillna(0).astype(int)

            #filter cd4 < 200 with Serology_For_CrAg (Serology_For_CrAg_Result) test done
            cda_lt_200_CrAg = date_enrolled_df.loc[period & (date_enrolled_df['CD4_LFA_Result'] == '<200')
                                                & (date_enrolled_df['Serology_For_CrAg_Result'].notnull())]

            cda_lt_200_CrAg_df = pd.DataFrame(cda_lt_200_CrAg)
            cda_lt_200_CrAg_df_pivot = cda_lt_200_CrAg_df[['Month', 'FacilityName', 'Pepid_datim']]

            cda_lt_200_CrAg_df_pivot = cda_lt_200_CrAg_df_pivot.groupby(['Month', 'FacilityName']).count()
            cda_lt_200_CrAg_df_pivot.columns = ['CD4<200_CrAg_Test']

            cd4_lt_200_CrAg_col = cd4_lt_200_pos_lflam.join(cda_lt_200_CrAg_df_pivot).fillna(0).astype(int)

            # filter cd4 < 200 with Positive Serology_For_CrAg (Serology_For_CrAg_Result) test
            cda_lt_200_positive_CrAg = date_enrolled_df.loc[period & (date_enrolled_df['CD4_LFA_Result'] == '<200')
                                                   & (date_enrolled_df['Serology_For_CrAg_Result'] == 'Positive')]

            cda_lt_200_positive_CrAg_df = pd.DataFrame(cda_lt_200_positive_CrAg)
            cda_lt_200_positive_CrAg_df_pivot = cda_lt_200_positive_CrAg_df[['Month', 'FacilityName', 'Pepid_datim']]

            cda_lt_200_positive_CrAg_df_pivot = cda_lt_200_positive_CrAg_df_pivot.groupby(['Month', 'FacilityName']).count()
            cda_lt_200_positive_CrAg_df_pivot.columns = ['CD4<200_Positive_CrAg']

            cd4_lt_200_pos_CrAg = cd4_lt_200_CrAg_col.join(cda_lt_200_positive_CrAg_df_pivot).fillna(0).astype(int)

            # filter cd4 < 200 with Positive Serology_For_CrAg (Serology_For_CrAg_Result) test with CSF_For_CrAg_Result
            cda_lt_200_CrAg_csf = date_enrolled_df.loc[period & (date_enrolled_df['CD4_LFA_Result'] == '<200')
                                                            & (date_enrolled_df['Serology_For_CrAg_Result'] == 'Positive')
                                                            & (date_enrolled_df['CSF_For_CrAg_Result'].notnull())]

            cda_lt_200_CrAg_csf_df = pd.DataFrame(cda_lt_200_CrAg_csf)
            cda_lt_200_CrAg_csf_df_pivot = cda_lt_200_CrAg_csf_df[['Month', 'FacilityName', 'Pepid_datim']]

            cda_lt_200_CrAg_csf_df_pivot = cda_lt_200_CrAg_csf_df_pivot.groupby(['Month', 'FacilityName']).count()
            cda_lt_200_CrAg_csf_df_pivot.columns = ['CD4<200_CrAg_CSF']

            cd4_lt_200_CrAg_csf_col = cd4_lt_200_pos_CrAg.join(cda_lt_200_CrAg_csf_df_pivot).fillna(0).astype(int)

            # filter tx_new
            tx_new_data = tx_new_llst.loc[tx_new_period & (tx_new_llst['TI'].isnull())]
            tx_new_data_df = pd.DataFrame(tx_new_data)

            # Extract month from the ARTStartDate column
            tx_new_data_df['Month'] = pd.DatetimeIndex(tx_new_data_df['ARTStartDate']).month_name()

            tx_new_data_df_pivot = tx_new_data_df[['Month', 'FacilityName', 'Pepid_datim']]

            tx_new_data_df_pivot = tx_new_data_df_pivot.groupby(['Month', 'FacilityName']).count()
            tx_new_data_df_pivot.columns = ['Tx_New']

            ahd_tx_new_table = pd.merge(cd4_lt_200_CrAg_csf_col, tx_new_data_df_pivot,
                                        on=['Month', 'FacilityName'], how='outer', sort=True).fillna(0).astype(int)

            # Export the DataFrame to excel file
            title = 'AHD_Tx_New_Report' + '.xlsx'
            save_to = filedialog.askdirectory()
            ahd_tx_new_table.to_excel(save_to + '\\' + title, sheet_name='ahd_tx_new_report', index=True, merge_cells=False)

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return

    def excel_date_diff_in_days(self, excel_date1, excel_date2):
        date1 = excel_date1
        date2 = excel_date2
        # return difference in days between date2 and date1 ('D' for days, 'W' for weeks, and 'Y' for years)
        return (date2 - date1)/np.timedelta64(1, 'D')

    # generate pmtct entry rate
    def pmtct_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist', 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            pmtct_linelist = pd.read_excel(selected_file, sheet_name='PMTCT_Linelist')

            # filter selected dates
            pmtct_period = ((pmtct_linelist['PMTCT_HTS_Date'] >= self.selected_dates()[0]) & (
                    pmtct_linelist['PMTCT_HTS_Date'] <= self.selected_dates()[1]))

            # Number of  pregnant women tested for HIV (excluding known pos)
            hiv_test = pmtct_linelist.loc[pmtct_period & (pmtct_linelist['Previously_Known_HIV_Status'] == 'No')]
            hiv_test_df = pd.DataFrame(hiv_test)

            # Extract month from the PMTCT_HTS_Date column
            hiv_test_df['Month'] = pd.DatetimeIndex(hiv_test_df['PMTCT_HTS_Date']).month_name()

            hiv_test_df_pivot = hiv_test_df[['Month', 'FacilityName', 'Gender']]

            hiv_test_df_pivot = hiv_test_df_pivot.groupby(['Month', 'FacilityName']).count()
            hiv_test_df_pivot.columns = ['HIV_Test(new)']

            #Number of  pregnant women were newly tested HIV positive
            hiv_pos_new = hiv_test_df.loc[(hiv_test_df['ResultOfHIVTest'] == 'Positive')]

            hiv_pos_new_df = pd.DataFrame(hiv_pos_new)
            hiv_pos_new_df_pivot = hiv_pos_new_df[['Month', 'FacilityName', 'Gender']]

            hiv_pos_new_df_pivot = hiv_pos_new_df_pivot.groupby(['Month', 'FacilityName']).count()
            hiv_pos_new_df_pivot.columns = ['HIV_Pos(new)']

            hiv_test_pos_new = hiv_test_df_pivot.join(hiv_pos_new_df_pivot).fillna(0).astype(int)

            # Number of  pregnant women were newly tested HIV Negative
            hiv_neg_new = hiv_test_df.loc[hiv_test_df['ResultOfHIVTest'] == 'Negative']

            hiv_neg_new_df = pd.DataFrame(hiv_neg_new)
            hiv_neg_new_df_pivot = hiv_neg_new_df[['Month', 'FacilityName', 'Gender']]

            hiv_neg_new_df_pivot = hiv_neg_new_df_pivot.groupby(['Month', 'FacilityName']).count()
            hiv_neg_new_df_pivot.columns = ['HIV_Neg(new)']

            hiv_test_neg_new = hiv_test_pos_new.join(hiv_neg_new_df_pivot).fillna(0).astype(int)

            # Number of  pregnant women with previoulsy Known HIV-positive status
            hiv_pos_prev = pmtct_linelist.loc[pmtct_period
                                               & (pmtct_linelist['Previously_Known_HIV_Status'] == 'Yes')
                                               & (pmtct_linelist['ResultOfHIVTest'] == 'Positive')]
            hiv_pos_prev_df = pd.DataFrame(hiv_pos_prev)

            # Extract month from the PMTCT_HTS_Date column
            hiv_pos_prev_df['Month'] = pd.DatetimeIndex(hiv_pos_prev_df['PMTCT_HTS_Date']).month_name()
            hiv_pos_prev_df_pivot = hiv_pos_prev_df[['Month', 'FacilityName', 'Gender']]

            hiv_pos_prev_df_pivot = hiv_pos_prev_df_pivot.groupby(['Month', 'FacilityName']).count()
            hiv_pos_prev_df_pivot.columns = ['HIV_Pos(prev)']

            hiv_pos_prev_col = hiv_test_neg_new.join(hiv_pos_prev_df_pivot).fillna(0).astype(int)

            # Number of  HIV-positive pregnant women who received ART/ARV (newly)
            # at ANC to reduce the risk of mother-to-child-transmission
            hiv_pos_art_new = hiv_test_df.loc[(hiv_test_df['ResultOfHIVTest'] == 'Positive')]

            hiv_pos_art_new_df = pd.DataFrame(hiv_pos_art_new)
            hiv_pos_art_new_df_pivot = hiv_pos_art_new_df[['Month', 'FacilityName', 'Gender']]

            hiv_pos_art_new_df_pivot = hiv_pos_art_new_df_pivot.groupby(['Month', 'FacilityName']).count()
            hiv_pos_art_new_df_pivot.columns = ['HIV_Pos_ART(new)']

            hiv_art_new = hiv_pos_prev_col.join(hiv_pos_art_new_df_pivot).fillna(0).astype(int)

            # Number of  HIV-positive pregnant women who were (Already) on ART/ARV
            # at ANC to reduce the risk of mother-to-child-transmission
            hiv_art_prev_df_pivot = hiv_pos_prev_df[['Month', 'FacilityName', 'Gender']]

            hiv_art_prev_df_pivot = hiv_art_prev_df_pivot.groupby(['Month', 'FacilityName']).count()
            hiv_art_prev_df_pivot.columns = ['HIV_ART(prev)']

            hiv_art_prev_col = hiv_art_new.join(hiv_art_prev_df_pivot).fillna(0).astype(int)

            # Export the DataFrame to excel file
            title = 'PMTCT_Report' + '.xlsx'
            save_to = filedialog.askdirectory()
            hiv_art_prev_col.to_excel(save_to + '\\' + title, sheet_name='pmtct_report', index=True, merge_cells=False)

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return

    # generate eid entry rate
    def eid_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist', 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            eid_llst = pd.read_excel(selected_file, sheet_name='EID_Linelist')

            # filter selected dates
            eid_period = ((eid_llst['SampleCollectionDate'] >= self.selected_dates()[0]) & (
                    eid_llst['SampleCollectionDate'] <= self.selected_dates()[1]))

            # Number of  infants within 72hrs of birth  whose samples were collected for virologic HIV test (First PCR)
            eid_period_data = eid_llst.loc[eid_period]
            eid_period_data_df = pd.DataFrame(eid_period_data)

            # Extract month from the SampleCollectionDate column
            eid_period_data_df['Month'] = pd.DatetimeIndex(eid_period_data_df['SampleCollectionDate']).month_name()
            # create days difference column to determine hours from birth before sample was collected
            eid_period_data_df['DaysDiff'] = self.excel_date_diff_in_days(eid_period_data_df['DOB'],
                                                                          eid_period_data_df['SampleCollectionDate'])

            within_72hrs = eid_period_data_df.loc[
                (eid_period_data_df['DaysDiff'] <= 3) & (eid_period_data_df['PCR_Type'] == '1st PCR')]
            within_72hrs_df = pd.DataFrame(within_72hrs)
            print(eid_period_data_df[['DOB', 'SampleCollectionDate','DaysDiff']])
            within_72hrs_df_pivot = within_72hrs_df[['Month', 'FacilityName', 'Sex']]
            within_72hrs_df_pivot = within_72hrs_df_pivot.groupby(['Month', 'FacilityName']).count()
            within_72hrs_df_pivot.columns = ['IstPCR_72hrs']

            # Number of  infants >72 hrs - <2 months whose samples were collected for virologic HIV test (First PCR)
            gt_72hrs_lt_2mnths = eid_period_data_df.loc[
                (eid_period_data_df['DaysDiff'] > 3) & (eid_period_data_df['DaysDiff'] < 60) & (
                            eid_period_data_df['PCR_Type'] == '1st PCR')]
            gt_72hrs_lt_2mnths_df = pd.DataFrame(gt_72hrs_lt_2mnths)
            gt_72hrs_lt_2mnths_df_pivot = gt_72hrs_lt_2mnths_df[['Month', 'FacilityName', 'Sex']]
            gt_72hrs_lt_2mnths_df_pivot = gt_72hrs_lt_2mnths_df_pivot.groupby(['Month', 'FacilityName']).count()
            gt_72hrs_lt_2mnths_df_pivot.columns = ['IstPCR_gt_72hrs_lt_2mnths']

            FirstPCR_lt_2mnths = pd.merge(within_72hrs_df_pivot, gt_72hrs_lt_2mnths_df_pivot, on=['Month', 'FacilityName'],
                                              how='outer', sort=True).fillna(0).astype(int)

            # Number of  infants 2 - 12 months whose samples were collected for virologic HIV test (First PCR)
            two_mnths_to_12mnths = eid_period_data_df.loc[
                (eid_period_data_df['DaysDiff'] >= 60) & (eid_period_data_df['DaysDiff'] <= 360) & (
                        eid_period_data_df['PCR_Type'] == '1st PCR')]
            two_mnths_to_12mnths_df = pd.DataFrame(two_mnths_to_12mnths)
            two_mnths_to_12mnths_df_pivot = two_mnths_to_12mnths_df[['Month', 'FacilityName', 'Sex']]
            two_mnths_to_12mnths_df_pivot = two_mnths_to_12mnths_df_pivot.groupby(['Month', 'FacilityName']).count()
            two_mnths_to_12mnths_df_pivot.columns = ['IstPCR_2_to_12mnths']

            IstPCR_2_to_12mnths = pd.merge(FirstPCR_lt_2mnths, two_mnths_to_12mnths_df_pivot,
                                          on=['Month', 'FacilityName'],
                                          how='outer', sort=True).fillna(0).astype(int)

            # Number of  infants >72 hrs - <2 months whose samples were collected for virologic HIV test (2nd PCR test or more)
            gt_72hrs_lt_2mnths_2ndPCR = eid_period_data_df.loc[(eid_period_data_df['DaysDiff'] >= 3)
                                                               & (eid_period_data_df['DaysDiff'] < 60)
                                                               & (eid_period_data_df['PCR_Type'] != '1st PCR')
                                                               & (eid_period_data_df['PCR_Type'].notnull())]
            gt_72hrs_lt_2mnths_2ndPCR_df = pd.DataFrame(gt_72hrs_lt_2mnths_2ndPCR)
            gt_72hrs_lt_2mnths_2ndPCR_df_pivot = gt_72hrs_lt_2mnths_2ndPCR_df[['Month', 'FacilityName', 'Sex']]
            gt_72hrs_lt_2mnths_2ndPCR_df_pivot = gt_72hrs_lt_2mnths_2ndPCR_df_pivot.groupby(
                ['Month', 'FacilityName']).count()
            gt_72hrs_lt_2mnths_2ndPCR_df_pivot.columns = ['2ndPCR_gt_72hrs_lt_2mnths']

            gt_72hrs_lt_2mnths_2ndPCR = pd.merge(IstPCR_2_to_12mnths, gt_72hrs_lt_2mnths_2ndPCR_df_pivot,
                                           on=['Month', 'FacilityName'],
                                           how='outer', sort=True).fillna(0).astype(int)

            #Number of  infants 2 - 12 months whose samples were collected for virologic HIV test (2nd PCR test or more)
            two_to_12mnths_2ndPCR = eid_period_data_df.loc[(eid_period_data_df['DaysDiff'] >= 60)
                                                               & (eid_period_data_df['DaysDiff'] <= 360)
                                                               & (eid_period_data_df['PCR_Type'] != '1st PCR')
                                                               & (eid_period_data_df['PCR_Type'].notnull())]
            two_to_12mnths_2ndPCR_df = pd.DataFrame(two_to_12mnths_2ndPCR)
            two_to_12mnths_2ndPCR_df_pivot = two_to_12mnths_2ndPCR_df[['Month', 'FacilityName', 'Sex']]
            two_to_12mnths_2ndPCR_df_pivot = two_to_12mnths_2ndPCR_df_pivot.groupby(['Month', 'FacilityName']).count()
            two_to_12mnths_2ndPCR_df_pivot.columns = ['2ndPCR_2_to_12mnths']

            two_to_2mnths_2ndPCR = pd.merge(gt_72hrs_lt_2mnths_2ndPCR, two_to_12mnths_2ndPCR_df_pivot,
                                                 on=['Month', 'FacilityName'],
                                                 how='outer', sort=True).fillna(0).astype(int)

            # Export the DataFrame to excel file
            title = 'EID_Report' + '.xlsx'
            save_to = filedialog.askdirectory()
            two_to_2mnths_2ndPCR.to_excel(save_to + '\\' + title, sheet_name='eid_report', index=True, merge_cells=False)

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return

    # generate hei entry rate
    def hei_report(self):
        selected_file = self.file_combo_box.get()
        try:
            wb = openpyxl.load_workbook(filename=selected_file)
            self.sheet_list = wb.sheetnames
            # print(self.sheet_list)
            predefined_sheets = ['HTS_Linelist', 'PMTCT_Linelist', 'AHD_Linelist', 'Treatment_Linelist',
                                 'EID_Linelist']
            for sheet in self.sheet_list:
                if sheet not in predefined_sheets:
                    mb.showerror('Worksheet', f'Sheet \'{sheet}\' not named correctly')
                    return

            # read the worksheets
            hei_llst = pd.read_excel(selected_file, sheet_name='EID_Linelist')

            # filter selected dates
            hei_period = ((hei_llst['SampleCollectionDate'] >= self.selected_dates()[0]) & (
                    hei_llst['SampleCollectionDate'] <= self.selected_dates()[1]))

            # Number of infants within 72hrs of birth who have Positive HIV PCR  results received
            hei_period_data = hei_llst.loc[hei_period]
            hei_period_data_df = pd.DataFrame(hei_period_data)

            # Extract month from the SampleCollectionDate column
            hei_period_data_df['Month'] = pd.DatetimeIndex(hei_period_data_df['SampleCollectionDate']).month_name()
            # create days difference column to determine hours from birth before sample was collected
            hei_period_data_df['DaysDiff'] = self.excel_date_diff_in_days(hei_period_data_df['DOB'],
                                                                          hei_period_data_df[
                                                                              'SampleCollectionDate'])

            within_72hrs = hei_period_data_df.loc[
                (hei_period_data_df['DaysDiff'] <= 3) & (hei_period_data_df['PCR_Result'] == 'Positive')]
            within_72hrs_df = pd.DataFrame(within_72hrs)

            within_72hrs_df_pivot = within_72hrs_df[['Month', 'FacilityName', 'Sex']]
            within_72hrs_df_pivot = within_72hrs_df_pivot.groupby(['Month', 'FacilityName']).count()
            within_72hrs_df_pivot.columns = ['HIV+ve_PCR_72hrs']

            # Number of infants >72 hrs - <2 months who have Positive HIV PCR  results received
            gt_72hrs_lt_2mnths = hei_period_data_df.loc[
                (hei_period_data_df['DaysDiff'] > 3) & (hei_period_data_df['DaysDiff'] < 60) & (
                        hei_period_data_df['PCR_Result'] == 'Positive')]
            gt_72hrs_lt_2mnths_df = pd.DataFrame(gt_72hrs_lt_2mnths)
            gt_72hrs_lt_2mnths_df_pivot = gt_72hrs_lt_2mnths_df[['Month', 'FacilityName', 'Sex']]
            gt_72hrs_lt_2mnths_df_pivot = gt_72hrs_lt_2mnths_df_pivot.groupby(['Month', 'FacilityName']).count()
            gt_72hrs_lt_2mnths_df_pivot.columns = ['HIV+vePCR_gt_72hrs_lt_2mnths']

            FirstPCR_lt_2mnths = pd.merge(within_72hrs_df_pivot, gt_72hrs_lt_2mnths_df_pivot,
                                          on=['Month', 'FacilityName'],
                                          how='outer', sort=True).fillna(0).astype(int)

            # Number of infants 2 - 12 months who have Positive HIV PCR  results received
            two_mnths_to_12mnths = hei_period_data_df.loc[
                (hei_period_data_df['DaysDiff'] >= 60) & (hei_period_data_df['DaysDiff'] <= 360) & (
                        hei_period_data_df['PCR_Result'] == 'Positive')]
            two_mnths_to_12mnths_df = pd.DataFrame(two_mnths_to_12mnths)
            two_mnths_to_12mnths_df_pivot = two_mnths_to_12mnths_df[['Month', 'FacilityName', 'Sex']]
            two_mnths_to_12mnths_df_pivot = two_mnths_to_12mnths_df_pivot.groupby(['Month', 'FacilityName']).count()
            two_mnths_to_12mnths_df_pivot.columns = ['HIV+vePCR_2_to_12mnths']

            IstPCR_2_to_12mnths = pd.merge(FirstPCR_lt_2mnths, two_mnths_to_12mnths_df_pivot,
                                           on=['Month', 'FacilityName'],
                                           how='outer', sort=True).fillna(0).astype(int)

            # Number of infants within 72hrs of birth who have Negative HIV PCR  results received
            in_72hrs_neg_pcr = hei_period_data_df.loc[
                (hei_period_data_df['DaysDiff'] <= 3) & (hei_period_data_df['PCR_Result'] == 'Negative')]
            in_72hrs_neg_pcr_df = pd.DataFrame(in_72hrs_neg_pcr)

            in_72hrs_neg_pcr_df_pivot = in_72hrs_neg_pcr_df[['Month', 'FacilityName', 'Sex']]
            in_72hrs_neg_pcr_df_pivot = in_72hrs_neg_pcr_df_pivot.groupby(['Month', 'FacilityName']).count()
            in_72hrs_neg_pcr_df_pivot.columns = ['HIV-ve_PCR_72hrs']

            in_72hrs_negPCR = pd.merge(IstPCR_2_to_12mnths, in_72hrs_neg_pcr_df_pivot,
                                                 on=['Month', 'FacilityName'],
                                                 how='outer', sort=True).fillna(0).astype(int)

            # Number of infants >72 hrs - <2 months who have Negative HIV PCR  results received
            gt_72hrs_lt_2mnths_negPCR = hei_period_data_df.loc[
                (hei_period_data_df['DaysDiff'] > 3) & (hei_period_data_df['DaysDiff'] < 60) & (
                        hei_period_data_df['PCR_Result'] == 'Negative')]
            gt_72hrs_lt_2mnths_negPCR_df = pd.DataFrame(gt_72hrs_lt_2mnths_negPCR)
            gt_72hrs_lt_2mnths_negPCR_df_pivot = gt_72hrs_lt_2mnths_negPCR_df[['Month', 'FacilityName', 'Sex']]
            gt_72hrs_lt_2mnths_negPCR_df_pivot = gt_72hrs_lt_2mnths_negPCR_df_pivot.groupby(['Month', 'FacilityName']).count()
            gt_72hrs_lt_2mnths_negPCR_df_pivot.columns = ['HIV-vePCR_gt_72hrs_lt_2mnths']

            two_to_2mnths_negPCR = pd.merge(in_72hrs_negPCR, gt_72hrs_lt_2mnths_negPCR_df_pivot,
                                            on=['Month', 'FacilityName'],
                                            how='outer', sort=True).fillna(0).astype(int)

            #Number of infants 2 - 12 months who have Negative HIV PCR  results received
            two_mnths_to_12mnths_negPCR = hei_period_data_df.loc[
                (hei_period_data_df['DaysDiff'] >= 60) & (hei_period_data_df['DaysDiff'] <= 360) & (
                        hei_period_data_df['PCR_Result'] == 'Negative')]
            two_mnths_to_12mnths_negPCR_df = pd.DataFrame(two_mnths_to_12mnths_negPCR)
            two_mnths_to_12mnths_negPCR_df_pivot = two_mnths_to_12mnths_negPCR_df[['Month', 'FacilityName', 'Sex']]
            two_mnths_to_12mnths_negPCR_df_pivot = two_mnths_to_12mnths_negPCR_df_pivot.groupby(['Month', 'FacilityName']).count()
            two_mnths_to_12mnths_negPCR_df_pivot.columns = ['HIV-vePCR_2_to_12mnths']

            negPCR_2_to_12mnths = pd.merge(two_to_2mnths_negPCR, two_mnths_to_12mnths_negPCR_df_pivot,
                                           on=['Month', 'FacilityName'],
                                           how='outer', sort=True).fillna(0).astype(int)

            #Number of infants 0 - 12 months who have Positive HIV PCR  results received initiated on ART
            zero_to_12mnths_onART = hei_period_data_df.loc[(hei_period_data_df['DaysDiff'] <= 360) & (
                        hei_period_data_df['ARTStartDate_IfPositive'].notnull())]
            zero_to_12mnths_onART_df = pd.DataFrame(zero_to_12mnths_onART)
            zero_to_12mnths_onART_df_pivot = zero_to_12mnths_onART_df[['Month', 'FacilityName', 'Sex']]
            zero_to_12mnths_onART_df_pivot = zero_to_12mnths_onART_df_pivot.groupby(['Month', 'FacilityName']).count()
            zero_to_12mnths_onART_df_pivot.columns = ['zero_to_12mnths_onART']

            zero_to_12mnths_onART = pd.merge(negPCR_2_to_12mnths, zero_to_12mnths_onART_df_pivot,
                                           on=['Month', 'FacilityName'],
                                           how='outer', sort=True).fillna(0).astype(int)


            # Export the DataFrame to excel file
            title = 'HEI_Report' + '.xlsx'
            save_to = filedialog.askdirectory()
            zero_to_12mnths_onART.to_excel(save_to + '\\' + title, sheet_name='hei_report', index=True,
                                          merge_cells=False)

        except Exception as e:
            mb.showerror(e.__class__.__name__, f'{e}')
            return


if __name__ == '__main__':
    app = DataExplorer()
    app.mainloop()


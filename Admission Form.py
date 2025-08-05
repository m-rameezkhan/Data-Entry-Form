from tkinter import *
from tkinter import ttk
from tkinter import messagebox
import os
import openpyxl
from openpyxl.utils import get_column_letter
import sys
from tkinter import TclError

class Form:
    def __init__(self, window, ins_name, bg):
        self.window = window
        self.window.title("Admission Form")

        self.gender = None
        self.error_occurred = None

        x_coordinate = (self.window.winfo_screenwidth() // 2 - 400)
        y_coordinate = 0
        self.window.geometry('+{}+{}'.format(x_coordinate, y_coordinate))

        self.create_widgets(ins_name, bg)

    def create_widgets(self, ins_name, bg):
        self.frame = Frame(self.window)
        self.frame.pack()
        self.frame.configure(background=bg)

        self.heading = Label(self.frame, text=ins_name, font=("arial 20"))
        self.heading.grid(row=0, column=0, columnspan=2)
        self.heading.configure(background=bg)

        self.clear_button = ttk.Button(self.frame, text="Clear Form", command=self.clear_form)
        self.clear_button.grid(row=4, column=0, sticky=W, padx=20, pady=5)
        self.submit_button = ttk.Button(self.frame, text="Submit Form", command=self.enter_data)
        self.submit_button.grid(row=4, column=1, sticky=E, padx=20, pady=5)

    def create_student_information_widgets(self, bg, frame_text="Student Information"):
        # ... (Student Information widgets)
        self.std_info_frame = LabelFrame(self.frame, text=frame_text, font=("calibri 12 bold"))
        self.std_info_frame.grid(row=1, column=0, columnspan=2, padx=20)
        self.std_info_frame.configure(background=bg)
        # ----------------------- Row No 1 -----------------------
        self.std_name_label = Label(self.std_info_frame, text="Name")
        self.std_name_label.grid(row=0, column=0)
        self.std_fname_label = Label(self.std_info_frame, text="Father Name")
        self.std_fname_label.grid(row=0, column=2)
        self.std_cnic_label = Label(self.std_info_frame, text="CNIC No.")
        self.std_cnic_label.grid(row=0, column=4)
        self.std_mobil_label = Label(self.std_info_frame, text="Mobile No.")
        # ----------------------- Row No 2 -----------------------
        self.std_mobil_label.grid(row=1, column=0)
        self.std_dob_label = Label(self.std_info_frame, text="Date of Birth")
        self.std_dob_label.grid(row=1, column=2)
        self.std_email_label = Label(self.std_info_frame, text="Email")
        # ----------------------- Row No 3 -----------------------
        self.std_email_label.grid(row=2, column=0)
        self.std_gender_label = Label(self.std_info_frame, text="Gender")
        self.std_gender_label.grid(row=2, column=2)
        self.gender_var = StringVar()
        self.gender_var.set(None)
        self.male_radiobutton = Radiobutton(self.std_info_frame, text="Male", value="Male.", variable=self.gender_var,
                                            command=self.onclick)
        self.male_radiobutton.grid(row=2, column=3)
        self.female_radiobutton = Radiobutton(self.std_info_frame, text="Female", value="Female.",
                                              variable=self.gender_var, command=self.onclick)
        self.female_radiobutton.grid(row=2, column=4)
        # ----------------------- Row No 4 -----------------------
        self.std_address_label = Label(self.std_info_frame, text="Address")
        self.std_address_label.grid(row=3, column=0)

        self.std_name_entry = Entry(self.std_info_frame)
        self.std_name_entry.grid(row=0, column=1)
        self.std_fname_entry = Entry(self.std_info_frame)
        self.std_fname_entry.grid(row=0, column=3)
        self.std_cnic_entry = Entry(self.std_info_frame)
        self.std_cnic_entry.grid(row=0, column=5)
        self.std_mobile_entry = Entry(self.std_info_frame)
        self.std_mobile_entry.grid(row=1, column=1)
        self.std_email_entry = Entry(self.std_info_frame)
        self.std_email_entry.grid(row=2, column=1)
        self.std_address_entry = Entry(self.std_info_frame)
        self.std_address_entry.grid(row=3, column=1, columnspan=5, sticky="ew")

        self.day = ttk.Combobox(self.std_info_frame, values=self.days(), width=5)
        self.day.grid(row=1, column=3)
        self.day.set("Days")
        self.month = ttk.Combobox(self.std_info_frame, values=["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"], width=10)
        self.month.grid(row=1, column=4)
        self.month.set("Month")
        self.year = ttk.Combobox(self.std_info_frame, values=self.years(), width=7)
        self.year.grid(row=1, column=5)
        self.year.set("Year")

        for widget in self.std_info_frame.winfo_children():
            widget.grid_configure(padx=10, pady=5)
        for widget in self.std_info_frame.winfo_children():
            if not isinstance(widget, Entry):
                widget.configure(background=bg)

    def create_academic_record_widgets(self, bg):
        # ... (Academic Record widgets)
        self.std_academic_frame = LabelFrame(self.frame, text="Academic Record", font=("calibri 12 bold"))
        self.std_academic_frame.grid(row=2, column=0, sticky="news", columnspan=2, padx=20)
        self.std_academic_frame.configure(background=bg)
        # ----------------------- Row No 1 -----------------------
        self.std_matric_label = Label(self.std_academic_frame, text="S.S.C. (Matric) or Equivalent")
        self.std_matric_label.grid(row=0, column=0, columnspan=6)
        # ----------------------- Row No 2 -----------------------
        board_name = ['BISE Aga Khan', 'BISE Karachi', 'BISE Hyderabad', 'BIEK Karachi', 'BISE Larkana', 'BISE Mirpurkhas', 'BISE Sukkur', 'BISE DG Khan', 'BISE Faisalabad', 'BISE Gujranwala', 'BISE Lahore', 'BISE Multan', 'BISE Rawalpindi', 'BISE Sahiwal', 'BISE Sargodha', 'Federal Board', 'Abbottabad', 'BISE Bannu', 'BISE Dera Ismail khan', 'BISE Kohat', 'BISE Malakand', 'BISE Mardan', 'BISE Peshawar', 'BISE Swat']
        self.ssc_board_label = Label(self.std_academic_frame, text="Board")
        self.ssc_board_label.grid(row=1, column=0)
        self.ssc_bord = ttk.Combobox(self.std_academic_frame, values=board_name)
        self.ssc_bord.grid(row=1, column=1)
        self.ssc_bord.set('Select Board')

        self.ssc_pass_year_label = Label(self.std_academic_frame, text="Passing Year")
        self.ssc_pass_year_label.grid(row=1, column=2)
        self.ssc_pass_year_entry = Entry(self.std_academic_frame)
        self.ssc_pass_year_entry.grid(row=1, column=3)

        self.ssc_roll_no_label = Label(self.std_academic_frame, text="Roll No. /Candidate ID")
        self.ssc_roll_no_label.grid(row=1, column=4)
        self.ssc_roll_no_entry = Entry(self.std_academic_frame)
        self.ssc_roll_no_entry.grid(row=1, column=5)
        # ----------------------- Row No 3 -----------------------
        self.ssc_group_label = Label(self.std_academic_frame, text="Group")
        self.ssc_group_label.grid(row=2, column=0)
        self.ssc_group = ttk.Combobox(self.std_academic_frame, values=["SCIENCE GROUP", "GENERAL GROUP", "O-LEVEL", "OTHER GROUP"])
        self.ssc_group.grid(row=2, column=1, sticky=W)
        self.ssc_group.set("Select Group")

        self.ssc_marks_obtain_label = Label(self.std_academic_frame, text="Marks Obtained")
        self.ssc_marks_obtain_label.grid(row=2, column=2)
        self.ssc_marks_obtain_entry = Entry(self.std_academic_frame)
        self.ssc_marks_obtain_entry.grid(row=2, column=3)

        self.ssc_out_of_marks_label = Label(self.std_academic_frame, text="Out Of")
        self.ssc_out_of_marks_label.grid(row=2, column=4)
        self.ssc_out_of_marks_entry = Entry(self.std_academic_frame)
        self.ssc_out_of_marks_entry.grid(row=2, column=5)
        # ----------------------- Row No 4 -----------------------
        self.ssc_college_label = Label(self.std_academic_frame, text="Name of Institute")
        self.ssc_college_label.grid(row=3, column=0)
        self.ssc_college_entry = Entry(self.std_academic_frame)
        self.ssc_college_entry.grid(row=3, column=1, columnspan=6, sticky="ew")
        # ----------------------- Row No 5 -----------------------
        self.std_inter_label = Label(self.std_academic_frame, text="H.S.C. (Intermediate) or Equivalent")
        self.std_inter_label.grid(row=4, column=0, columnspan=6)
        # ----------------------- Row No 6 -----------------------
        self.hsc_board_label = Label(self.std_academic_frame, text="Board")
        self.hsc_board_label.grid(row=5, column=0)
        self.hsc_bord = ttk.Combobox(self.std_academic_frame, values=board_name)
        self.hsc_bord.grid(row=5, column=1)
        self.hsc_bord.set("Select Board")

        self.hsc_pass_year_label = Label(self.std_academic_frame, text="Passing Year")
        self.hsc_pass_year_label.grid(row=5, column=2)
        self.hsc_pass_year_entry = Entry(self.std_academic_frame)
        self.hsc_pass_year_entry.grid(row=5, column=3)

        self.hsc_roll_no_label = Label(self.std_academic_frame, text="Roll No. /Candidate ID")
        self.hsc_roll_no_label.grid(row=5, column=4)
        self.hsc_roll_no_entry = Entry(self.std_academic_frame)
        self.hsc_roll_no_entry.grid(row=5, column=5)
        # ----------------------- Row No 7 -----------------------
        self.hsc_group_label = Label(self.std_academic_frame, text="Group")
        self.hsc_group_label.grid(row=6, column=0)
        self.hsc_group = ttk.Combobox(self.std_academic_frame, values=["PRE-MEDICAL GROUP", "PRE-ENGINEERING GROUP", "GENERAL GROUP", "SCIENCE MEDICAL TECHNOLOGY GROUP", "COMMERCE GROUP", " HOME ECONOMICS GROUP", "DIPLOMA IN PHYSICAL EDUCATION", "HUMANITIES GROUPS"])
        self.hsc_group.grid(row=6, column=1, sticky=W)
        self.hsc_group.set("Select Group")

        self.hsc_marks_obtain_label = Label(self.std_academic_frame, text="Marks Obtained")
        self.hsc_marks_obtain_label.grid(row=6, column=2)
        self.hsc_marks_obtain_entry = Entry(self.std_academic_frame)
        self.hsc_marks_obtain_entry.grid(row=6, column=3)

        self.hsc_out_of_marks_label = Label(self.std_academic_frame, text="Out Of")
        self.hsc_out_of_marks_label.grid(row=6, column=4)
        self.hsc_out_of_marks_entry = Entry(self.std_academic_frame)
        self.hsc_out_of_marks_entry.grid(row=6, column=5)
        # ----------------------- Row No 8 -----------------------
        self.hsc_college_label = Label(self.std_academic_frame, text="Name of Institute")
        self.hsc_college_label.grid(row=7, column=0)
        self.hsc_college_entry = Entry(self.std_academic_frame)
        self.hsc_college_entry.grid(row=7, column=1, columnspan=6, sticky="ew")

        for widget in self.std_academic_frame.winfo_children():
            widget.grid_configure(pady=5)
        for widget in self.std_academic_frame.winfo_children():
            if not isinstance(widget, Entry):
                widget.configure(background=bg)

    def create_department_choice_widgets(self, bg):
        # ... (Department Choice widgets)
        departments = ['Agriculture and Agribusiness Management', 'Applied Chemistry & Chemical Technology', 'Applied Physics', 'Biochemistry', 'Biotechnology', 'Botany', 'Chemistry', 'Computer Science', 'Food Science & Technology', 'Genetics', 'Geography', 'Geology', 'Health Physical Education & Sports Sciences', 'Mathematics', 'Microbiology', 'Petroleum Technology', 'Physics', 'Physiology', 'Statistics', 'Zoology']
        self.std_choice_frame = LabelFrame(self.frame, text="Department Choice", font=("calibri 12 bold"))
        self.std_choice_frame.grid(row=3, column=0, sticky="news", columnspan=2, padx=20, pady=(0,10))
        self.std_choice_frame.configure(background=bg)
        # ----------------------- Row No 1 -----------------------
        self.std_dep_choice_label = Label(self.std_choice_frame,
                                          text="Please select choice(s) in the order of your preferences.")
        self.std_dep_choice_label.grid(row=0, column=0, columnspan=3)
        # ----------------------- Row No 2 -----------------------
        self.std_1st_choice_label = Label(self.std_choice_frame, text="1st Choice")
        self.std_1st_choice_label.grid(row=1, column=0)
        self.std_1st_choice = ttk.Combobox(self.std_choice_frame, values=departments)
        self.std_1st_choice.grid(row=1, column=1)
        self.std_1st_choice.set("Select Department")

        self.std_2nd_choice_label = Label(self.std_choice_frame, text="2nd Choice")
        self.std_2nd_choice_label.grid(row=1, column=2)
        self.std_2nd_choice = ttk.Combobox(self.std_choice_frame, values=departments)
        self.std_2nd_choice.grid(row=1, column=3)
        self.std_2nd_choice.set("Select Department")

        self.std_3rd_choice_label = Label(self.std_choice_frame, text="3rd Choice")
        self.std_3rd_choice_label.grid(row=1, column=4)
        self.std_3rd_choice = ttk.Combobox(self.std_choice_frame, values=departments)
        self.std_3rd_choice.grid(row=1, column=5)
        self.std_3rd_choice.set("Select Department")
        # ----------------------- Row No 3 -----------------------
        self.std_4th_choice_label = Label(self.std_choice_frame, text="4th Choice")
        self.std_4th_choice_label.grid(row=2, column=0)
        self.std_4th_choice = ttk.Combobox(self.std_choice_frame, values=departments)
        self.std_4th_choice.grid(row=2, column=1)
        self.std_4th_choice.set("Select Department")

        self.std_5th_choice_label = Label(self.std_choice_frame, text="5th Choice")
        self.std_5th_choice_label.grid(row=2, column=2)
        self.std_5th_choice = ttk.Combobox(self.std_choice_frame, values=departments)
        self.std_5th_choice.grid(row=2, column=3)
        self.std_5th_choice.set("Select Department")

        for widget in self.std_choice_frame.winfo_children():
            widget.grid_configure(pady=10)
        for widget in self.std_choice_frame.winfo_children():
            if not isinstance(widget, Entry):
                widget.configure(background=bg)
    def clear_form(self):
        self.std_name_entry.delete(0, END)
        self.std_fname_entry.delete(0, END)
        self.std_cnic_entry.delete(0, END)
        self.std_mobile_entry.delete(0, END)
        self.std_email_entry.delete(0, END)
        self.std_address_entry.delete(0, END)
        self.day.set("Days")
        self.month.set("Month")
        self.year.set("Year")
        self.gender = None
        self.gender_var.set(None)

        self.ssc_bord.set("Select Board")
        self.ssc_pass_year_entry.delete(0, END)
        self.ssc_roll_no_entry.delete(0, END)
        self.ssc_group.set("Select Group")
        self.ssc_marks_obtain_entry.delete(0, END)
        self.ssc_out_of_marks_entry.delete(0, END)
        self.ssc_college_entry.delete(0, END)

        self.hsc_bord.set("Select Board")
        self.hsc_pass_year_entry.delete(0, END)
        self.hsc_roll_no_entry.delete(0, END)
        self.hsc_group.set("Select Group")
        self.hsc_marks_obtain_entry.delete(0, END)
        self.hsc_out_of_marks_entry.delete(0, END)
        self.hsc_college_entry.delete(0, END)

        self.std_1st_choice.set("Select Department")
        self.std_2nd_choice.set("Select Department")
        self.std_3rd_choice.set("Select Department")
        self.std_4th_choice.set("Select Department")
        self.std_5th_choice.set("Select Department")

    def enter_data(self):
        global error_occurred
        error_occurred = False
        global gender
        # ---------------------- Student Information Errors ----------------------
        std_name = self.std_name_entry.get()
        f_name = self.std_fname_entry.get()
        address = self.std_address_entry.get()
        email = self.std_email_entry.get()
        cnic = self.std_cnic_entry.get()
        mobile = self.std_mobile_entry.get()

        d = self.day.get()
        m = self.month.get()
        y = self.year.get()
        date = f"{d}/{m}/{y}"

        self.error_str(std_name, "Student Name")
        self.error_str(f_name, "Father Name")
        self.error_int(self.std_cnic_entry, "CNIC No.")
        self.error_int(self.std_mobile_entry, "Mobile No.")
        self.error_email(email, "Email")
        self.error_dob(d, m, y)
        self.error_gender(self.gender, "Gender")
        self.error_str(address, "Address")
        # ---------------------- Academic Record Errors ----------------------
        ssc_board = self.ssc_bord.get()
        hsc_board = self.hsc_bord.get()
        matric_group = self.ssc_group.get()
        ssc_institute = self.ssc_college_entry.get()
        hsc_institute = self.hsc_college_entry.get()
        inter_group = self.hsc_group.get()
        ssc_pass_year = self.ssc_pass_year_entry.get()
        hsc_pass_year = self.hsc_pass_year_entry.get()
        ssc_marks_obtain = self.ssc_marks_obtain_entry.get()
        hsc_marks_obtain = self.hsc_marks_obtain_entry.get()
        ssc_roll_no = self.ssc_roll_no_entry.get()
        hsc_roll_no = self.hsc_roll_no_entry.get()
        ssc_out_of_marks = self.ssc_out_of_marks_entry.get()
        hsc_out_of_marks = self.hsc_out_of_marks_entry.get()

        self.error_board(ssc_board, "SSC Board Name")
        self.error_int(self.ssc_pass_year_entry, "SSC Pass Year")
        self.error_int(self.ssc_roll_no_entry, "SSC Roll No.")
        self.error_group(matric_group, "SSC Group Name")
        self.error_int(self.ssc_marks_obtain_entry, "SSC Obtain Marks")
        self.error_int(self.ssc_out_of_marks_entry, "SSC Out Of Marks")
        self.error_str(ssc_institute, "SSC College Name")

        self.error_board(hsc_board, "HSC Board Name")
        self.error_int(self.hsc_pass_year_entry, "HSC Pass Year")
        self.error_int(self.hsc_roll_no_entry, "HSC Roll No.")
        self.error_group(inter_group, "HSC Group Name")
        self.error_int(self.hsc_marks_obtain_entry, "HSC Obtain Marks")
        self.error_int(self.hsc_out_of_marks_entry, "HSC Out Of Marks")
        self.error_str(hsc_institute, "HSC College Name")
        # ---------------------- Department Choice Errors ----------------------
        dep_1 = self.std_1st_choice.get()
        dep_2 = self.std_2nd_choice.get()
        dep_3 = self.std_3rd_choice.get()
        dep_4 = self.std_4th_choice.get()
        dep_5 = self.std_5th_choice.get()
        self.error_dep(dep_1, "First Choice")
        self.error_dep(dep_2, "Second Choice")
        self.error_dep(dep_3, "Third Choice")
        self.error_dep(dep_4, "Fourth Choice")
        self.error_dep(dep_5, "Fifth Choice")
        # ================================== Data Entry in Excel ==================================
        if not error_occurred:
            exe_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(__file__)
            filepath = os.path.join(exe_dir, "data.xlsx")

            if not os.path.exists(filepath):
                workbook = openpyxl.Workbook()
                sheet = workbook.active
                heading = ["Student Name", "Father Name", "CNIC No", "Mobile No", "Date Of Birth", "Email", "Gender",
                           "Address", "Matric Board", "Passing Year", "Roll No", "Group", "Marks Obtained",
                           "Out Of Marks", "Name of Institute", "Inter Board", "Passing Year", "Roll No", "Group",
                           "Marks Obtained", "Out Of Marks", "Name of Institute", "First Choice", "Second Choice",
                           "Third Choice", "Fourth Choice", "Fifth Choice"]
                sheet.append(heading)
                workbook.save(filepath)
            workbook = openpyxl.load_workbook(filepath)
            sheet = workbook.active
            sheet.append(
                [std_name, f_name, cnic, mobile, date, email, self.gender, address, ssc_board, ssc_pass_year, ssc_roll_no,
                 matric_group, ssc_marks_obtain, ssc_out_of_marks, ssc_institute, hsc_board, hsc_pass_year, hsc_roll_no,
                 inter_group, hsc_marks_obtain, hsc_out_of_marks, hsc_institute, dep_1, dep_2, dep_3, dep_4, dep_5])
            # Auto-fit columns after entering data
            for column in sheet.columns:
                max_length = 0
                column = [cell for cell in column]
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(cell.value)
                    except:
                        pass
                adjusted_width = (max_length + 2)
                sheet.column_dimensions[get_column_letter(column[0].column)].width = adjusted_width
            workbook.save(filepath)
        # ================================== Form Submitted ==================================
        if not error_occurred:
            messagebox.showinfo("Form Submitted", "Form Has Been Successfully Recorded.")
        print("===================================END===================================")
    def days(self):
        return list(range(1, 32))
    def years(self):
        return list(range(1900, 2024))
    def onclick(self):
        global gender
        self.gender = self.gender_var.get()
    def error_str(self, widget, name):
        if widget:
            print(f"{name}: {widget}")

        else:
            global error_occurred
            if not error_occurred:
                messagebox.showwarning(title="Error", message=f"Please Enter {name}")
                error_occurred = True
    def error_board(self, board, name):
        if board != "Select Board":
            print(f"{name}: {board}")
        else:
            global error_occurred
            if not error_occurred:
                messagebox.showwarning(title="Error", message=f"Please Enter {name}")
                error_occurred = True
    def error_dob(self, d, m, y):
        if d != "Days" and m != "Month" and y != "Year":
            print("Date of Birth: ", d, m, y)
        else:
            global error_occurred
            if not error_occurred:
                messagebox.showwarning(title="Error", message="Please Enter Date of birth")
                error_occurred = True
    def error_email(self, email, name):
        if email == "":
            global error_occurred
            if not error_occurred:
                messagebox.showwarning(title="Error", message=f"Please Enter {name}")
                error_occurred = True
        if '@' not in email:
            if not error_occurred:
                messagebox.showwarning(title="Error", message=f"Please Enter Valid {name}")
                error_occurred = True
        else:
            print(f"{name}: {email}")
    def error_gender(self, gender, name):
        global error_occurred
        if gender is None and not error_occurred:
            messagebox.showwarning(title="Error", message=f"Please Select {name}")
            error_occurred = True
        else:
            print(f"{name}: {gender}")
    def error_int(self, widget_entry, name):
        try:
            var = int(widget_entry.get())
            print(f"{name}:{var}")
        except ValueError:
            global error_occurred
            if not error_occurred:
                messagebox.showwarning("Error", f"Please Enter Valid {name}")
                error_occurred = True
    def error_group(self, group, name):
        if group != "Select Group":
            print(f"{name}: {group}")
        else:
            global error_occurred
            if not error_occurred:
                messagebox.showwarning(title="Error", message=f"Please Enter {name}")
                error_occurred = True
    def error_dep(self, dep, name):
        if dep != "Select Department":
            print(f"{name}: {dep}")
        else:
            global error_occurred
            if not error_occurred:
                messagebox.showwarning(title="Error", message=f"Please Enter {name}")
                error_occurred = True

def close_window():
    start_window.destroy()
    
start_window = Tk()

# Get screen dimensions
screen_width = start_window.winfo_screenwidth()
screen_height = start_window.winfo_screenheight()

# Calculate the window position to center it on the screen
window_width = 500
window_height = 225
x_position = (screen_width - window_width) // 2
y_position = (screen_height - window_height) // 2

start_window.geometry(f"{window_width}x{window_height}+{x_position}+{y_position}")
try:
    img = PhotoImage(file="stwin.png")
    label = Label(image=img)
    label.pack()
    start_window.overrideredirect(1)

    # Schedule the close_window function to be called after 3000 milliseconds (3 seconds)
    start_window.after(3000, close_window)
    start_window.mainloop()
except TclError:
    start_window.destroy()
try:
    root = Tk()
    root.wm_iconbitmap("icon.ico")
except TclError:
    root.withdraw()
    messagebox.showerror("Error", "Icon Not Found! Press OK to continue")
    root.deiconify()

admission_form = Form(root, "University Admission Form", "light blue")
admission_form.create_student_information_widgets("light blue")
admission_form.create_academic_record_widgets("light blue")
admission_form.create_department_choice_widgets("light blue")

# bio_data = Form(root, "Bio Data Form", "light blue")
# bio_data.create_student_information_widgets("light blue", "Personal Information")

root.mainloop()
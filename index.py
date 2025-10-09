from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side,PatternFill
import calendar
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from dateutil.relativedelta import relativedelta
from bs4 import BeautifulSoup
import json
from datetime import datetime,timedelta
import tkinter as tk
from tkinter import messagebox
import os



# load_holiday_tojson(2027)
# Styles
header_font=Font(bold=True,size=18)
bold_font = Font(bold=True)
font_weekday = Font(bold=True, size=8)
center_align = Alignment(horizontal="center", vertical="center")

break_fill=PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
exam_fill=PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")
internship_fill=PatternFill(start_color="0000FF", end_color="0000FF", fill_type="solid")
year_end_break_fill=PatternFill(start_color="DDA0DD", end_color="DDA0DD", fill_type="solid")

# Border style
thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
)


sesmesters=[
    {
        "sesmester_name": "1st Semester",
        "exam_week": 1,
        "break_week":1,
    },
    {
        "sesmester_name": "2nd Semester",
        "exam_week": 1,
        "break_week":2,
    },
    {
        "sesmester_name": "3rd Semester",
        "exam_week": 1,
        "break_week":1,
    },
    {
        "sesmester_name": "4th Semester",
        "exam_week": 0,
        "break_week":0,
    },
    {
        "sesmester_name": "5th Semester",
        "exam_week": 0,
        "break_week":0,
    },
]


holiday_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
year_end_holiday=set()
# Constants
weekdays = ['M', 'T', 'W', 'T', 'F', 'S', 'S']
months = [calendar.month_name[i] for i in range(1, 13)]

def parse_holidays(holiday_data, year):
    holiday_map = set()
    for h in holiday_data:
        try:
            dt = datetime.strptime(f"{h['date']} {year}", "%d %b %Y")
            holiday_map.add((dt.month, dt.day))
        except Exception as e:
            print(f"Skipping invalid holiday entry: {h} -> {e}")
    return holiday_map

def parse_holiday_details(holiday_data,month,year):
    holiday_detail=[]
    for h in holiday_data:
        dt = datetime.strptime(f"{h['date']} {year}", "%d %b %Y")
        if dt.month==month:
            holiday_detail.append(f"{h['date']}- {h["holiday"]}")
    
    return holiday_detail
        

# Write a single month block at (start_row, start_col)
def write_month_block(ws, month, start_row, start_col, year,str_start_date,str_end_date):
    title_head=ws.cell(row=1,column=2,value=f"KOLEJ SYNERGY TRAINING CALENDAR {year}")
    ws.merge_cells(start_row=1,start_column=2,end_row=1,end_column=27)
    title_head.font=header_font
    title_head.alignment=center_align
    
    ws.merge_cells(start_row=start_row, start_column=start_col, end_row=start_row, end_column=start_col + 7)
    title_cell = ws.cell(row=start_row, column=start_col, value=month.upper())
    title_cell.font = bold_font
    title_cell.alignment = center_align
    ws.column_dimensions[title_cell.column_letter].width = 5.5

    ws.cell(row=start_row + 1, column=start_col, value='WEEK').font = font_weekday
    for i, day in enumerate(weekdays):
        cell = ws.cell(row=start_row + 1, column=start_col + 1 + i, value=day)
        ws.column_dimensions[cell.column_letter].width = 5.5
        cell.alignment = center_align

    cal = calendar.Calendar(firstweekday=0)
    
    month_index = months.index(month) + 1
    month_days = list(cal.itermonthdays4(year, month_index))
    month_days = [d for d in month_days if d[1] == month_index]

    current_row = start_row + 2
    week_num = 1
    week = [None] * 7
    
    holidays=fetch_pubic_holiday(year)
    holiday_days = parse_holidays(holidays, year)
    
    sesmester_break,sesmesters_exam,sesmesters_intership=highlight_sesmester(str_start_date)
    
    break_days = set()
    for b in sesmester_break:
        i+=1 
        if isinstance(b, dict):
            start = b["start_date"]
            end = b["end_date"]
        else:
            # ed is already a datetime
            start = b
            end = b
        while start < end:
            
            break_days.add(start)
            start += timedelta(days=1)

    
    exam_days = set()
    for ed in sesmesters_exam:
        # print(sesmesters_exam)
        if isinstance(ed, dict):
            start = ed["start_date"]
            end = ed["end_date"]
        else:
            # ed is already a datetime
            start = ed
            end = ed
        # print(start,end)
        while start < end:
            
            exam_days.add(start)
            start += timedelta(days=1)
    
    internship_days=set()
    for intern in sesmesters_intership:
        # print(intern)
        if isinstance(intern, dict):
            start = intern["start_date"]
            end = intern["end_date"]
        else:
            # ed is already a datetime
            start = intern
            end = intern
        # print(start,end)
        while start <= end:
            internship_days.add(start)
            start += timedelta(days=1)
    
    year_end_holiday=year_end_break(year)
    
    
    for day in month_days:
        _, _, d, wd = day
        
        idx = wd
        # print(idx)
        if d == 1 or idx == 0:
            if any(week):
                cell_week = ws.cell(row=current_row, column=start_col, value=f'W{week_num}')
                cell_week.font = font_weekday
                cell_week.border = thin_border
                for i in range(7):
                    val = week[i]
                    cell_day = ws.cell(row=current_row, column=start_col + 1 + i, value=week[i])
                    cell_day.alignment = center_align
                    cell_day.border = thin_border
                    cell_day.font=bold_font
                    if val is not None:
                        current_date = datetime(year, month_index, val)
                        
                        
                        if (month_index, val) in holiday_days:
                            cell_day.fill = holiday_fill
                        if current_date in break_days:
                            cell_day.fill = break_fill
                        elif current_date in exam_days:
                            cell_day.fill = exam_fill
                        elif current_date in internship_days:
                            cell_day.fill = internship_fill
                        elif current_date in year_end_holiday:
                            cell_day.fill = year_end_break_fill
                    # add break and exam period
                    
                    
                current_row += 1
                week_num += 1
            week = [None] * 7
        week[idx] = d

    if any(week):
        cell_week_last = ws.cell(row=current_row, column=start_col, value=f'W{week_num}')
        cell_week_last.font = font_weekday
        cell_week_last.border = thin_border
        for i in range(7):
            val = week[i]
            cell_day_last = ws.cell(row=current_row, column=start_col + 1 + i, value=week[i])
            cell_day_last.font=bold_font
            cell_day_last.alignment = center_align
            cell_day_last.border = thin_border
            if val is not None:
                current_date = datetime(year, month_index, val)
                if (month_index, val) in holiday_days:
                    cell_day_last.fill = holiday_fill
                if current_date in break_days:
                    cell_day_last.fill = break_fill
                elif current_date in exam_days:
                    cell_day_last.fill = exam_fill
                elif current_date in internship_days:
                    cell_day_last.fill = internship_fill
                elif current_date in year_end_holiday:
                    cell_day_last.fill = year_end_break_fill
                
            
        current_row += 1
    
    row_holiday_detail=current_row
    holiday_detail=parse_holiday_details(holidays,month_index,year)
    if holiday_detail!=[]:
        for hd in holiday_detail:
            cell_holiday_detail=ws.cell(row=row_holiday_detail,column=start_col,value=hd)
            row_holiday_detail+=1
    
    return

def year_end_break(year):
    year_end_date=datetime.strptime(f"{year+1}", "%Y")-relativedelta(days=14)
    week_day=year_end_date.weekday()
    holiday=14
    if week_day==0:
        new_break_date=year_end_date
    elif week_day==1:
        new_break_date=year_end_date-timedelta(days=1)
    elif week_day==2:
        new_break_date=year_end_date-timedelta(days=2)
        holiday=12
    elif week_day==3:
        new_break_date=year_end_date+timedelta(days=4)
        holiday=14
    elif week_day==4:
        new_break_date=year_end_date+timedelta(days=3)
        holiday=14
    elif week_day==5:
        new_break_date=year_end_date+timedelta(days=2)
        holiday=14
    elif week_day==6:
        new_break_date=year_end_date+timedelta(days=1)
        holiday=14
    
    
    for i in range(1,holiday):
        year_end_holiday.add(new_break_date)
        new_break_date+=relativedelta(days=1)
    
    return year_end_holiday
    

def highlight_sesmester(start_date="2025-05-02"):
    sesmester_break=[]
    sesmesters_exam=[]
    sesmesters_intership=[]
    
    s_date=datetime.strptime(start_date, "%Y-%m-%d")
    
    
    for i,ses in enumerate(sesmesters):
        semester_date=s_date
        date_after_six_month = semester_date + relativedelta(months=6)
        s_date=date_after_six_month
        year_pre=s_date.year
        
        dec_10 = datetime.strptime(f"{year_pre-1}-12-10", "%Y-%m-%d")
        jan_15 = datetime.strptime(f"{year_pre}-01-15", "%Y-%m-%d")
        no_ses_break=1
        if dec_10 <= s_date <= jan_15:
            no_ses_break=0
        
        if i<=2:
            exam_date,break_date=period_count(date_after_six_month,ses["exam_week"],ses["break_week"],no_ses_break)
            
            sesmester_break.append({
                "start_date":break_date,
                "end_date":break_date+relativedelta(days=7*ses["break_week"] *no_ses_break),
            })
            
            dec_18=datetime.strptime(f"{year_pre-1}-12-18", "%Y-%m-%d")
            dec_31=datetime.strptime(f"{year_pre-1}-12-31", "%Y-%m-%d")
            
            
            
            # start_year_end_break = next(iter(year_end_holiday)) if year_end_holiday else None
           
            if dec_18<=exam_date<=dec_31:
                exam_date-=relativedelta(days=7)
            
            # print(start_year_end_break)
            sesmesters_exam.append({
                "start_date":exam_date,
                "end_date":exam_date+relativedelta(days=7*ses["exam_week"]),
            })
        elif(i==3):
            if date_after_six_month.day>=20:
                internship_start=(date_after_six_month - relativedelta(months=4)+relativedelta(months=1)).replace(day=1)
                end_of_prev_month = ((date_after_six_month+relativedelta(months=1)).replace(day=1) - timedelta(days=1))
            else:
                internship_start = (date_after_six_month - relativedelta(months=4)).replace(day=1)
                end_of_prev_month = (date_after_six_month.replace(day=1) - timedelta(days=1))
            sesmesters_intership.append({
                "start_date":internship_start,
                "end_date":end_of_prev_month,
            })
        
    # print(sesmesters_intership)
    
    return sesmester_break,sesmesters_exam,sesmesters_intership
   
        
        
def period_count(start_date, period_exam, period_break,no_ses_break):
    break_date = start_date - relativedelta(days=7 * period_break*no_ses_break)
    break_date = align_to_monday(break_date)

    exam_date = break_date - relativedelta(days=7 * period_exam)
    exam_date = align_to_monday(exam_date)

    return exam_date, break_date    

def align_to_monday(date_obj):
    weekday = date_obj.weekday()
    if weekday == 5:  # Saturday
        return date_obj + timedelta(days=2)
    elif weekday == 6:  # Sunday
        return date_obj + timedelta(days=1)
    else:  # Mon-Fri -> go back to that week's Monday
        return date_obj - timedelta(days=weekday)
       




def load_holiday_tojson(year):
    options = Options()
    options.add_argument("--load-extension=C:/python/generate_calendar/Access-Control-Allow-Origin---Unblock-master/v3")

    driver = webdriver.Chrome(options=options)

    driver.get(f"https://publicholidays.com.my/penang/{year}-dates/")

    soup = BeautifulSoup(driver.page_source, 'html.parser')
    driver.quit()

    # Parse holidays as before
    holiday_table = soup.find('table')

    holidays = {f'{year}': []}

    for row in holiday_table.find_all('tr')[1:]:
        cells = row.find_all('td')
        
        if len(cells) >= 3:
            date = cells[0].get_text(strip=True)
            day = cells[1].get_text(strip=True)
            name = cells[2].get_text(strip=True)
            
            holidays[f'{year}'].append({'date': date, 'day': day, 'holiday': name})

    # Load existing holidays from the JSON file if it exists
    try:
        with open('holidays.json', 'r') as json_file:
            existing_holidays = json.load(json_file)
    except FileNotFoundError:
        existing_holidays = {}

    # Merge the new holidays with the existing ones
    if f'{year}' in existing_holidays:
        existing_holidays[f'{year}'].extend(holidays[f'{year}'])
    else:
        existing_holidays[f'{year}'] = holidays[f'{year}']

    # Save the updated holidays back to the JSON file
    with open('holidays.json', 'w') as json_file:
        json.dump(existing_holidays, json_file, indent=4)

def fetch_pubic_holiday(year):
    try:
        with open('holidays.json','r') as json_file:
            holidays=json.load(json_file)
    except FileNotFoundError as e:
        print(e)
    
    return holidays[f'{year}']

def exam_detail_list(ws,start_row,start_col,str_start_date,str_end_date):
    
    labels=[
        ("Title?",0),
        ("1st SEMESTER",5),
        ("2nd SEMESTER",5),
        ("3rd  SEMESTER",5),
        ("4th  SEMESTER",5),
        ("5th  SEMESTER",10),
    ]
    
    study_end=str_end_date
    for i,(label,row_use) in enumerate(labels):
        start_row+=row_use
        
        sesmester_break,sesmesters_exam,sesmesters_intership=highlight_sesmester(str_start_date)
        if i==0:
            study_start=datetime.strptime(str_start_date,"%Y-%m-%d").strftime('%d %b %Y').upper()
            study_end_new=datetime.strptime(str_end_date,"%Y-%m-%d").strftime('%d %b %Y').upper()
            ws.cell(row=start_row+1,column=start_col,value=f"START DATE:{study_start}")
            ws.cell(row=start_row+2,column=start_col,value=f"END DATE: {study_end_new}")
        elif i==1:
            study_start=datetime.strptime(str_start_date,"%Y-%m-%d").strftime('%d %b %Y').upper()
            start_date = sesmesters_exam[i-1].get("start_date")
            end_date = sesmesters_exam[i-1].get("end_date")
            
            study_duration=f"{study_start } - {(start_date-relativedelta(days=1)).strftime('%d %b %Y').upper()}"
            ws.cell(row=start_row+1,column=start_col,value=f"{study_duration}")
            cell_exam = f"{start_date.strftime('%d %b %Y').upper()} - {end_date.strftime('%d %b %Y').upper()} EXAM WEEK"
            ws.cell(row=start_row+2,column=start_col,value=cell_exam)
            start_date = sesmester_break[i-1].get("start_date")
            end_date = sesmester_break[i-1].get("end_date")
            if start_date==end_date:
                cell_break = f""
            else:
                cell_break = f"{start_date.strftime('%d %b %Y').upper()} - {end_date.strftime('%d %b %Y').upper()} Semester Break"
            ws.cell(row=start_row+3,column=start_col,value=cell_break)
            
            
        elif i==2:
            start_date = sesmesters_exam[i-1].get("start_date")
            end_date = sesmesters_exam[i-1].get("end_date")
            end_date_prev=sesmesters_exam[i-2].get("end_date")
            study_duration=f"{end_date_prev.strftime('%d %b %Y').upper() } - {(start_date-relativedelta(days=1)).strftime('%d %b %Y').upper()}"
            ws.cell(row=start_row+1,column=start_col,value=f"{study_duration}")
            cell_exam = f"{start_date.strftime('%d %b %Y').upper()} - {end_date.strftime('%d %b %Y').upper()} EXAM WEEK"
            ws.cell(row=start_row+2,column=start_col,value=cell_exam)
            start_date = sesmester_break[i-1].get("start_date")
            end_date = sesmester_break[i-1].get("end_date")
            if start_date==end_date:
                cell_break = f""
            else:
                cell_break = f"{start_date.strftime('%d %b %Y').upper()} - {end_date.strftime('%d %b %Y').upper()} Semester Break"
            cell_break = f"{start_date.strftime('%d %b %Y').upper()} - {end_date.strftime('%d %b %Y').upper()} Semester Break"
            ws.cell(row=start_row+3,column=start_col,value=cell_break)
            
        elif i==3:
            start_date = sesmesters_exam[i-1].get("start_date")
            end_date = sesmesters_exam[i-1].get("end_date")
            end_date_prev=sesmesters_exam[i-2].get("end_date")
            study_duration=f"{end_date_prev.strftime('%d %b %Y').upper() } - {(start_date-relativedelta(days=1)).strftime('%d %b %Y').upper()}"
            ws.cell(row=start_row+1,column=start_col,value=f"{study_duration}")
            cell_exam = f"{start_date.strftime('%d %b %Y').upper()} - {end_date.strftime('%d %b %Y').upper()} EXAM WEEK"
            ws.cell(row=start_row+2,column=start_col,value=cell_exam)
            start_date = sesmester_break[i-1].get("start_date")
            end_date = sesmester_break[i-1].get("end_date")
            if start_date==end_date:
                cell_break = f""
            else:
                cell_break = f"{start_date.strftime('%d %b %Y').upper()} - {end_date.strftime('%d %b %Y').upper()} Semester Break"
            
            ws.cell(row=start_row+3,column=start_col,value=cell_break)
        elif i==4:
            start_date = sesmesters_intership[0].get("start_date")
            end_date = sesmesters_intership[0].get("end_date")
            end_date_prev=sesmesters_exam[i-2].get("end_date")
            study_duration=f"subject tambahan: {end_date_prev.strftime('%d %b %Y').upper() } - {(start_date-relativedelta(days=1)).strftime('%d %b %Y').upper()}"
            ws.cell(row=start_row+1,column=start_col,value=f"{study_duration}")
            cell_internship = f"{start_date.strftime('%d %b %Y').upper()} - {end_date.strftime('%d %b %Y').upper()} "
            ws.cell(row=start_row+2,column=start_col,value="OJT 4 MONTHS")
            ws.cell(row=start_row+3,column=start_col,value=cell_internship).font=bold_font
            ws.cell(row=start_row+4,column=start_col,value="OJT - All Holiday is Depend on Company Internship").font=bold_font
        elif i==5:
            end_date_prev=sesmesters_intership[0].get("end_date")+relativedelta(days=1)
            study_end_date=datetime.strptime(study_end,"%Y-%m-%d").strftime('%d %b %Y').upper()
            study_duration=f"{end_date_prev.strftime('%d %b %Y').upper() } - {study_end_date}"
            ws.cell(row=start_row+1,column=start_col,value=f"{study_duration}")
            ws.cell(row=start_row+3,column=start_col,value=f"FYP duration: {study_duration}")
            ws.cell(row=start_row+5,column=start_col,value=f"PPL TARGET: ").font=bold_font
            ws.cell(row=start_row+6,column=start_col,value=f"* FINAL EXAM TIME  ")
            ws.cell(row=start_row+7,column=start_col,value=f"ANY CHANGED COLLEGE WILL INFORM")
            
        
        cell=ws.cell(row=start_row,column=start_col,value=label)
        ws.merge_cells(start_row=start_row,start_column=start_col,end_row=start_row,end_column=start_col+3)
        cell.fill=PatternFill(start_color='E0E012', end_color='E0E012', fill_type="solid")
    
    
    
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )
    # for row in range(2, start_row + 1):
    #         for col in range(start_col, start_col+4 + 1):
    #             cell = ws.cell(row=row, column=col)
    #             cell.border = thin_border
    
        
    

def create_new_workbook(str_start_date="2025-05-02",str_end_date="2027-05-02",batch=""):

    wb = Workbook()
    wb.remove(wb.active)
    # Helper to extract year from a date string (format: 'YYYY-MM-DD')
    def get_year_from_date(date_str):
        try:
            return datetime.strptime(date_str, "%Y-%m-%d").year
        except Exception:
            return None
    start_year=get_year_from_date(str_start_date)
    end_year=get_year_from_date(str_end_date)
    if start_year is None or end_year is None:
        raise ValueError("Invalid date format. Please enter dates in 'YYYY-MM-DD' format.")
    

    for year in range(int(start_year), int(end_year)+1):
        ws = wb.create_sheet(title=f"{year}")
        try:
            with open('holidays.json', 'r') as json_file:
                existing_holidays = json.load(json_file)
        except FileNotFoundError:
            existing_holidays = {}
            
        if  f'{year}' not in existing_holidays:
            load_holiday_tojson(year)
        
        for idx, month in enumerate(months):
            start_col = 2 + (idx % 3) * 9
            start_row = 3 + (idx // 3) * 12
            write_month_block(ws, month, start_row, start_col, year,str_start_date,str_end_date)
        row=49
        start_col=2
        
        therm_border=border = Border(
            left=Side(style="thick"),
            right=Side(style="thick"),
            top=Side(style="thick"),
            bottom=Side(style="thick")
        )
        labels = [
            ("PUBLIC HOLIDAY",row, start_col + 1, "FFFF00"),
            ("COLLEGE INTERNAL EXAM",row+2, start_col + 1, "ADD8E6"),
            ("SEMESTER BREAK",row, start_col + 10, "90EE90"),
            ("JPK FINAL EXAM",row+2, start_col + 10, "FFA07A"),
            ("YEAR END BREAK",row, start_col +19, "DDA0DD"),
            ("OJT",row+2, start_col + 19, "0000FF")
        ]
        
        
        for i, (label,row, col, color) in enumerate(labels):
            ws.cell(row=row, column=col, value=label)
            color_theam=ws.cell(row=row,column=col-1)
            color_theam.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            color_theam.border=therm_border
        
        exam_detail_list(ws,2,29,str_start_date,str_end_date)

    wb.save(f"Calendar_{batch}_{start_year}_{end_year}_Output.xlsx")
    messagebox.showinfo("Success",f"Calendar_{batch}_{start_year}_{end_year}_Output.xlsx has been created successfully")
    #open excel file
    os.startfile(f"Calendar_{batch}_{start_year}_{end_year}_Output.xlsx")
    
def generate_calendar():
    s_date=start_date.get()
    e_date=end_date.get()
    create_new_workbook(s_date,e_date,batch.get())
    root.destroy()

root=tk.Tk()
root.geometry("300x200")
root.title("Calendar Generator")

label=tk.Label(root,text="Enter start date eg: year-month-day")
label.pack()

start_date=tk.Entry(root)
start_date.pack()

label=tk.Label(root,text="Enter period year eg year-month-day: ")
label.pack()
end_date=tk.Entry(root)
end_date.pack()

tk.Label(root,text="batch").pack()
batch=tk.Entry(root)
batch.pack()

button=tk.Button(root,text="Generate",command=generate_calendar)
button.pack()

root.mainloop()
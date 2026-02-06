import pandas as pd
from datetime import datetime, time
from collections import defaultdict

# Read the Excel file into a pandas DataFrame
df = pd.read_excel('march24.xlsx')

# Parse the "Date/Time" column to extract the date and time separately
# Split the "Date/Time" column into "Date" and "Time" columns
df[['Date', 'Time','Time_suffic']] = df['Date/Time'].str.split(' ', expand=True)

# Remove any leading or trailing whitespace from the "Time" column
df['Time'] = df['Time'] + df['Time_suffic']
df.drop(columns=['Time_suffic'], inplace=True)
df.drop(columns=['Date/Time'], inplace=True)

# Function to convert date string to day of the week
def get_day_of_week(date_str):
    date_obj = datetime.strptime(date_str, "%m/%d/%Y")
    return date_obj.strftime("%A")  # Return the full name of the day of the week

# Function to process time entries for an employee
def process_times_in(entries):
    if len(entries) == 1:
        return entries[0]
    elif len(entries) > 1:
        times = sorted(entries, key=lambda x: datetime.strptime(x, "%I:%M:%S%p"))  # Sort entries by time
        return times[0]
    else:
        return ''
    
def process_times_out(entries):
    if len(entries) > 1:
        times = sorted(entries, key=lambda x: datetime.strptime(x, "%I:%M:%S%p"))  # Sort entries by time
        return times[-1]
    else:
        return ''
    
def process_times_log(entries):
    if len(entries) > 2:
        times = sorted(entries, key=lambda x: datetime.strptime(x, "%I:%M:%S%p"))  # Sort entries by time
        log_times = [entry for entry in times[1:-1]]  # Exclude first and last times for log entries
        return log_times
    else:
        return ''

# Group entries by Employee Code and Date
grouped_entries = defaultdict(lambda: {"Department": None, "Name": None, "Date": None, "Day": None, "Times": []})
for index, row in df.iterrows():
    key = (row["Emplyee_Code"], row["Date"])
    grouped_entries[key]["Emplyee_Code"] = row["Emplyee_Code"]
    grouped_entries[key]["Department"] = row["Department"]
    grouped_entries[key]["Name"] = row["Name"]
    grouped_entries[key]["Date"] = row["Date"]
    grouped_entries[key]["Day"] = get_day_of_week(row["Date"])
    grouped_entries[key]["Times"].append(row["Time"])

def count_late_time(time_str, threshold_str):
    if time_str:
        # Convert time strings to datetime objects
        time = datetime.strptime(time_str, "%I:%M:%S%p")
        threshold = datetime.strptime(threshold_str, "%I:%M:%S%p")

        # Define the threshold time for late count (e.g., 9:20 AM)
        late_threshold = datetime.strptime("09:20:00AM", "%I:%M:%S%p")

        # Check if the time is later than the threshold
        if time > late_threshold:
            # Calculate the difference between the time and threshold
            late_time = time - threshold
            hours, remainder = divmod(late_time.total_seconds(), 3600)
            minutes, seconds = divmod(remainder, 60)
            # Format the time difference in the desired format
            return "{:02d}:{:02d}:{:02d}".format(int(hours), int(minutes), int(seconds))
        else:
            return ''  # If not late, return 0
    else:
        return ''

def count_early_time(time_str, threshold_str):
    if time_str:
        # Convert time strings to datetime objects
        time = datetime.strptime(time_str, "%I:%M:%S%p")
        threshold = datetime.strptime(threshold_str, "%I:%M:%S%p")

        # Define the threshold time for early count (e.g., 5:50 AM)
        early_threshold = datetime.strptime("05:50:00PM", "%I:%M:%S%p")

        # Check if the time is earlier than the threshold
        if time < early_threshold:
            # Calculate the difference between the threshold and the time
            early_time = threshold - time
            hours, remainder = divmod(early_time.total_seconds(), 3600)
            minutes, seconds = divmod(remainder, 60)
            # Format the time difference in the desired format
            return "{:02d}:{:02d}:{:02d}".format(int(hours), int(minutes), int(seconds))
        else:
            return ''  # If not early, return 0
    else:
        return ''  # If not early, return 0

def calculate_working_hours(start_time_str, end_time_str):
    if start_time_str and end_time_str:
        # Convert time strings to datetime objects
        start_time = datetime.strptime(start_time_str, "%I:%M:%S%p")
        end_time = datetime.strptime(end_time_str, "%I:%M:%S%p")

        # Calculate the time difference
        time_difference = end_time - start_time

        # Convert the time difference to hours, minutes, and seconds
        hours, remainder = divmod(time_difference.total_seconds(), 3600)
        minutes, seconds = divmod(remainder, 60)

        # Format the working hours
        return "{:02d}:{:02d}:{:02d}".format(int(hours), int(minutes), int(seconds))
    else:
        return ''

def calculate_status(start_time_str, end_time_str):
    if start_time_str and end_time_str:
        return 'Present'
    else:
        return 'Absent'
    
late_threshold_str = "09:20:00AM"
early_threshold_str = "05:50:00PM"

modified_entries = []
for employee_code, entries in grouped_entries.items():
    print(entries)
    in_time = process_times_in(entries["Times"])
    out_time = process_times_out(entries["Times"])
    log_time = process_times_log(entries["Times"])
    # for entry in entries:
    modified_entries.append({
        "Emplyee_Code": employee_code[0],
        "Department": entries["Department"],
        "Name": entries["Name"],
        "Date": entries["Date"],
        "Day": get_day_of_week(entries["Date"]),
        "Times": entries["Times"],
        "in": in_time,
        "out": out_time,
        "log": log_time,
        "Late" : count_late_time(in_time ,late_threshold_str),
        "Early" : count_early_time(out_time ,early_threshold_str),
        "working_hour" : calculate_working_hours(in_time ,out_time),
        "status" : calculate_status(in_time ,out_time) ,
    })

# Print the modified entries
df_modified = pd.DataFrame(modified_entries)

# Save the DataFrame to an Excel file
df_modified.to_excel('march24_updated.xlsx', index=False)

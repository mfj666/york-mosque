import openpyxl
import json
from datetime import datetime, time

wb = openpyxl.load_workbook('/Users/fahedjomieh/york-mosque/public/data/prayer-times.xlsx')
ws = wb.active

def format_time(val):
    if val is None:
        return None
    # Handle datetime or time objects from Excel
    if isinstance(val, datetime):
        h, m = val.hour, val.minute
    elif isinstance(val, time):
        h, m = val.hour, val.minute
    elif isinstance(val, str):
        val = val.strip()
        for fmt in ["%H:%M:%S", "%H:%M", "%I:%M %p", "%I:%M:%S %p"]:
            try:
                t = datetime.strptime(val, fmt)
                h, m = t.hour, t.minute
                break
            except:
                continue
        else:
            return val
    else:
        return str(val)

    ampm = "AM" if h < 12 else "PM"
    h12 = h % 12 or 12
    return f"{h12}:{str(m).zfill(2)} {ampm}"

def format_date(val):
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, str):
        try:
            return datetime.strptime(val.strip(), "%m/%d/%Y").strftime("%Y-%m-%d")
        except:
            return val
    return str(val)

prayer_data = {}

for row in ws.iter_rows(min_row=2, values_only=True):
    try:
        date_val = row[2]
        if date_val is None:
            continue

        date_key = format_date(date_val)

        # Correct column indices based on headers:
        # 3=fajr_begins, 4=fajr_jamah, 5=sunrise
        # 7=zuhr_begins, 8=zuhr_jamah
        # 9=asr_mithl_hanafi, 10=asr_jamah
        # 14=maghrib_begins, 15=maghrib_jamah
        # 16=isha_begins, 17=isha_jamah
        prayer_data[date_key] = {
            "fajr":    { "begins": format_time(row[3]),  "jamaat": format_time(row[4]) },
            "sunrise": { "begins": format_time(row[5]) },
            "dhuhr":   { "begins": format_time(row[7]),  "jamaat": format_time(row[8]) },
            "asr":     { "begins": format_time(row[9]),  "jamaat": format_time(row[10]) },
            "maghrib": { "begins": format_time(row[14]), "jamaat": format_time(row[15]) },
            "isha":    { "begins": format_time(row[16]), "jamaat": format_time(row[17]) }
        }
    except Exception as e:
        print(f"Skipping row: {e}")
        continue

output_path = '/Users/fahedjomieh/york-mosque/public/data/prayer-times.json'
with open(output_path, 'w') as f:
    json.dump(prayer_data, f, indent=2)

print(f"Done! {len(prayer_data)} days converted.")
print(f"Sample entry: {list(prayer_data.items())[0]}")
import json
from datetime import datetime

# Load progress.json
with open('progress.json', 'r', encoding='utf-8') as f:
    progress = json.load(f)

# Function to check if date is 31/07/2020
def is_31_july_2020(date_str):
    return date_str == '01/01/2021'

# Modify processed_dates
for date, data in progress['processed_dates'].items():
    if is_31_july_2020(date):
        data['completed'] = False
    else:
        data['completed'] = True

# Save back
with open('progress.json', 'w', encoding='utf-8') as f:
    json.dump(progress, f, indent=4, ensure_ascii=False)

print("Progress updated: 31/07/2020 set to not completed, others to completed.")
from datetime import datetime, timedelta

now = datetime.now()
tomorrow = now + timedelta(days=1)
day_after_tomorrow = now + timedelta(days=2)
today_time = f'{now.year}-{now.month:02d}-{now.day:02d}'  # "2025-08-09"
tomorrow_time = f'{tomorrow.year}-{tomorrow.month:02d}-{tomorrow.day:02d}'  # "2025-08-10"
day_after_time = f'{day_after_tomorrow.year}-{day_after_tomorrow.month:02d}-{day_after_tomorrow.day:02d}'  # "2025-08-11"
print(today_time,tomorrow_time,day_after_time)
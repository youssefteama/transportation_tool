import pandas as pd
import requests
from geopy.distance import geodesic

# GraphHopper API key (Replace with your own key)
GRAPHHOPPER_API_KEY = "71f6e715-5985-42f8-a794-b50ba906cad6"

# Parameters
MAX_DISTANCE = 7  # Max distance in km
COMPANY_LOCATION = (30.075146490255054, 31.02023662647301)  # Replace with actual coordinates

# Load employee data
df = pd.read_csv("people.csv", encoding="utf-8")
df.columns = df.columns.str.strip()  # Remove extra spaces from column names

# Identify the correct "Location" column
location_column = next((col for col in df.columns if "Location" in col), None)
if location_column is None:
    raise ValueError("No 'Location' column found in the CSV file.")

# Split "Location" into "Latitude" and "Longitude"
df[['Latitude', 'Longitude']] = df[location_column].str.split(',', expand=True).astype(float)

# Validate column names
expected_columns = {"Employee name", "Latitude", "Longitude", "Shift", "Days"}
if not expected_columns.issubset(set(df.columns)):
    raise ValueError(f"CSV file is missing expected columns: {expected_columns - set(df.columns)}")

# Function to get route distance using GraphHopper
def get_route_distance(coord1, coord2):
    url = f"https://graphhopper.com/api/1/route?key={GRAPHHOPPER_API_KEY}&point={coord1[0]},{coord1[1]}&point={coord2[0]},{coord2[1]}&vehicle=car&type=json"
    try:
        response = requests.get(url).json()
        return response["paths"][0]["distance"] / 1000  # Convert meters to km
    except:
        return float("inf")  # Large value if no route found

# Group employees by days
employee_groups = {day: [] for day in ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]}
for _, row in df.iterrows():
    for day in row["Days"].replace(" and", "").split(","):
        day = day.strip()
        if day in employee_groups:
            employee_groups[day].append((row["Employee name"], (row["Latitude"], row["Longitude"])))

# Function to assign employees into groups based on proximity
def assign_groups(employees):
    groups = []
    while employees:
        employee = employees.pop(0)
        group = [employee]
        for other in employees[:]:  # Iterate over a copy
            if get_route_distance(employee[1], other[1]) <= MAX_DISTANCE:
                group.append(other)
                employees.remove(other)
                if len(group) >= 7:  # Max group size is 7 (bus)
                    break
        groups.append(group)
    return groups

# Process each day's assignments
grouped_data = {}
for day, employees in employee_groups.items():
    groups = assign_groups(employees)
    grouped_data[day] = []
    car_count, bus_count = 1, 1
    for group in groups:
        vehicle_type = "Car" if len(group) <= 3 else "Bus"
        group_name = f"{vehicle_type} {car_count if vehicle_type == 'Car' else bus_count}"
        if vehicle_type == "Car":
            car_count += 1
        else:
            bus_count += 1
        for emp in group:
            grouped_data[day].append([group_name, emp[0]])

# Save results to an Excel file with multiple sheets (one per day)
with pd.ExcelWriter("carpooling_groups.xlsx") as writer:
    for day, data in grouped_data.items():
        pd.DataFrame(data, columns=["Group", "Employee Name"]).to_excel(writer, sheet_name=day, index=False)

print("Grouping complete. Output saved to carpooling_groups.xlsx")

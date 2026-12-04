#%% import all the libraries 
import arcpy
import pandas as pd
from pathlib import Path

# create output folder path and all the paths to retrieve data and save script
script_dir = Path(__file__).resolve().parent
parent_dir = script_dir.parent
aprx_path = parent_dir / "CoralBleachingV02.aprx"
data_folder = parent_dir / "data_cleaned"
out_folder = parent_dir / "outputs"
map_name = "Lews3"

print(data_folder)
print([p.name for p in data_folder.glob("*.shp")])

# creating a dictionary to store file names and their corresponding dates
surveys = {
    "2023-08-23": "P_LR_Aug_23_23_cleaned02.shp",
    "2024-01-20": "P_LR3_Jan_20_24_cleaned02.shp",
    "2024-11-04": "P_LR3_Nov_4_24_cleaned02.shp",
}

class_field = "Class"
classes = ["palmata", "palmata bleached", "other"]
live_classes = ["palmata", "palmata bleached"]
live_label = "Live coral (palmata + bleached)"

out_sr = arcpy.SpatialReference(32620)
arcpy.env.overwriteOutput = True
out_gdb = parent_dir / "CoralBleachingV02.gdb"


#%% creating function to calculate area and fix geometry
def area_where(fc, where):
    total = 0
    for row in arcpy.da.SearchCursor(fc, ['SHAPE@AREA'], where):
        total += row[0]
    return total

def fix(tag, shp_name):
    out = str(out_gdb / f"fix_{tag.replace('-', '_')}")
    arcpy.management.Project(str(data_folder / shp_name), out, out_sr)
    arcpy.management.RepairGeometry(out)
    return out


#%%
# Area and percent of total for every date
records = []
for dates, layer in surveys.items():
    clean = fix(dates, layer)
    areas = {cls: area_where(clean, f"{class_field} = '{cls}'") for cls in classes}
    total = sum(areas.values())
    areas[live_label] = areas["palmata"] + areas["palmata bleached"]
    areas["Total"] = total

    for cls, a in areas.items():
        records.append({"Date": dates, "Class": cls, "Area_m2": a,
                        "Pct_of_total": 100 * a / total})

df = pd.DataFrame(records)

#%%
# Change between dates, per class (negative = loss)
g = df.groupby("Class", sort=False)["Area_m2"]
prev = g.shift()
first = g.transform("first")

df["Change_m2_vs_prev"] = df["Area_m2"] - prev
df["Pct_change_vs_prev"] = 100 * (df["Area_m2"] - prev) / prev.where(prev != 0)
df["Pct_change_vs_first"] = 100 * (df["Area_m2"] - first) / first.where(first != 0)
df.loc[df["Date"] == next(iter(surveys)), "Pct_change_vs_first"] = None

df = df.round(2)
print(df.to_string(index=False))

#%%
# Write to Excel: long summary + area-by-date overview
xlsx_path = out_folder / "palmata_class_area_change_LR3.xlsx"

wide = df.pivot(index="Class", columns="Date", values="Area_m2")
wide = wide.reindex(df["Class"].unique())        # keep class order

def tidy(ws):
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "B2"
    for col in ws.columns:
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
        ws.column_dimensions[col[0].column_letter].width = width

with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Summary", index=False)
    wide.to_excel(writer, sheet_name="Area_m2_by_date")
    tidy(writer.sheets["Summary"])
    tidy(writer.sheets["Area_m2_by_date"])

print(f"\nWrote {xlsx_path}")
print(f"Projected copies saved in {out_gdb}")
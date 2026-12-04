#%%
import arcpy
import pandas as pd
from pathlib import Path
from openpyxl.styles import Font

try:
    script_dir = Path(__file__).resolve().parent
except NameError:                      # running cells in the Interactive Window
    script_dir = Path.cwd()
parent_dir = script_dir.parent
aprx_path = parent_dir / "CoralBleachingV02.aprx"   # <- check this matches your project
data_folder = parent_dir / "data_cleaned"
out_folder = parent_dir / "outputs"
map_name = "Lews3"

# Survey date -> shapefile name in data_cleaned, oldest first
surveys = {
    "2023-08-23": "P_LR3_Aug_23_23_cleaned02.shp",
    "2024-01-20": "P_LR3_Jan_20_24_cleaned02.shp",
    "2024-11-04": "P_LR3_Nov_4_24_cleaned02.shp",
}

class_field = "Class"
classes = ["palmata", "palmata bleached", "other"]
live_classes = ["palmata", "palmata bleached"]
live_label = "Live coral (palmata + bleached)"

out_sr = arcpy.SpatialReference(32620)   # WGS 84 / UTM 20N, area in m2
arcpy.env.overwriteOutput = True

#%%
aprx = arcpy.mp.ArcGISProject(str(aprx_path))
out_gdb = aprx.defaultGeodatabase
the_map = aprx.listMaps(map_name)[0]
out_folder.mkdir(exist_ok=True)
print(f"Project:    {aprx_path}\nData:       {data_folder}\nOutput GDB: {out_gdb}\n")
print("Shapefiles found:", sorted(p.name for p in data_folder.glob("*.shp")), "\n")

#%%
def resolve(name):
    """Find a shapefile in data_cleaned; fall back to a map layer of the same name."""
    shp = data_folder / name
    if arcpy.Exists(str(shp)):
        return str(shp)
    hits = the_map.listLayers(Path(name).stem)
    if hits:
        return hits[0].dataSource
    raise ValueError(f"'{name}' not found in {data_folder} or in map '{map_name}'")

def area_where(fc, where):
    """Sum of polygon areas (m2) matching the query."""
    with arcpy.da.SearchCursor(fc, ["SHAPE@AREA"], where) as cur:
        return sum(a for (a,) in cur)

def prep(tag, src):
    """Project to UTM 20N and repair geometry."""
    print(f"[{tag}] projecting and repairing")
    out = str(Path(out_gdb) / f"prep_{tag.replace('-', '_')}")
    arcpy.management.Project(src, out, out_sr)
    arcpy.management.RepairGeometry(out)
    return out

#%%
# Area and percent of total for every date
records = []
for tag, layer in surveys.items():
    clean = prep(tag, resolve(layer))

    areas = {cls: area_where(clean, f"{class_field} = '{cls}'") for cls in classes}
    total = sum(areas.values())
    areas[live_label] = sum(areas[c] for c in live_classes)
    areas["Total"] = total

    for cls, a in areas.items():
        records.append({"Date": tag, "Class": cls, "Area_m2": a,
                        "Pct_of_total": 100 * a / total if total else None})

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
import re
import zipfile

z = zipfile.ZipFile(r"C:\Users\SCAD\AppData\Local\Temp\islad_test_copy.xlsx")
for n in z.namelist():
    if re.match(r"xl/worksheets/sheet\d+\.xml$", n):
        x = z.read(n).decode("utf-8")
        n14 = len(re.findall(r"x14:dataValidation\b", x))
        ext = "extLst" in x
        dv = len(re.findall(r"<dataValidation\b", x))
        print(f"{n}: x14={n14} std={dv} ext={ext}")

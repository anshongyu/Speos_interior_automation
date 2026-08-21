# Python Script, API Version = V261
import clr
import os
import System

doc_path = DocumentHelper.GetActiveDocument().Path
work_directory = os.path.dirname(doc_path) + "\\"
speos_dir = os.path.join(work_directory, "SPEOS input files")
print("Work directory:", work_directory)

clr.AddReference("Microsoft.Office.Interop.Excel")
import Microsoft.Office.Interop.Excel as Excel
# Application is abstract in newer interop; use Activator + ProgID instead
myExcel = System.Activator.CreateInstance(System.Type.GetTypeFromProgID("Excel.Application"))
myExcel.Visible = True
work_book_name = os.path.normpath(os.path.join(speos_dir, "Materials.xlsx"))
print("Excel file:", work_book_name)
if not os.path.exists(work_book_name):
    myExcel.Quit()
    raise IOError("Cannot find: " + work_book_name)
workbook = myExcel.Workbooks.Open(work_book_name)
Material_Sheet = workbook.Worksheets[1]


def find_component(name):
    """Find a root-level component whose part name matches."""
    for comp in GetRootPart().Components:
        if comp.Content.Master.Name == name:
            return comp
    return None


i = 2
while Material_Sheet.Rows[i].Value2[0, 0] != "End":
    OP_Name  = Material_Sheet.Rows[i].Value2[0, 0]
    FOP_Name = Material_Sheet.Rows[i].Value2[0, 1]
    VOP_Name = Material_Sheet.Rows[i].Value2[0, 2]
    SOP_Name = Material_Sheet.Rows[i].Value2[0, 3]
    print(OP_Name, FOP_Name, VOP_Name, SOP_Name)

    material = SpeosSim.Material.Create()
    material.Name = OP_Name

    # Assign geometry from the matching component
    comp = find_component(OP_Name)
    if comp is not None:
        material.VolumeGeometries.Set(Selection.Create(comp).Items)
    else:
        print("WARNING: component not found for", OP_Name)

    # Set VOP (skip when FOP_Name == "True" = face-only material)
    if FOP_Name != "True":
        if "Opaque" in VOP_Name:
            material.VOPType = SpeosSim.Material.EnumVOPType.Opaque
        elif "Optic" in VOP_Name:
            material.VOPType = SpeosSim.Material.EnumVOPType.Optic
            material.VOPIndex = 1.5
        else:
            material.VOPType = SpeosSim.Material.EnumVOPType.Library
            material.VOPLibrary = os.path.join(speos_dir, VOP_Name)

    # Set SOP
    if "Mirror" in SOP_Name:
        material.SOPType = SpeosSim.Material.EnumSOPType.Mirror
        Start = SOP_Name.find("Mirror") + 6
        material.SOPReflectance = int(SOP_Name[Start:])
    elif "Optical Polished" in SOP_Name:
        material.SOPType = SpeosSim.Material.EnumSOPType.OpticalPolished
    else:
        material.SOPType = SpeosSim.Material.EnumSOPType.Library
        material.SOPLibrary = os.path.join(speos_dir, SOP_Name)

    i += 1

myExcel.Quit()

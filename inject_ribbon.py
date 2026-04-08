"""
inject_ribbon.py - Injects customUI14.xml into a .pptm file.
Usage: python inject_ribbon.py <path-to.pptm> <path-to-customUI14.xml>

Rewrites the ZIP cleanly (avoids ZipArchive update-mode corruption).
"""
import zipfile, os, sys

pptm_path = sys.argv[1]
xml_path  = sys.argv[2]
tmp_path  = pptm_path + ".tmp"

with open(xml_path, "rb") as f:
    xml_bytes = f.read()

with zipfile.ZipFile(pptm_path, "r") as zin:
    root_rels = zin.read("_rels/.rels").decode("utf-8")
    ct_xml    = zin.read("[Content_Types].xml").decode("utf-8")

    # 1) Add customUI relationship to package-level _rels/.rels
    cui_rel = (
        '<Relationship Id="rCustomUI" '
        'Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" '
        'Target="customUI/customUI14.xml" />'
    )
    if "rCustomUI" not in root_rels:
        root_rels = root_rels.replace("</Relationships>", f"  {cui_rel}\n</Relationships>")

    # 2) Add content type override
    cui_ct = '<Override PartName="/customUI/customUI14.xml" ContentType="application/xml" />'
    if "customUI14" not in ct_xml:
        ct_xml = ct_xml.replace("</Types>", f"  {cui_ct}\n</Types>")

    # 3) Write fresh ZIP
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            name = item.filename
            if name == "_rels/.rels":
                zout.writestr(item, root_rels.encode("utf-8"))
            elif name == "[Content_Types].xml":
                zout.writestr(item, ct_xml.encode("utf-8"))
            elif name.startswith("customUI/"):
                pass  # will be added fresh below
            else:
                zout.writestr(item, zin.read(name))

        zout.writestr("customUI/customUI14.xml", xml_bytes)

os.replace(tmp_path, pptm_path)
print("Ribbon injected successfully into", os.path.basename(pptm_path))

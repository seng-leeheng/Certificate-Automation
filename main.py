import csv
import os
import win32com.client

def main():
    honourees = load_csv("name.csv")

    ps = win32com.client.Dispatch("Photoshop.Application")
    ps.Visible = True 

    try:
        doc = ps.Application.ActiveDocument
    except Exception as e:
        print("Error: No active document in Photoshop.")
        print("Please open your certificate template PSD file in Photoshop before running this script.")
        return

    for h in honourees:
        if h["name"].strip() != "":
            process_honouree(ps, doc, h)


def process_honouree(ps, doc, honouree):
    details = doc.LayerSets["Details"]
    nameLayer = details.ArtLayers["Name"]
    capacityLayer = details.ArtLayers["Capacity"]
    roleLayer = details.ArtLayers["Role"]

    nameLayer.TextItem.Contents = honouree["name"]
    capacityLayer.TextItem.Contents = honouree["capacity"]

    if honouree["gender"] == "his":
        role_text = (
            "In Recognition Of His Faithful Stewardship "
            "In The Kingdom of Northumbria as a"
        )
    else:
        role_text = (
            "In Recognition Of Her Faithful Stewardship "
            "In The Kingdom of Northumbria as a"
        )

    roleLayer.TextItem.Contents = role_text
    
    save_png(ps, doc, honouree["name"])


def load_csv(path):
    honourees = []
    with open(path, newline='', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            hon = {k.strip(): (v.strip() if v is not None else "") for k, v in row.items()}
            if hon.get("name", "").strip() == "":
                continue
            honourees.append(hon)
    return honourees


def save_png(ps, doc, name):
    output_dir = os.path.join(doc.Path, "Certificates")
    os.makedirs(output_dir, exist_ok=True)

    filename = os.path.join(output_dir, f"{name}.png")

    png_options = win32com.client.Dispatch("Photoshop.PNGSaveOptions")
    png_options.Interlaced = False

    doc.SaveAs(filename, png_options, True, 2)


if __name__ == "__main__":
    main()

import pandas as pd

def generate_sector_prompt(excel_path="SectorSubsector.xlsx", out_path="prompts/prompt_sector_subsector.txt"):
    df = pd.read_excel(excel_path)
    text = "Here is the authoritative LBSNAA classification matrix.\n\n"
    for sector, group in df.groupby("Sector"):
        text += f"{sector}:\n"
        for sub in group["Sub-sector"]:
            text += f"  - {sub}\n"
        text += "\n"
    text += "Select exactly ONE Sector and ONE Sub-sector from this list.\nDo not invent new ones.\n"
    open(out_path, "w", encoding="utf-8").write(text)
    print(f"✅ Sector/Subsector prompt updated: {out_path}")

if __name__ == "__main__":
    generate_sector_prompt()

# APA Three-Line Tables (Excel/Word) Batch Conversion  

The scripts in this folder convert table styles in **`.xlsx` / `.docx`** files to the **APA three-line tables** commonly used in academic papers:  

- Only retain the **top border, the separator line below the header row(s), and the bottom border**  
- Remove **all vertical borders** and other inner borders  

## Usage (Windows / PowerShell)  

1. Drag the target Excel or Word to the folder,
2. Open PowerShell in the folder and run:  

```powershell
python -m pip install -r requirements.txt
python .\apa_three_line_tables.py . --header-rows 1
```  

If your table header has 2 rows, modify it to:  

```powershell
python .\apa_three_line_tables.py . --header-rows 2
```  

## Important Notes  

- The script will **overwrite the original files directly** (it is recommended to back up files or copy the folder first before running the script).  
- For `.xlsx` files: Apply the three-line table style to the "used range" of each worksheet (the first row is treated as the 1st header row).  
- For `.docx` files: Apply the three-line table style to all tables in the document (the first row is treated as the 1st header row).  
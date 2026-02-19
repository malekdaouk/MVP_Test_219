from pathlib import Path
from io import BytesIO

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

BASE_DIR = Path(__file__).resolve().parent
OBS = BASE_DIR / "Observations"
OBS.mkdir(exist_ok=True)


# -------------------------------------------------
# APPLY POWERPOINT BUILT-IN TABLE STYLE (NAVY)
# -------------------------------------------------
def apply_table_style(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    style = tblPr.xpath("./a:tableStyleId")
    if style:
        style[0].text = "{5940675A-B579-460E-94D1-54222C63F5DA}"


# -------------------------------------------------
# INSERT DATAFRAME INTO A GIVEN SLIDE
# -------------------------------------------------
def paste_df_to_slide(slide, df, left_inch, top_inch):

    rows = df.shape[0] + 1
    cols = df.shape[1]

    table = slide.shapes.add_table(
        rows, cols,
        Inches(left_inch), Inches(top_inch),
        Inches(8), Inches(5)
    ).table

    apply_table_style(table)

    # row heights
    for r in range(rows):
        table.rows[r].height = Pt(14)

    # HEADER
    for col_idx, col_name in enumerate(df.columns):
        cell = table.cell(0, col_idx)
        cell.text = str(col_name)
        p = cell.text_frame.paragraphs[0]
        p.font.bold = True
        p.font.size = Pt(11)
        p.font.color.rgb = RGBColor(255, 255, 255)

    # BODY
    for row_idx, row in enumerate(df.itertuples(), start=1):
        for col_idx, value in enumerate(row[1:]):
            cell = table.cell(row_idx, col_idx)
            cell.text = str(value)

            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(9)
            p.font.color.rgb = RGBColor(0, 0, 0)

            bold_flag = any(
                "total" in str(v).lower() and ":" in str(v)
                for v in row[1:]
            ) or any(
                x.lower() in str(v).lower()
                for v in row[1:]
                for x in ["Cyclical Exposure","Sensitive Exposure","Defensive Exposure"]
            )

            p.font.bold = bold_flag


# -------------------------------------------------
# APPEND TEMPLATE SLIDES SAFELY (NO MASTER DUPLICATE)
# -------------------------------------------------
def append_template(prs, template_name):

    template_path = OBS / template_name
    if not template_path.exists():
        raise FileNotFoundError(template_path)

    temp = Presentation(template_path)

    for slide in temp.slides:
        blank = prs.slides.add_slide(prs.slide_layouts[6])

        for shape in slide.shapes:
            blank.shapes._spTree.insert_element_before(
                shape.element, 'p:extLst'
            )


# -------------------------------------------------
# BUILD FULL REPORT
# RETURNS BYTES (FOR STREAMLIT DOWNLOAD)
# -------------------------------------------------
def build_ppt(results):

    prs = Presentation()

    # Cover / intro slides
    append_template(prs, "Intro.pptx")

    # Example data slides (add more later same pattern)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    paste_df_to_slide(slide, results["taxable_bonds_in_nq"], 0.4, 1.3)

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    paste_df_to_slide(slide, results["tax_cost_ratio"], 0.4, 1.3)

    # Ending slides
    append_template(prs, "Disclosures.pptx")

    # save to memory instead of disk
    buffer = BytesIO()
    prs.save(buffer)
    buffer.seek(0)

    print("PPT READY")
    return buffer
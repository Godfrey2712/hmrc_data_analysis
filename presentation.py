from pptx import Presentation
from pptx.util import Inches, Pt
from pathlib import Path

# Paths
output_dir = Path("/home/godfrey/Desktop/HMRC_Data_Analysis/analysis_output")
output_dir.mkdir(parents=True, exist_ok=True)  # ✅ ensure directory exists
pptx_path = output_dir / "HMRC_Analysis_Summary.pptx"

# Create presentation
prs = Presentation()

# Slide 1 – Title
slide_layout = prs.slide_layouts[0]  # Title slide
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "Business Incorporation & Turnover Trends"
subtitle.text = "HMRC Dataset Analysis\nTrends in turnover, incorporation timing, company closures, and regional activity"

# Helper function
def add_slide(title_text, bullets, image_path=None):
    slide_layout = prs.slide_layouts[1]  # Title + Content
    slide = prs.slides.add_slide(slide_layout)
    title = slide.shapes.title
    content = slide.placeholders[1]
    title.text = title_text

    tf = content.text_frame
    tf.clear()
    for bullet in bullets:
        p = tf.add_paragraph()
        p.text = bullet
        p.font.size = Pt(18)

    if image_path and Path(image_path).exists():
        left = Inches(5.5)
        top = Inches(1.5)
        height = Inches(3.5)
        slide.shapes.add_picture(str(image_path), left, top, height=height)

# Slides
add_slide(
    "Sector Consistency in Turnover (Q1)",
    [
        "Year-on-year turnover growth calculated for each company",
        "Aggregated by sector (Company Type)",
        "Farming sector shows most consistent growth (lowest variability)",
    ],
    output_dir / "sector_consistency_scatter.png",
)

add_slide(
    "Incorporation Trends (Q2)",
    [
        "Most incorporations occur in March",
        "Pattern differs across company types (e.g., Education vs. Construction)",
    ],
    output_dir / "incorporation_by_month.png",
)

add_slide(
    "Closed Companies Over Time (Q3)",
    [
        "Number of closed companies stable until 2019",
        "Sharp increase after 2020 (pandemic impact)",
    ],
    output_dir / "closed_companies_by_year.png",
)

add_slide(
    "Regional Active Company Trends (Q4)",
    [
        "Active companies grouped by Postcode_area + year",
        "Growth differs across regions (some expansion, some decline)",
        "Useful for economic comparisons between areas",
    ],
    output_dir / "active_by_area_year.png",
)

# Save pptx
prs.save(pptx_path)
print(f"✅ PowerPoint saved at: {pptx_path}")

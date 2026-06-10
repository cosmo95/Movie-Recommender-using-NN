import os
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def set_cell_background(cell, color_hex):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    tc_pr.append(shd)

def create_movie_report():
    doc = Document()
    
    # Standard 1-inch margins
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    # Base typography tracking
    style_normal = doc.styles['Normal']
    font = style_normal.font
    font.name = 'Arial'
    font.size = Pt(11)

    # --- TITLE LAYER ---
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.add_run("PROJECT ENGINEERING REPORT\nNEURAL EMBEDDING MOVIE RECOMMENDER")
    title_run.font.name = 'Arial'
    title_run.font.size = Pt(22)
    title_run.bold = True
    
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_run = subtitle.add_run("Collaborative Filtering Pipeline Utilizing Multi-Dimensional Latent Vectors")
    sub_run.font.size = Pt(12)
    sub_run.italic = True
    
    doc.add_paragraph("-" * 80)

    # --- SECTION 1 ---
    h1 = doc.add_heading(level=1)
    h1_run = h1.add_run("1. Executive Project Summary")
    h1_run.font.name = 'Arial'
    h1_run.bold = True
    
    doc.add_paragraph(
        "The Neural Embedding Movie Recommender project establishes a baseline collaborative filtering framework "
        "engineered to uncover hidden human preference patterns across large-scale entertainment catalogs. "
        "The core objective was to move past basic keyword filtering algorithms and transition into multi-dimensional latent space representations. "
        "By utilizing the classic MovieLens 100K transactional database, the engine transforms historical movie ratings into continuous mathematical vectors. "
        "This project successfully simulates the internal preference matching capabilities utilized by commercial entertainment services like Netflix, "
        "demonstrating how machine learning can automatically discover sophisticated user profiles through pure geometric vector alignments."
    )

    # --- SECTION 2 ---
    h2 = doc.add_heading(level=1)
    h2_run = h2.add_run("2. Technical Stack & Implementation Architecture")
    h2_run.font.name = 'Arial'
    h2_run.bold = True
    
    doc.add_paragraph("The technical pipeline functions entirely inside an isolated local Python 3.12 environment utilizing optimized open-source libraries:")
    
    techs = [
        ("Core Architecture Framework", "TensorFlow and Keras deployed to build input layers, map continuous embedding dimensions, and run optimization steps."),
        ("Data Transformation Pipeline", "Pandas library deployed to stream, format, and organize raw metadata tables into cohesive operational matrices."),
        ("Mathematical Computation Engine", "NumPy utilized to manage structural arrays, isolate unseen item indexing, and handle batch vector shapes for inference blocks."),
        ("Data Extraction Strategy", "Scikit-Learn framework incorporated to isolate an independent 80/20 train-test split, ensuring honest verification metrics."),
        ("Evaluation Metrics Graphing", "Matplotlib engine utilized to chart training curves over historical training durations, monitoring loss trajectories.")
    ]
    
    for title_t, desc_t in techs:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(f"{title_t}: ").bold = True
        p.add_run(desc_t)

    # --- SECTION 3 ---
    h3 = doc.add_heading(level=1)
    h3_run = h3.add_run("3. Engineering Outcomes & Key Findings")
    h3_run.font.name = 'Arial'
    h3_run.bold = True
    
    # Structured table deployment
    table = doc.add_table(rows=5, cols=2)
    table.style = 'Light Shading Accent 1'
    
    # FIX: Assign text directly to individual cells instead of the entire row tuple
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Engineering Milestone / Architecture'
    hdr_cells[1].text = 'Observed Outcome & Empirical Finding'
    
    for cell in hdr_cells:
        set_cell_background(cell, "003366")
        cell.paragraphs[0].runs[0].font.color.rgb = None
        cell.paragraphs[0].runs[0].font.bold = True

    row_data = [
        ("Categorical ID Optimization", "Irregular text and identification labels were remapped using categorical codes, establishing a continuous array starting at zero to guarantee matrix compatibility."),
        ("Latent Embedding Formation", "The model successfully initialized and trained distinct 32-dimensional embedding slots for users and movies, providing sufficient mathematical storage space for complex human behaviors."),
        ("Loss Convergence Verification", "Achieved rapid model convergence over 10 training epochs, dropping Mean Squared Error (MSE) from roughly 9.8 down to below 1.0. Validation loss mirrored the training line, ensuring no overfitting."),
        ("Preference Alignment Success", "Tested with a sample profile (User 12), where the system bypassed generic trending titles and correctly predicted top scores for artistic film classics like 'Pather Panchali' and 'Citizen Kane'.")
    ]

    for i, (col1, col2) in enumerate(row_data, start=1):
        row_cells = table.rows[i].cells
        row_cells[0].text = col1
        row_cells[1].text = col2
        if i % 2 == 0:
            set_cell_background(row_cells[0], "F2F2F2")
            set_cell_background(row_cells[1], "F2F2F2")

    doc.add_paragraph("\n")

    # --- SECTION 4 ---
    h4 = doc.add_heading(level=1)
    h4_run = h4.add_run("4. Scope of Improvements & Next Version Blueprint")
    h4_run.font.name = 'Arial'
    h4_run.bold = True
    
    improvements = [
        ("Multi-Layer Perceptron (MLP) Upgrade", "Transition from a linear dot product vector model to a modern Deep Learning approach by concatenating embedding tensors and feeding them into multiple dense hidden layers with ReLU activations."),
        ("Inclusion of Ranking Verification Metrics", "Implement advanced evaluation measures, moving beyond raw numeric error tracking to test overall list quality using Precision@K, Recall@K, and NDCG algorithms."),
        ("Personal Preference Ingestion", "Construct a parsing function that enables users to inject their own movie preferences into the raw metadata matrices, instantly mapping out their customized Top-5 suggestions.")
    ]
    
    for title_i, desc_i in improvements:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(f"{title_i}: ").bold = True
        p.add_run(desc_i)

    filename = "Neural_Movie_Recommender_Project_Report.docx"
    doc.save(filename)
    print(f"🎉 Success! Movie Recommender Report compiled and saved as '{filename}' on your disk.")

if __name__ == "__main__":
    create_movie_report()

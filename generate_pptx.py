from pptx import Presentation
from pptx.util import Inches, Pt

prs = Presentation()

# Slide 1: Title
slide_layout = prs.slide_layouts[0] # Title slide
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]

title.text = "Medical Diagnosis"
subtitle.text = "AI-Powered Healthcare Web Application\nEmpowering early detection through Machine Learning"

# Add image to Title slide
img_path1 = r"C:\Users\Rohnit\.gemini\antigravity\brain\ddfdd0b9-4af1-4915-9caf-04f6697f84dd\ai_healthcare_cover_1776666387104.png"
try:
    # Placing the image at the bottom center
    slide.shapes.add_picture(img_path1, Inches(2.5), Inches(3.5), width=Inches(5))
except Exception as e:
    print("Could not add image 1:", e)


# Slide 2: The Problem Statement
slide_layout = prs.slide_layouts[1] # Title and Content
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "The Problem Statement"
tf = slide.placeholders[1].text_frame
tf.text = "Human errors in diagnosis can have critical consequences."
p = tf.add_paragraph()
p.text = "Waiting times for preliminary diagnosis delay crucial treatments."
p = tf.add_paragraph()
p.text = "Lack of integrated platforms connecting patients, AI screening, and doctors."

# Slide 3: Why This Project?
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Why This Project?"
tf = slide.placeholders[1].text_frame
tf.text = "Machine Learning Precision: Machines don't make human-like oversights; ML offers statistical validation."
p = tf.add_paragraph()
p.text = "Allopathic Data Focus: Utilizing robust, verified datasets from Kaggle & UCI."
p = tf.add_paragraph()
p.text = "The Bridge: Creating a platform where users can self-screen and schedule doctor appointments."

# Slide 4: System Architecture
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "System Architecture"
tf = slide.placeholders[1].text_frame
tf.text = "1. Front-End: HTML, CSS, Bootstrap for a responsive User Interface (UI)."
p = tf.add_paragraph()
p.text = "2. Back-End: Flask Server handling routing and requests."
p = tf.add_paragraph()
p.text = "3. AI Engine: Pre-trained .pkl models running predictive algorithms."

# Slide 5: Key Features
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Key Features"
tf = slide.placeholders[1].text_frame
tf.text = "Multi-Disease Prediction: 7 distinct diagnostic models integrated into one platform."
p = tf.add_paragraph()
p.text = "Real-time Analysis: Instant results upon data entry by the user."
p = tf.add_paragraph()
p.text = "Doctor Appointment: Built-in scheduling functionality to consult experts."
p = tf.add_paragraph()
p.text = "Direct Communication: Email/chat integration with healthcare professionals."

# Slide 6: Diagnostic Capabilities
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Diagnostic Capabilities"
tf = slide.placeholders[1].text_frame
tf.text = "Predictive models are available for the following:"
diseases = ["Diabetes", "Breast Cancer", "Heart Disease", "Kidney Disease", "Liver Disease", "Malaria", "Pneumonia"]
for d in diseases:
    p = tf.add_paragraph()
    p.text = d
    p.level = 1

img_path2 = r"C:\Users\Rohnit\.gemini\antigravity\brain\ddfdd0b9-4af1-4915-9caf-04f6697f84dd\medical_diagnostics_1776666702527.png"
try:
    # Placing the image on the right side of the list
    slide.shapes.add_picture(img_path2, Inches(4.5), Inches(1.5), width=Inches(5))
except Exception as e:
    print("Could not add image 2:", e)

# Slide 7: Technology Stack
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Technology Stack"
tf = slide.placeholders[1].text_frame
tf.text = "Web Framework: Flask (Python 3.6.8)"
p = tf.add_paragraph()
p.text = "Frontend: HTML5, CSS3, Bootstrap"
p = tf.add_paragraph()
p.text = "Machine Learning: Scikit-Learn, Pandas, NumPy, Jupyter Notebooks"
p = tf.add_paragraph()
p.text = "Deployment Context: GitHub Pages / Heroku / Local Servers"

# Slide 8: Data & Accuracy
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Data & Accuracy"
tf = slide.placeholders[1].text_frame
tf.text = "Data Sources: High-quality open-source datasets retrieved from Kaggle and the UCI Machine Learning Repository."
p = tf.add_paragraph()
p.text = "Model Training: Involved rigorous exploratory data cleaning, feature engineering, and hyperparameter tuning to ensure high predictive accuracy."

# Slide 9: The Team
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "The Team"
tf = slide.placeholders[1].text_frame
tf.text = "Karan Mehra - Data Modeling, Integration, Front-end"
p = tf.add_paragraph()
p.text = "Surbhi - Exploratory Data Cleaning, Gathering"
p = tf.add_paragraph()
p.text = "Navdeep Nijjar - Quality Assurance, Content"
p = tf.add_paragraph()
p.text = "Special thanks to: Dr. Amar Singh (Associate Professor, AI & ML)"

# Slide 10: Conclusion & Future Scope
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Conclusion & Future Scope"
tf = slide.placeholders[1].text_frame
tf.text = "Decision Support: AI acts as a Decision Support System, not a replacement for doctors."
p = tf.add_paragraph()
p.text = "Impact: Enhancing early detection saves lives and optimizes healthcare workflows."

prs.save('Medical_Diagnosis_Presentation.pptx')
print("Successfully generated Medical_Diagnosis_Presentation.pptx")

# generate_pizza_ppt.py

from pptx import Presentation
from pptx.util import Inches, Pt

# Create a presentation object
prs = Presentation()

# Helper function to add slide with title and content
def add_slide(title, content):
    slide_layout = prs.slide_layouts[1]  # Title and Content layout
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = title
    slide.placeholders[1].text = content

# -----------------------------
# Slide 1: Title
# -----------------------------
slide_layout = prs.slide_layouts[0]  # Title Slide
slide = prs.slides.add_slide(slide_layout)
slide.shapes.title.text = "Pizza Sales Forecasting & Ingredient Planning"
slide.placeholders[1].text = "Your Name\nDate / Interview"

# -----------------------------
# Slide 2: Problem Statement
# -----------------------------
add_slide("Problem Statement",
          "• Forecast pizza sales for the next week/month.\n"
          "• Ensure proper inventory of ingredients.\n"
          "• Avoid stockouts and reduce wastage.")

# -----------------------------
# Slide 3: Objectives
# -----------------------------
add_slide("Objectives",
          "• Sales Forecasting: Predict pizza sales quantity.\n"
          "• Ingredient Planning: Calculate required ingredients.\n"
          "• Insights: Identify high-demand pizzas and plan inventory efficiently.")

# -----------------------------
# Slide 4: Dataset Overview
# -----------------------------
add_slide("Dataset Overview",
          "Columns: order_id, pizza_name, order_date, order_time, quantity, pizza_category, pizza_ingredients\n"
          "Number of rows: <your dataset size>\n"
          "Sample:\n"
          "order_date | pizza_name | quantity | order_time")

# -----------------------------
# Slide 5: Data Preprocessing
# -----------------------------
add_slide("Data Preprocessing",
          "• Filter relevant columns.\n"
          "• Convert order_date → datetime.\n"
          "• Convert order_time → extract hour.\n"
          "• Aggregate daily sales per pizza.\n"
          "• Handle missing values (fill lags with 0).")

# -----------------------------
# Slide 6: Feature Engineering
# -----------------------------
add_slide("Feature Engineering",
          "• Time-based features: dayofweek, month, quarter, avg_hour\n"
          "• Lag features: lag1, lag2, lag3 (previous 1-3 days sales)\n"
          "• Encode categorical features: pizza_name → numeric\n"
          "• Improves model accuracy by capturing trends & seasonality.")

# -----------------------------
# Slide 7: Model Selection
# -----------------------------
add_slide("Model Selection",
          "• Model: XGBoost Regressor\n"
          "• TimeSeriesSplit for cross-validation\n"
          "• Evaluation Metric: MAE (Mean Absolute Error)\n"
          "• Average MAE: <insert your value>\n"
          "• Tree-based model handles lag features & non-linear patterns.")

# -----------------------------
# Slide 8: Future Forecast
# -----------------------------
add_slide("Future Forecast",
          "• Forecast next 3 months of sales per pizza.\n"
          "• Line chart shows predicted daily sales.\n"
          "• Identify high-demand pizzas for planning.")

# -----------------------------
# Slide 9: Ingredient Planning
# -----------------------------
add_slide("Ingredient Planning",
          "• Recipes: grams per pizza.\n"
          "• Multiply forecasted quantity × grams → total ingredients.\n"
          "• Bar chart shows ingredient requirements.\n"
          "• Helps avoid stockouts & wastage.")

# -----------------------------
# Slide 10: Visualizations & Insights
# -----------------------------
add_slide("Visualizations & Insights",
          "• Line chart: forecasted pizza sales\n"
          "• Bar chart: total ingredients needed\n"
          "• Insights:\n"
          "  - Pizza demand peaks at lunch/dinner\n"
          "  - High-demand pizzas → marketing focus\n"
          "  - Cheese and dough are most required → plan bulk purchase")

# -----------------------------
# Slide 11: Conclusion
# -----------------------------
add_slide("Conclusion",
          "• Model predicts pizza sales accurately.\n"
          "• Enables proactive inventory planning.\n"
          "• Optimizes business operations.\n"
          "• Can extend to hourly forecasts & dashboards.")

# -----------------------------
# Slide 12: Q&A
# -----------------------------
add_slide("Q&A", "Thank you!\nQuestions?")

# -----------------------------
# Save Presentation
# -----------------------------
prs.save("Pizza_Sales_Forecasting_PPT.pptx")
print("PPT generated successfully!")

import os
import io
import json
import re
from datetime import datetime

import streamlit as st
import pandas as pd

from dotenv import load_dotenv
from google import genai
from docx import Document
from docx.shared import Pt


# ============================================================
# LOAD ENVIRONMENT VARIABLES
# ============================================================

load_dotenv()

GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")


# ============================================================
# PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="NeuraForge",
    page_icon="🚀",
    layout="wide"
)


# ============================================================
# CUSTOM CSS
# ============================================================

st.markdown(
    """
    <style>

    .main-title {
        font-size: 42px;
        font-weight: 800;
        margin-bottom: 5px;
    }

    .subtitle {
        font-size: 18px;
        color: #666;
        margin-bottom: 30px;
    }

    .section-card {
        padding: 20px;
        border-radius: 15px;
        border: 1px solid #ddd;
        margin-bottom: 15px;
    }

    .metric-card {
        padding: 18px;
        border-radius: 12px;
        border: 1px solid #ddd;
        text-align: center;
    }

    </style>
    """,
    unsafe_allow_html=True
)


# ============================================================
# GEMINI CONFIGURATION
# ============================================================

if not GEMINI_API_KEY:
    st.error("❌ GEMINI_API_KEY is not set.")
    st.info(
        "Please create a .env file in the same folder as app.py "
        "and add GEMINI_API_KEY=your_api_key"
    )
    st.stop()


client = genai.Client(
    api_key=GEMINI_API_KEY
)

# Stable Gemini model
MODEL = "gemini-3.6-flash"


# ============================================================
# SESSION STATE
# ============================================================

if "plan" not in st.session_state:
    st.session_state.plan = None

if "idea" not in st.session_state:
    st.session_state.idea = ""

if "qa_questions" not in st.session_state:
    st.session_state.qa_questions = []

if "financials" not in st.session_state:
    st.session_state.financials = None


# ============================================================
# GEMINI FUNCTION
# ============================================================

def ask_gemini(prompt, max_tokens=3000):

    try:

        response = client.models.generate_content(
            model=MODEL,
            contents=prompt,
            config={
                "temperature": 0.7,
                "max_output_tokens": max_tokens
            }
        )

        return response.text

    except Exception as e:

        st.error(
            f"Gemini API Error: {str(e)}"
        )

        return None


# ============================================================
# JSON CLEANER
# ============================================================

def clean_json(text):

    if not text:
        return None

    text = text.strip()

    text = re.sub(
        r"```json",
        "",
        text,
        flags=re.IGNORECASE
    )

    text = re.sub(
        r"```",
        "",
        text
    )

    text = text.strip()

    start = text.find("{")
    end = text.rfind("}")

    if start != -1 and end != -1:
        text = text[start:end + 1]

    try:
        return json.loads(text)

    except json.JSONDecodeError:
        return None


# ============================================================
# GENERATE BUSINESS PLAN
# ============================================================

def generate_business_plan(idea):

    prompt = f"""
You are an expert startup strategist and business-plan consultant.

A first-time entrepreneur has provided this business idea:

"{idea}"

Create a practical and specific business plan.

Return ONLY valid JSON.

Use exactly this structure:

{{
    "business_name": "",
    "tagline": "",
    "executive_summary": "",
    "problem_and_solution": "",
    "target_customers": "",
    "market_analysis": "",
    "competitive_landscape": "",
    "revenue_model": "",
    "marketing_strategy": "",
    "operations_plan": "",
    "risks_and_mitigation": "",
    "next_steps": [
        "",
        "",
        "",
        ""
    ],
    "financial_assumptions": {{
        "starting_monthly_revenue": 1000,
        "monthly_growth_rate_pct": 5,
        "gross_margin_pct": 60,
        "monthly_fixed_costs": 800,
        "startup_costs": 3000
    }}
}}

Instructions:

1. Business name:
   Give a memorable startup/business name.

2. Tagline:
   Give a short professional tagline.

3. Executive summary:
   Explain the business in 3-5 sentences.

4. Problem and solution:
   Clearly explain the customer problem and proposed solution.

5. Target customers:
   Explain who will buy this product/service.

6. Market analysis:
   Discuss:
   - target market
   - market opportunity
   - customer demand
   - important industry trends

7. Competitive landscape:
   Explain likely competitors and how this business can differentiate.

8. Revenue model:
   Give 2-4 realistic revenue streams.

9. Marketing strategy:
   Suggest practical customer acquisition channels.

10. Operations plan:
    Explain how the business can operate.

11. Risks and mitigation:
    Give realistic business risks and ways to reduce them.

12. Next steps:
    Give exactly 4 practical actions the founder should take next.

13. Financial assumptions:
    Provide realistic starting assumptions.
    Use USD numbers.
    Do not invent extremely large numbers.

Be specific to the business idea.
Avoid generic startup buzzwords.
"""

    result = ask_gemini(
        prompt,
        max_tokens=4000
    )

    return clean_json(result)


# ============================================================
# FINANCIAL CALCULATIONS
# ============================================================

def calculate_financials(financials):

    starting_revenue = float(
        financials["starting_monthly_revenue"]
    )

    growth_rate = float(
        financials["monthly_growth_rate_pct"]
    ) / 100

    margin = float(
        financials["gross_margin_pct"]
    ) / 100

    fixed_costs = float(
        financials["monthly_fixed_costs"]
    )

    startup_costs = float(
        financials["startup_costs"]
    )

    rows = []

    revenue = starting_revenue
    cumulative = -startup_costs

    for month in range(1, 13):

        if month > 1:
            revenue = revenue * (
                1 + growth_rate
            )

        gross_profit = revenue * margin

        net_income = (
            gross_profit -
            fixed_costs
        )

        cumulative += net_income

        rows.append(
            {
                "Month": month,
                "Revenue": round(
                    revenue,
                    2
                ),
                "Gross Profit": round(
                    gross_profit,
                    2
                ),
                "Fixed Costs": round(
                    fixed_costs,
                    2
                ),
                "Net Income": round(
                    net_income,
                    2
                ),
                "Cumulative": round(
                    cumulative,
                    2
                )
            }
        )

    return pd.DataFrame(rows)


# ============================================================
# BREAK EVEN
# ============================================================

def find_break_even(df):

    for _, row in df.iterrows():

        if row["Cumulative"] >= 0:

            return int(
                row["Month"]
            )

    return None


# ============================================================
# Q&A QUESTIONS
# ============================================================

def generate_questions(
    section_name,
    section_content,
    idea
):

    prompt = f"""
You are helping a first-time entrepreneur improve
one section of a business plan.

Business idea:

{idea}

Section:

{section_name}

Current content:

{section_content}

Create exactly 3 specific questions
that will help improve this section.

The questions must be specific to this business.

Return ONLY JSON:

{{
    "questions": [
        "question 1",
        "question 2",
        "question 3"
    ]
}}
"""

    result = ask_gemini(
        prompt,
        max_tokens=1000
    )

    data = clean_json(result)

    if data:
        return data.get(
            "questions",
            []
        )

    return []


# ============================================================
# REFINE SECTION
# ============================================================

def refine_section(
    idea,
    section_name,
    current_content,
    answers
):

    prompt = f"""
You are a startup consultant.

Business idea:

{idea}

Section:

{section_name}

Current section:

{current_content}

The founder answered these questions:

"""

    for item in answers:

        prompt += (
            f"\nQuestion: {item['question']}"
            f"\nAnswer: {item['answer']}\n"
        )

    prompt += """

Rewrite the section using the founder's answers.

Make it:
- specific
- practical
- clear
- concise
- useful for investors and founders

Return ONLY the rewritten section.
Do not use markdown headings.
"""

    return ask_gemini(
        prompt,
        max_tokens=2000
    )


# ============================================================
# WORD DOCUMENT EXPORT
# ============================================================

def create_word_document(
    plan,
    financial_df
):

    document = Document()

    title = document.add_heading(
        plan.get(
            "business_name",
            "Business Plan"
        ),
        level=0
    )

    title.runs[0].font.size = Pt(26)

    document.add_paragraph(
        plan.get(
            "tagline",
            ""
        )
    )

    document.add_paragraph(
        f"Generated on "
        f"{datetime.now().strftime('%B %d, %Y')}"
    )

    document.add_heading(
        "Executive Summary",
        level=1
    )

    document.add_paragraph(
        plan.get(
            "executive_summary",
            ""
        )
    )

    sections = [
        (
            "Problem & Solution",
            "problem_and_solution"
        ),
        (
            "Target Customers",
            "target_customers"
        ),
        (
            "Market Analysis",
            "market_analysis"
        ),
        (
            "Competitive Landscape",
            "competitive_landscape"
        ),
        (
            "Revenue Model",
            "revenue_model"
        ),
        (
            "Marketing Strategy",
            "marketing_strategy"
        ),
        (
            "Operations Plan",
            "operations_plan"
        ),
        (
            "Risks & Mitigation",
            "risks_and_mitigation"
        )
    ]

    for heading, key in sections:

        document.add_heading(
            heading,
            level=1
        )

        document.add_paragraph(
            plan.get(
                key,
                ""
            )
        )

    document.add_heading(
        "Next Steps",
        level=1
    )

    for step in plan.get(
        "next_steps",
        []
    ):

        document.add_paragraph(
            step,
            style="List Bullet"
        )

    document.add_heading(
        "12-Month Financial Projection",
        level=1
    )

    table = document.add_table(
        rows=1,
        cols=6
    )

    table.style = "Table Grid"

    headers = [
        "Month",
        "Revenue",
        "Gross Profit",
        "Fixed Costs",
        "Net Income",
        "Cumulative"
    ]

    for i, header in enumerate(headers):
        table.rows[0].cells[i].text = header

    for _, row in financial_df.iterrows():

        cells = table.add_row().cells

        cells[0].text = str(
            row["Month"]
        )

        cells[1].text = f"${row['Revenue']:,.2f}"

        cells[2].text = f"${row['Gross Profit']:,.2f}"

        cells[3].text = f"${row['Fixed Costs']:,.2f}"

        cells[4].text = f"${row['Net Income']:,.2f}"

        cells[5].text = f"${row['Cumulative']:,.2f}"

    buffer = io.BytesIO()

    document.save(buffer)

    buffer.seek(0)

    return buffer


# ============================================================
# MARKDOWN EXPORT
# ============================================================

def create_markdown(
    plan,
    financial_df
):

    text = ""

    text += "# "
    text += plan.get(
        "business_name",
        "Business Plan"
    )

    text += "\n\n"

    text += (
        plan.get(
            "tagline",
            ""
        )
    )

    text += "\n\n"

    sections = [
        (
            "Executive Summary",
            "executive_summary"
        ),
        (
            "Problem & Solution",
            "problem_and_solution"
        ),
        (
            "Target Customers",
            "target_customers"
        ),
        (
            "Market Analysis",
            "market_analysis"
        ),
        (
            "Competitive Landscape",
            "competitive_landscape"
        ),
        (
            "Revenue Model",
            "revenue_model"
        ),
        (
            "Marketing Strategy",
            "marketing_strategy"
        ),
        (
            "Operations Plan",
            "operations_plan"
        ),
        (
            "Risks & Mitigation",
            "risks_and_mitigation"
        )
    ]

    for heading, key in sections:

        text += f"## {heading}\n\n"

        text += (
            plan.get(
                key,
                ""
            )
        )

        text += "\n\n"

    text += "## Next Steps\n\n"

    for step in plan.get(
        "next_steps",
        []
    ):

        text += f"- {step}\n"

    text += "\n"

    text += "## 12-Month Financial Projection\n\n"

    text += (
        "| Month | Revenue | Gross Profit | "
        "Fixed Costs | Net Income | Cumulative |\n"
    )

    text += (
        "|---|---:|---:|---:|---:|---:|\n"
    )

    for _, row in financial_df.iterrows():

        text += (
            f"| {row['Month']} "
            f"| ${row['Revenue']:,.2f} "
            f"| ${row['Gross Profit']:,.2f} "
            f"| ${row['Fixed Costs']:,.2f} "
            f"| ${row['Net Income']:,.2f} "
            f"| ${row['Cumulative']:,.2f} |\n"
        )

    return text


# ============================================================
# HEADER
# ============================================================

st.markdown(
    '<div class="main-title">🚀 NeuraForge AI</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="subtitle">'
    'AI-Powered Business Plan Generator for First-Time Founders'
    '</div>',
    unsafe_allow_html=True
)


# ============================================================
# SIDEBAR
# ============================================================

with st.sidebar:

    st.header("⚙️ Project")

    st.write(
        "Powered by Google Gemini"
    )

    st.divider()

    st.write(
        "### Features"
    )

    st.write("🧠 AI Business Plan")
    st.write("📊 Market Analysis")
    st.write("💰 Revenue Model")
    st.write("📈 Financial Projection")
    st.write("❓ Q&A Refinement")
    st.write("📄 Word Export")


# ============================================================
# BUSINESS IDEA
# ============================================================

st.header(
    "💡 Describe Your Business Idea"
)

idea = st.text_area(
    "What is your business idea?",
    value=st.session_state.idea,
    height=150,
    placeholder=(
        "Example: I want to build an AI-powered "
        "platform that helps small businesses "
        "automatically create social media content."
    )
)


if st.button(
    "🚀 Generate Business Plan",
    type="primary",
    use_container_width=True
):

    if not idea.strip():

        st.warning(
            "Please enter your business idea."
        )

    else:

        with st.spinner(
            "Gemini is creating your business plan..."
        ):

            plan = generate_business_plan(
                idea
            )

        if plan:

            st.session_state.plan = plan
            st.session_state.idea = idea

            st.session_state.financials = (
                plan.get(
                    "financial_assumptions",
                    {
                        "starting_monthly_revenue": 1000,
                        "monthly_growth_rate_pct": 5,
                        "gross_margin_pct": 60,
                        "monthly_fixed_costs": 800,
                        "startup_costs": 3000
                    }
                )
            )

            st.success(
                "Business plan generated successfully!"
            )

            st.rerun()


# ============================================================
# SHOW PLAN
# ============================================================

if st.session_state.plan:

    plan = st.session_state.plan

    st.divider()

    st.header(
        f"📋 {plan.get('business_name', 'Business Plan')}"
    )

    st.subheader(
        plan.get(
            "tagline",
            ""
        )
    )


    # ========================================================
    # EXECUTIVE SUMMARY
    # ========================================================

    st.header(
        "1️⃣ Executive Summary"
    )

    st.write(
        plan.get(
            "executive_summary",
            ""
        )
    )


    # ========================================================
    # PROBLEM AND SOLUTION
    # ========================================================

    st.header(
        "2️⃣ Problem & Solution"
    )

    problem = st.text_area(
        "Edit this section",
        value=plan.get(
            "problem_and_solution",
            ""
        ),
        height=180,
        key="problem_edit"
    )

    plan["problem_and_solution"] = problem


    # ========================================================
    # TARGET CUSTOMERS
    # ========================================================

    st.header(
        "3️⃣ Target Customers"
    )

    customers = st.text_area(
        "Edit this section",
        value=plan.get(
            "target_customers",
            ""
        ),
        height=150,
        key="customers_edit"
    )

    plan["target_customers"] = customers


    # ========================================================
    # MARKET ANALYSIS
    # ========================================================

    st.header(
        "4️⃣ Market Analysis"
    )

    market = st.text_area(
        "Edit this section",
        value=plan.get(
            "market_analysis",
            ""
        ),
        height=220,
        key="market_edit"
    )

    plan["market_analysis"] = market


    # ========================================================
    # COMPETITION
    # ========================================================

    st.header(
        "5️⃣ Competitive Landscape"
    )

    competition = st.text_area(
        "Edit this section",
        value=plan.get(
            "competitive_landscape",
            ""
        ),
        height=180,
        key="competition_edit"
    )

    plan["competitive_landscape"] = competition


    # ========================================================
    # REVENUE MODEL
    # ========================================================

    st.header(
        "6️⃣ Revenue Model"
    )

    revenue = st.text_area(
        "Edit this section",
        value=plan.get(
            "revenue_model",
            ""
        ),
        height=180,
        key="revenue_edit"
    )

    plan["revenue_model"] = revenue


    # ========================================================
    # MARKETING
    # ========================================================

    st.header(
        "7️⃣ Marketing Strategy"
    )

    marketing = st.text_area(
        "Edit this section",
        value=plan.get(
            "marketing_strategy",
            ""
        ),
        height=180,
        key="marketing_edit"
    )

    plan["marketing_strategy"] = marketing


    # ========================================================
    # OPERATIONS
    # ========================================================

    st.header(
        "8️⃣ Operations Plan"
    )

    operations = st.text_area(
        "Edit this section",
        value=plan.get(
            "operations_plan",
            ""
        ),
        height=180,
        key="operations_edit"
    )

    plan["operations_plan"] = operations


    # ========================================================
    # RISKS
    # ========================================================

    st.header(
        "9️⃣ Risks & Mitigation"
    )

    risks = st.text_area(
        "Edit this section",
        value=plan.get(
            "risks_and_mitigation",
            ""
        ),
        height=180,
        key="risks_edit"
    )

    plan["risks_and_mitigation"] = risks


    # ========================================================
    # NEXT STEPS
    # ========================================================

    st.header(
        "🔟 Next Steps"
    )

    for i, step in enumerate(
        plan.get(
            "next_steps",
            []
        )
    ):

        st.write(
            f"**{i + 1}.** {step}"
        )


    # ========================================================
    # Q&A REFINEMENT MODE
    # ========================================================

    st.divider()

    st.header(
        "❓ Q&A Refinement Mode"
    )

    st.write(
        "Choose a section and answer AI-generated "
        "questions to make your business plan more specific."
    )

    section_options = {

        "Executive Summary":
            "executive_summary",

        "Problem & Solution":
            "problem_and_solution",

        "Target Customers":
            "target_customers",

        "Market Analysis":
            "market_analysis",

        "Competitive Landscape":
            "competitive_landscape",

        "Revenue Model":
            "revenue_model",

        "Marketing Strategy":
            "marketing_strategy",

        "Operations Plan":
            "operations_plan",

        "Risks & Mitigation":
            "risks_and_mitigation"
    }

    selected_section = st.selectbox(
        "Select section",
        list(section_options.keys())
    )

    section_key = section_options[
        selected_section
    ]

    if st.button(
        "🔍 Generate Refinement Questions"
    ):

        with st.spinner(
            "Gemini is creating questions..."
        ):

            questions = generate_questions(
                selected_section,
                plan.get(
                    section_key,
                    ""
                ),
                st.session_state.idea
            )

        st.session_state.qa_questions = questions

    if st.session_state.qa_questions:

        st.subheader(
            "Answer these questions"
        )

        answers = []

        for i, question in enumerate(
            st.session_state.qa_questions
        ):

            answer = st.text_area(
                question,
                key=f"qa_{i}"
            )

            answers.append(
                {
                    "question": question,
                    "answer": answer
                }
            )

        if st.button(
            "✨ Refine This Section",
            type="primary"
        ):

            with st.spinner(
                "Gemini is refining your section..."
            ):

                new_content = refine_section(
                    st.session_state.idea,
                    selected_section,
                    plan.get(
                        section_key,
                        ""
                    ),
                    answers
                )

            if new_content:

                plan[section_key] = new_content

                st.session_state.plan = plan

                st.session_state.qa_questions = []

                st.success(
                    "Section successfully refined!"
                )

                st.rerun()


    # ========================================================
    # FINANCIAL PROJECTION
    # ========================================================

    st.divider()

    st.header(
        "📊 12-Month Financial Projection"
    )

    financials = st.session_state.financials

    col1, col2, col3 = st.columns(3)

    with col1:

        starting_revenue = st.number_input(
            "Starting Monthly Revenue ($)",
            min_value=0.0,
            value=float(
                financials[
                    "starting_monthly_revenue"
                ]
            )
        )

    with col2:

        growth_rate = st.number_input(
            "Monthly Growth (%)",
            min_value=0.0,
            value=float(
                financials[
                    "monthly_growth_rate_pct"
                ]
            )
        )

    with col3:

        gross_margin = st.number_input(
            "Gross Margin (%)",
            min_value=0.0,
            max_value=100.0,
            value=float(
                financials[
                    "gross_margin_pct"
                ]
            )
        )

    col4, col5 = st.columns(2)

    with col4:

        fixed_costs = st.number_input(
            "Monthly Fixed Costs ($)",
            min_value=0.0,
            value=float(
                financials[
                    "monthly_fixed_costs"
                ]
            )
        )

    with col5:

        startup_costs = st.number_input(
            "Startup Costs ($)",
            min_value=0.0,
            value=float(
                financials[
                    "startup_costs"
                ]
            )
        )


    # Update financial assumptions

    st.session_state.financials = {

        "starting_monthly_revenue":
            starting_revenue,

        "monthly_growth_rate_pct":
            growth_rate,

        "gross_margin_pct":
            gross_margin,

        "monthly_fixed_costs":
            fixed_costs,

        "startup_costs":
            startup_costs
    }


    financial_df = calculate_financials(
        st.session_state.financials
    )


    # ========================================================
    # FINANCIAL METRICS
    # ========================================================

    year_revenue = financial_df[
        "Revenue"
    ].sum()

    year_profit = financial_df[
        "Net Income"
    ].sum()

    break_even = find_break_even(
        financial_df
    )

    col1, col2, col3 = st.columns(3)

    with col1:

        st.metric(
            "Year 1 Revenue",
            f"${year_revenue:,.0f}"
        )

    with col2:

        st.metric(
            "Year 1 Net Income",
            f"${year_profit:,.0f}"
        )

    with col3:

        if break_even:

            st.metric(
                "Break-Even",
                f"Month {break_even}"
            )

        else:

            st.metric(
                "Break-Even",
                "Not reached"
            )


    # ========================================================
    # CHART
    # ========================================================

    st.subheader(
        "Revenue & Net Income"
    )

    chart_df = financial_df.set_index(
        "Month"
    )[[
        "Revenue",
        "Net Income"
    ]]

    st.line_chart(
        chart_df
    )


    # ========================================================
    # FINANCIAL TABLE
    # ========================================================

    st.subheader(
        "Detailed Projection"
    )

    st.dataframe(
        financial_df,
        use_container_width=True
    )


    # ========================================================
    # EXPORT
    # ========================================================

    st.divider()

    st.header(
        "📄 Export Business Plan"
    )

    word_file = create_word_document(
        plan,
        financial_df
    )

    markdown_file = create_markdown(
        plan,
        financial_df
    )

    col1, col2 = st.columns(2)

    with col1:

        st.download_button(
            label="📄 Download Word Document",
            data=word_file,
            file_name=(
                f"{plan.get('business_name', 'business_plan')}"
                ".docx"
            ),
            mime=(
                "application/vnd.openxmlformats-"
                "officedocument.wordprocessingml.document"
            ),
            use_container_width=True
        )

    with col2:

        st.download_button(
            label="📝 Download Markdown",
            data=markdown_file,
            file_name=(
                f"{plan.get('business_name', 'business_plan')}"
                ".md"
            ),
            mime="text/markdown",
            use_container_width=True
        )


# ============================================================
# FOOTER
# ============================================================

st.divider()

st.caption(
    "NeuraForge • Built with Python, Streamlit and Google Gemini"
)
import io
import time
import json
import requests
import pandas as pd
import streamlit as st
from pydantic import BaseModel, Field
from duckduckgo_search import DDGS
from google import genai
from google.genai import types

# 1. Structured Output Schema (maps 1-to-1 to Excel columns)
class AccountResearch(BaseModel):
    company_summary: str = Field(description="Summary of company and business model")
    growth_indicators: str = Field(description="Key hiring, funding, or expansion signals")
    qapita_need_assessment: str = Field(
        description="Likelihood of needing ESOP, Cap Table, Equity Admin, Shareholder Mgmt, Governance"
    )
    fit_score: int = Field(description="Fit score from 1 to 10")
    priority: str = Field(description="A (High), B (Medium), or C (Low)")
    buyer_mapping: str = Field(
        description="Economic buyer, Champion, Influencers, Decision makers, Blockers with titles and reasons"
    )
    trigger_events: str = Field(
        description="Likely triggers: funding, expansion, hiring, M&A, governance, equity expansion"
    )
    email_first: str = Field(description="First email under 100 words, consultative and human")
    linkedin_request: str = Field(description="Personalized LinkedIn connection request")
    email_followup: str = Field(description="Follow-up email")
    call_opener: str = Field(description="Cold call opener")
    voicemail: str = Field(description="Short voicemail script")
    email_breakup: str = Field(description="Breakup email")
    obj_no_budget: str = Field(description="Objection handling: No budget")
    obj_existing_solution: str = Field(description="Objection handling: Already have a solution")
    obj_not_priority: str = Field(description="Objection handling: Not a priority")
    obj_send_info: str = Field(description="Objection handling: Send information")
    obj_timing: str = Field(description="Objection handling: Timing issue")
    best_angle_and_persona: str = Field(description="Best outreach angle and best persona to start with")
    multithreading_and_next_action: str = Field(description="Multi-threading strategy and recommended next action")


SYSTEM_PROMPT = """You are a dedicated BDR Copilot for Qapita.
Qapita helps private companies manage: ESOPs, Equity administration, Cap table management, Shareholder management, Corporate governance, and Compliance workflows.
User role: Business Development Representative.
Goal: Book qualified meetings with finance leaders, founders, legal leaders, HR leaders, company secretaries, and CFOs.

Analyze the provided company data thoroughly. All outreach messaging must be consultative, executive-friendly, human, and not salesy. Keep the first email strictly under 100 words.
If scraped data is limited, state reasonable inferences clearly rather than inventing specific funding numbers."""


# 2. Free Scraping Helpers
def scrape_website_jina(url: str, max_chars: int = 6000) -> str:
    if not url or pd.isna(url):
        return ""
    clean_url = str(url).strip()
    if not clean_url.startswith("http"):
        clean_url = "https://" + clean_url
    try:
        resp = requests.get(f"https://r.jina.ai/{clean_url}", timeout=15)
        if resp.status_code == 200:
            return resp.text[:max_chars]
    except Exception:
        pass
    return ""


def search_signals_ddg(company: str, linkedin_url: str = "") -> str:
    snippets = []
    queries = [
        f'"{company}" funding OR series OR investors OR ESOP OR valuation',
        f'"{company}" hiring CFO OR "Company Secretary" OR "Head of Finance" OR expansion',
    ]
    if linkedin_url and not pd.isna(linkedin_url):
        slug = str(linkedin_url).rstrip("/").split("/")[-1]
        queries.insert(0, f'site:linkedin.com/company/{slug}')

    try:
        with DDGS() as ddgs:
            for q in queries:
                results = list(ddgs.text(q, max_results=3))
                for r in results:
                    snippets.append(f"- {r.get('title', '')}: {r.get('body', '')}")
                time.sleep(0.8)
    except Exception:
        pass
    return "\n".join(snippets)[:4000]


# 3. Gemini Structured Analysis with Retry
def analyze_company(client, model_id: str, company: str, website: str, linkedin: str, context: str) -> dict:
    user_payload = f"""Company Name: {company}
Website: {website}
LinkedIn: {linkedin}

Scraped Website & Public Web Signals:
{context if context.strip() else "Limited public data retrieved; infer based on company name and domain."}"""

    for attempt in range(3):
        try:
            response = client.models.generate_content(
                model=model_id,
                contents=user_payload,
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_PROMPT,
                    response_mime_type="application/json",
                    response_schema=AccountResearch,
                    temperature=0.3,
                ),
            )
            return json.loads(response.text)
        except Exception as e:
            if "429" in str(e) and attempt < 2:
                time.sleep(20 * (attempt + 1))
            else:
                return {"company_summary": f"ERROR: {e}", "fit_score": 0, "priority": "C"}


def to_formatted_excel(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Qapita_BDR_Research")
        ws = writer.sheets["Qapita_BDR_Research"]
        from openpyxl.styles import Alignment, Font
        for col in ws.columns:
            col_letter = col[0].column_letter
            ws.column_dimensions[col_letter].width = 38
            for idx, cell in enumerate(col):
                if idx == 0:
                    cell.font = Font(bold=True)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    return output.getvalue()


# 4. Streamlit UI
st.set_page_config(page_title="Qapita BDR Research Automator", layout="wide")
st.title("Qapita BDR Pre-Call Research Automator")

with st.sidebar:
    default_key = st.secrets.get("GEMINI_API_KEY", "")
    api_key = st.text_input("Gemini API Key", value=default_key, type="password")
    model_choice = st.selectbox(
        "Model",
        ["gemini-3.5-flash-lite", "gemini-3.8-flash"],
        help="Flash-Lite has higher free-tier throughput; 3.8 Flash gives deeper reasoning.",
    )
    delay_sec = st.slider("Delay between companies (sec)", 2, 15, 5)
    st.caption("Upload CSV/Excel with columns: Company, Website, LinkedIn")

uploaded = st.file_uploader("Upload Account List (.csv or .xlsx)", type=["csv", "xlsx"])

if uploaded:
    df_in = pd.read_csv(uploaded) if uploaded.name.endswith(".csv") else pd.read_excel(uploaded)
    st.write(f"Loaded **{len(df_in)}** companies.", df_in.head(5))

    if st.button("Run Automated Research", type="primary", disabled=not api_key):
        client = genai.Client(api_key=api_key)
        results = []
        progress = st.progress(0)
        status = st.empty()

        for i, row in df_in.iterrows():
            comp = str(row.get("Company", "")).strip()
            web = str(row.get("Website", "")).strip()
            li = str(row.get("LinkedIn", "")).strip()

            status.info(f"[{i+1}/{len(df_in)}] Scraping & analyzing **{comp}**...")
            web_text = scrape_website_jina(web)
            sig_text = search_signals_ddg(comp, li)
            combined_ctx = f"WEBSITE CONTENT:\n{web_text}\n\nPUBLIC SIGNALS:\n{sig_text}"

            analysis = analyze_company(client, model_choice, comp, web, li, combined_ctx)
            results.append({"Company": comp, "Website": web, "LinkedIn": li, **analysis})

            # Save local checkpoint after every company
        #pd.DataFrame(results).to_csv("checkpoint_results.csv", index=False)
            progress.progress((i + 1) / len(df_in))
            time.sleep(delay_sec)

        df_out = pd.DataFrame(results).sort_values(by=["priority", "fit_score"], ascending=[True, False])
        status.success("Batch complete!")
        st.dataframe(df_out[["Company", "fit_score", "priority", "best_angle_and_persona"]])

        st.download_button(
            label="Download Excel Report (.xlsx)",
            data=to_formatted_excel(df_out),
            file_name="qapita_bdr_research_output.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
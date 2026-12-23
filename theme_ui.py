import streamlit as st

def apply_executive_theme(
    title: str,
    subtitle: str,
    badge: str = "EXECUTIVE OPERATIONS ECOSYSTEM",
    hub_url: str = "https://sandeep1shrivastava-source.github.io/academic-command-hub/",
):
    """Applies the Executive Obsidian (#111827) & upGrad Crimson (#E51937) theme to any Streamlit app."""
    st.markdown(
        """
        <style>
          @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

          html, body, [class*="css"] {
              font-family: 'Inter', system-ui, -apple-system, sans-serif;
          }

          .block-container {
              padding-top: 1.5rem;
              padding-bottom: 2rem;
              max-width: 1400px;
          }

          section[data-testid="stSidebar"] {
              background-color: #111827;
              border-right: 2px solid #E51937;
          }
          section[data-testid="stSidebar"] * {
              color: #F8FAFC !important;
          }

          div.stButton > button[kind="primary"],
          div.stDownloadButton > button {
              background-color: #E51937 !important;
              color: #FFFFFF !important;
              border: none !important;
              border-radius: 0.5rem !important;
              font-weight: 600 !important;
              transition: background-color 0.2s ease;
          }
          div.stButton > button[kind="primary"]:hover,
          div.stDownloadButton > button:hover {
              background-color: #C8142E !important;
          }

          button[data-baseweb="tab"] {
              font-weight: 600 !important;
              color: #111827 !important;
          }
          button[data-baseweb="tab"][aria-selected="true"] {
              color: #E51937 !important;
              border-bottom-color: #E51937 !important;
          }

          div[data-testid="stMetric"] {
              background-color: #FFFFFF;
              border: 1px solid #E2E8F0;
              border-top: 3px solid #E51937;
              border-radius: 0.75rem;
              padding: 0.9rem 1rem;
              box-shadow: 0 1px 2px rgba(17, 24, 39, 0.05);
          }

          .exec-banner {
              background-color: #111827;
              color: #FFFFFF;
              padding: 1.15rem 1.5rem;
              border-radius: 0.75rem;
              border-bottom: 4px solid #E51937;
              margin-bottom: 1.25rem;
              display: flex;
              justify-content: space-between;
              align-items: center;
              flex-wrap: wrap;
              gap: 0.75rem;
              box-shadow: 0 4px 6px -1px rgba(17, 24, 39, 0.15);
          }
          .exec-badge {
              font-size: 0.7rem;
              font-weight: 700;
              letter-spacing: 0.08em;
              text-transform: uppercase;
              color: #CBD5E1;
              display: flex;
              align-items: center;
              gap: 0.45rem;
          }
          .exec-dot {
              width: 9px;
              height: 9px;
              background-color: #E51937;
              border-radius: 9999px;
              display: inline-block;
          }
          .exec-title {
              font-size: 1.45rem;
              font-weight: 700;
              color: #FFFFFF;
              margin: 0.2rem 0 0.1rem 0;
              line-height: 1.2;
          }
          .exec-sub {
              font-size: 0.85rem;
              color: #CBD5E1;
              margin: 0;
          }
          .exec-hub-link {
              background-color: #1F2937;
              color: #FFFFFF !important;
              text-decoration: none !important;
              font-size: 0.8rem;
              font-weight: 600;
              padding: 0.5rem 0.9rem;
              border-radius: 0.45rem;
              border: 1px solid #374151;
          }
          .exec-hub-link:hover {
              background-color: #374151;
              border-color: #E51937;
          }

          /* INPUT CONTRAST FIX */
          input, textarea, select,
          div[data-baseweb="input"] > div,
          div[data-baseweb="base-input"] > input,
          div[data-baseweb="select"] > div {
              background-color: #FFFFFF !important;
              color: #111827 !important;
              -webkit-text-fill-color: #111827 !important;
              border-color: #CBD5E1 !important;
          }
          input::placeholder, textarea::placeholder {
              color: #64748B !important;
              -webkit-text-fill-color: #64748B !important;
          }
          section[data-testid="stSidebar"] input,
          section[data-testid="stSidebar"] textarea,
          section[data-testid="stSidebar"] div[data-baseweb="input"] > div,
          section[data-testid="stSidebar"] div[data-baseweb="select"] > div {
              background-color: #1F2937 !important;
              color: #F8FAFC !important;
              -webkit-text-fill-color: #F8FAFC !important;
              border-color: #374151 !important;
          }
          label, div[data-testid="stWidgetLabel"] p {
              color: #111827 !important;
              font-weight: 500 !important;
          }
          section[data-testid="stSidebar"] label,
          section[data-testid="stSidebar"] div[data-testid="stWidgetLabel"] p {
              color: #F8FAFC !important;
          }

          /* SIDEBAR HIGH CONTRAST FIX */
          /* Buttons & links inside sidebar (avoid white text on white buttons) */
          section[data-testid="stSidebar"] div.stButton > button,
          section[data-testid="stSidebar"] div.stLinkButton > a,
          section[data-testid="stSidebar"] div.stDownloadButton > button {
              background-color: #1F2937 !important;
              color: #F8FAFC !important;
              -webkit-text-fill-color: #F8FAFC !important;
              border: 1px solid #475569 !important;
          }
          section[data-testid="stSidebar"] div.stButton > button:hover,
          section[data-testid="stSidebar"] div.stLinkButton > a:hover {
              background-color: #374151 !important;
              border-color: #E51937 !important;
          }
          /* Primary buttons inside sidebar stay Crimson */
          section[data-testid="stSidebar"] div.stButton > button[kind="primary"] {
              background-color: #E51937 !important;
              border-color: #E51937 !important;
              color: #FFFFFF !important;
          }
          /* Expanders inside sidebar */
          section[data-testid="stSidebar"] details,
          section[data-testid="stSidebar"] summary,
          section[data-testid="stSidebar"] div[data-testid="stExpander"] {
              background-color: #1F2937 !important;
              color: #F8FAFC !important;
              border-color: #374151 !important;
              border-radius: 0.5rem !important;
          }
          /* Alerts / info / success boxes inside sidebar */
          section[data-testid="stSidebar"] div[data-testid="stAlert"] {
              background-color: #1E293B !important;
              color: #F8FAFC !important;
              border: 1px solid #475569 !important;
          }
          /* Code / inline badges inside sidebar */
          section[data-testid="stSidebar"] code {
              background-color: #334155 !important;
              color: #F8FAFC !important;
          }
          /* Placeholders & icons inside sidebar inputs */
          section[data-testid="stSidebar"] input::placeholder,
          section[data-testid="stSidebar"] textarea::placeholder {
              color: #CBD5E1 !important;
              -webkit-text-fill-color: #CBD5E1 !important;
          }
          section[data-testid="stSidebar"] svg {
              fill: #F8FAFC !important;
              color: #F8FAFC !important;
          }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        f"""
        <div class="exec-banner">
          <div>
            <div class="exec-badge"><span class="exec-dot"></span>{badge}</div>
            <div class="exec-title">{title}</div>
            <p class="exec-sub">{subtitle}</p>
          </div>
          <a class="exec-hub-link" href="{hub_url}" target="_blank">← Back to Command Hub</a>
        </div>
        """,
        unsafe_allow_html=True,
    )
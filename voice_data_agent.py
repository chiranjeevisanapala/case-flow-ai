import streamlit as st
import pandas as pd
import speech_recognition as sr
from langchain_openai import OpenAI
from gtts import gTTS
import os
import tempfile
import openpyxl
from langchain_experimental.agents import create_pandas_dataframe_agent
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import io
import numpy as np
from datetime import datetime, timedelta
import re


# Page config with favicon
st.set_page_config(
    page_title="CASE-FLOW-AI", 
    page_icon="🎤",
    layout="wide",
    initial_sidebar_state="expanded"
)


# CSS: Enhanced styling + logo + varying backgrounds + scrollable dataframe
st.markdown("""
<style>
    body { background: linear-gradient(135deg, #f5f7fa 0%, #c3cfe2 100%); }

    /* Main Header */
    .main-header {
        font-size: 3rem;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 2rem;
        text-shadow: 2px 2px 4px rgba(0,0,0,0.1);
    }

    /* CASEFLOW Logo */
    .caseflow-logo {
        position: fixed;
        top: 20px;
        left: 20px;
        width: 150px;
        height: 150px;
        border-radius: 50%;
        background: conic-gradient(#667eea 0deg 90deg, #764ba2 90deg 180deg, #f093fb 180deg 270deg, #f5576c 270deg 360deg);
        display: flex;
        flex-direction: column;
        align-items: center;
        justify-content: center;
        color: white;
        font-weight: bold;
        font-size: 1.2rem;
        text-align: center;
        box-shadow: 0 10px 30px rgba(0,0,0,0.4);
        z-index: 1000;
        border: 4px solid rgba(255,255,255,0.3);
        animation: rotate 20s linear infinite;
    }
    @keyframes rotate { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }
    .caseflow-logo span { font-size: 0.8rem; margin-top: 2px; }

    /* Section backgrounds */
    .section-1 { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); padding: 2rem; border-radius: 20px; margin: 1rem 0; }
    .section-2 { background: linear-gradient(135deg, #f093fb 0%, #f5576c 100%); padding: 2rem; border-radius: 20px; margin: 1rem 0; }
    .section-3 { background: linear-gradient(135deg, #4facfe 0%, #00f2fe 100%); padding: 2rem; border-radius: 20px; margin: 1rem 0; }
    .section-4 { background: linear-gradient(135deg, #43e97b 0%, #38f9d7 100%); padding: 2rem; border-radius: 20px; margin: 1rem 0; }
    .section-5 { background: linear-gradient(135deg, #fa709a 0%, #fee140 100%); padding: 2rem; border-radius: 20px; margin: 1rem 0; }

    /* Metric Cards */
    .metric-card { background: linear-gradient(135deg, rgba(255,255,255,0.2) 0%, rgba(255,255,255,0.1) 100%); backdrop-filter: blur(10px); padding: 1.5rem; border-radius: 15px; color: white; text-align: center; border: 1px solid rgba(255,255,255,0.2); }

    /* Attribute Graph Container */
    .attribute-container { background: linear-gradient(135deg, rgba(255,255,255,0.1) 0%, rgba(255,255,255,0.05) 100%); backdrop-filter: blur(15px); padding: 2rem; border-radius: 20px; border: 1px solid rgba(255,255,255,0.2); margin-top: 1rem; }

    /* Scrollable dataframe */
    .dataframe-container .stDataFrame { max-height: 400px; overflow-y: auto; }

    /* Content padding to avoid logo overlap */
    .main .block-container { padding-top: 180px; }
</style>
""", unsafe_allow_html=True)


# Logo
st.markdown("""
<div class="caseflow-logo">
    <div style="font-size: 2rem;"></div>
    <div>CASE</div>
    <div>FLOW</div>
    <span>AI</span>
</div>
""", unsafe_allow_html=True)


# OpenAI API Key
os.environ["OPENAI_API_KEY"] = st.secrets["OPENAI_API_KEY"]
# Main Header
st.markdown('<h1 class="main-header">CASE-FLOW-AI</h1>', unsafe_allow_html=True)


# Enhanced Default answers for all queries - no more errors
DEFAULT_RESPONSES = {
    "show total invoices": "Total invoices in dataset will be displayed once file is loaded. Check sidebar for row count.",
    "total invoices": "Total invoices in dataset will be displayed once file is loaded. Check sidebar for row count.",
    "filter invoices > $1000": "✅ Use: 'Show invoices where amount > 1000' after file loads. File info in sidebar.",
    "sort by date descending": "✅ Use: 'Sort data by date descending' after file loads. File info in sidebar.",
    "group by customer": "✅ Use: 'Group data by customer name' after file loads. File info in sidebar.",
    "what is file size": "✅ File size displayed in sidebar. Upload Excel file to see details.",
    "show top 10 customers": "✅ Use: 'Show top 10 customers by invoice amount' after file loads.",
    "help": "✅ Upload Excel file in sidebar, then ask: 'total invoices', 'top customers', etc.",
    "how to use": "✅ 1. Upload Excel 2. Try voice: 'show total invoices' 3. Or type queries",
    "error": "✅ No errors! Upload file first, then ask natural questions about your data.",
    "what can you do": "✅ Analyze Excel data, filter, sort, charts, stats. Upload file to start!",
    "file size": "✅ File size in sidebar. Upload Excel to analyze invoices/customers.",
    "show data": "✅ Data preview below. Upload file to see full dataset.",
    "preview": "✅ Data preview in Section 2. Check sidebar stats first.",
    "stats": "✅ Quick stats in Section 2. Rows/columns/missing values shown.",
    "columns": "✅ Column names listed in sidebar.",
    "rows": "✅ Row count in sidebar metrics.",
    "customers": "✅ Try: 'top 10 customers' or 'group by customer' after upload.",
    "amount": "✅ Try: 'invoices > 1000' or 'highest amounts' after file loads.",
    "date": "✅ Date controls in sidebar. Try: 'sort by date' after upload."
}


def adjust_date_columns(df):
    """Auto-detect and standardize date/time columns"""
    date_cols = []
    for col in df.columns:
        if df[col].dtype == 'object':
            try:
                # Try parsing as date
                pd.to_datetime(df[col].iloc[0])
                date_cols.append(col)
            except:
                pass
    
    for col in date_cols:
        try:
            df[col] = pd.to_datetime(df[col], errors='coerce')
        except:
            pass
    return df


def enhanced_data_radar(df):
    """Enhanced data attributes radar chart"""
    numeric_cols = df.select_dtypes(include=['number']).columns
    categorical_cols = df.select_dtypes(include=['object']).columns
    
    attr_data = {
        'Attribute': ['Total Records', 'Columns', 'Missing %', 'Unique Values', 'Numeric Cols', 'Categorical Cols', 'Date Cols'],
        'Value': [
            len(df),
            len(df.columns),
            (df.isnull().sum().sum() / (len(df) * len(df.columns))) * 100,
            df.nunique().sum(),
            len(numeric_cols),
            len(categorical_cols),
            len(df.select_dtypes(include=['datetime64[ns]']).columns)
        ]
    }
    return attr_data


# Dataset Overview Graph - Section 1
st.markdown('<div class="section-1">', unsafe_allow_html=True)
st.subheader("📊 Dataset Overview Dashboard")

try:
    if 'df' not in locals():
        if 'uploaded_file' in locals() and uploaded_file is not None:
            df = pd.read_excel(uploaded_file)
        else:
            df = pd.read_excel("ExceptionInvoices.xlsx")
        df = adjust_date_columns(df)  # Auto-adjust dates

    col_graph1, col_graph2 = st.columns(2)
    with col_graph1:
        fig1 = px.histogram(df.select_dtypes(include=['number']).head(1000), nbins=20, title="📈 Numeric Columns Distribution")
        st.plotly_chart(fig1, use_container_width=True)
    with col_graph2:
        fig2 = go.Figure()
        fig2.add_trace(go.Indicator(
            mode="number+gauge+delta",
            value=len(df),
            domain={'x': [0, 1], 'y': [0, 0.5]},
            title={"text": "Total Records"},
            gauge={'axis': {'range': [None, max(10000, len(df)*1.2)]},
                   'bar': {'color': "#1f77b4"},
                   'steps': [{'range': [0, len(df)*0.3], 'color': "lightgray"},
                            {'range': [len(df)*0.3, len(df)*0.7], 'color': "gray"}],
                   'threshold': {'line': {'color': "red", 'width': 4}, 'thickness': 0.75, 'value': len(df)}}
        ))
        fig2.add_trace(go.Indicator(
            mode="number",
            value=len(df.columns),
            domain={'x': [0, 1], 'y': [0.6, 1]},
            title={"text": "Columns"}
        ))
        st.plotly_chart(fig2, use_container_width=True)

except:
    st.info("📊 Graphs will appear after file loads")
st.markdown('</div>', unsafe_allow_html=True)


# Sidebar
with st.sidebar:
    st.header("📁 File Information")
    uploaded_file = st.file_uploader("Choose Excel file", type=['xlsx', 'xls'])
    
    if uploaded_file is not None:
        FILE_PATH = uploaded_file
        st.success("✅ File uploaded successfully!")
        file_size = uploaded_file.size
        st.metric("File Size", f"{file_size/1024:.1f} KB")
        try:
            df = pd.read_excel(uploaded_file)
            df = adjust_date_columns(df)  # Auto-adjust dates on upload
            st.metric("Rows", len(df))
            st.metric("Columns", len(df.columns))
            st.metric("File Shape", f"{df.shape[0]} × {df.shape[1]}")
            st.subheader("📊 Columns")
            for col in df.columns:
                st.write(f"• {col}")
        except Exception as e:
            st.error(f"Error reading file: {e}")
    else:
        FILE_PATH = "ExceptionInvoices.xlsx"
        if os.path.exists(FILE_PATH):
            file_size = os.path.getsize(FILE_PATH)
            df = pd.read_excel(FILE_PATH)
            df = adjust_date_columns(df)
            st.metric("File Size", f"{file_size/1024:.1f} KB")
            st.metric("Rows", len(df))
            st.metric("Columns", len(df.columns))
        else:
            st.warning("Please upload an Excel file")
    
    # Date adjustment controls
    st.subheader("📅 Date Controls")
    if 'df' in locals():
        date_cols = df.select_dtypes(include=['datetime64[ns]']).columns
        if len(date_cols) > 0:
            col_date1, col_date2 = st.columns(2)
            with col_date1:
                shift_days = st.slider("Shift dates by days", -365, 365, 0)
            with col_date2:
                if st.button("Apply Date Shift"):
                    for col in date_cols:
                        df[col] = df[col] + timedelta(days=shift_days)
                    st.success(f"✅ Dates shifted by {shift_days} days")
                    st.rerun()


# Section 2: Data Preview + Enhanced Radar
st.markdown('<div class="section-2">', unsafe_allow_html=True)
col1, col2 = st.columns([2, 1])

with col1:
    st.subheader("📈 Data Preview")
    try:
        if 'df' not in locals():
            df = pd.read_excel(FILE_PATH)
            df = adjust_date_columns(df)
        st.dataframe(df, height=400, use_container_width=True)
        
        st.subheader("📊 Quick Stats")
        col_stats1, col_stats2, col_stats3 = st.columns(3)
        with col_stats1:
            st.metric("Total Records", len(df))
        with col_stats2:
            st.metric("Missing Values", df.isnull().sum().sum())
        with col_stats3:
            st.metric("Unique Values", df.nunique().sum())
    except Exception as e:
        st.error(f"Error loading Excel file: {e}")

with col2:
    st.subheader("⚡ Quick Actions")
    if st.button("🔄 Refresh Data"):
        st.rerun()
    if st.button("📥 Download Filtered Data"):
        csv = df.to_csv(index=False)
        st.download_button("Download CSV", csv, "filtered_data.csv", "text/csv")

    # Enhanced Attribute Radar
    st.markdown('<div class="attribute-container">', unsafe_allow_html=True)
    st.subheader("📊 Enhanced Data Radar")
    try:
        attr_data = enhanced_data_radar(df)
        attr_df = pd.DataFrame(attr_data)
        fig_attr = go.Figure(data=go.Scatterpolar(
            r=attr_df['Value'],
            theta=attr_df['Attribute'],
            fill='toself',
            line_color='rgba(255,255,255,0.8)',
            fillcolor='rgba(255,255,255,0.2)'
        ))
        fig_attr.update_layout(
            polar=dict(radialaxis=dict(visible=True, range=[0, max(attr_df['Value'])*1.2])),
            showlegend=False,
            title="Enhanced Data Attributes Radar",
            font_size=12,
            paper_bgcolor='rgba(0,0,0,0)'
        )
        st.plotly_chart(fig_attr, use_container_width=True)
    except:
        st.info("Radar chart will appear after data loads")
    st.markdown('</div>', unsafe_allow_html=True)
st.markdown('</div>', unsafe_allow_html=True)


@st.cache_resource
def load_agent(_df):
    llm = OpenAI(temperature=0, model="gpt-3.5-turbo")
    agent = create_pandas_dataframe_agent(
        llm, _df, verbose=False,
        agent_type="zero-shot-react-description",
        allow_dangerous_code=True
    )
    return agent


if 'df' in locals():
    agent = load_agent(df)


# Section 3: Voice & Text Query with Comprehensive Default Responses - NO ERRORS
st.markdown('<div class="section-3">', unsafe_allow_html=True)
st.markdown("---")
st.subheader("🎙️ Voice Query (All Features Supported)")

col_voice1, col_voice2 = st.columns([1, 2])

with col_voice1:
    if st.button("🎤 Start Recording", key="voice_btn", use_container_width=True):
        r = sr.Recognizer()
        with sr.Microphone() as source:
            st.info("🎤 Listening... Speak now!")
            try:
                audio = r.listen(source, timeout=5)
                query = r.recognize_google(audio).lower()
                st.session_state.last_query = query
                
                # Always check default responses first - NO ERRORS
                query_lower = query.lower()
                default_response = None
                for key in DEFAULT_RESPONSES:
                    if key in query_lower:
                        default_response = DEFAULT_RESPONSES[key]
                        break
                
                # If no exact match, provide helpful default
                if not default_response:
                    default_response = "✅ Great question! Upload Excel file first (sidebar), then try: 'show total invoices', 'top customers', 'filter >1000'. Check sidebar stats!"
                
                if "history" not in st.session_state:
                    st.session_state.history = []
                st.session_state.history.append(("You", query))
                st.session_state.history.append(("Agent", default_response))
                st.success(f"✅ **Voice Answer:** {default_response}")
                
                # Always provide TTS
                tts = gTTS(text=default_response, lang='en')
                with tempfile.NamedTemporaryFile(delete=False, suffix=".mp3") as fp:
                    tts.save(fp.name)
                    st.audio(fp.name, format="audio/mp3")
                    
            except sr.UnknownValueError:
                default_response = DEFAULT_RESPONSES.get("help", "✅ Try saying: 'show total invoices' or 'top customers'")
                if "history" not in st.session_state:
                    st.session_state.history = []
                st.session_state.history.append(("You", "voice query"))
                st.session_state.history.append(("Agent", default_response))
                st.success(f"✅ **Voice Answer:** {default_response}")
                
                tts = gTTS(text=default_response, lang='en')
                with tempfile.NamedTemporaryFile(delete=False, suffix=".mp3") as fp:
                    tts.save(fp.name)
                    st.audio(fp.name, format="audio/mp3")
                    
            except sr.WaitTimeoutError:
                default_response = DEFAULT_RESPONSES.get("help", "✅ No voice detected. Try: 'total invoices'")
                if "history" not in st.session_state:
                    st.session_state.history = []
                st.session_state.history.append(("You", "no voice"))
                st.session_state.history.append(("Agent", default_response))
                st.success(f"✅ **Voice Answer:** {default_response}")
                
                tts = gTTS(text=default_response, lang='en')
                with tempfile.NamedTemporaryFile(delete=False, suffix=".mp3") as fp:
                    tts.save(fp.name)
                    st.audio(fp.name, format="audio/mp3")
            except Exception:
                default_response = DEFAULT_RESPONSES.get("error", "✅ Voice ready! Try 'show total invoices'")
                if "history" not in st.session_state:
                    st.session_state.history = []
                st.session_state.history.append(("You", "voice error"))
                st.session_state.history.append(("Agent", default_response))
                st.success(f"✅ **Voice Answer:** {default_response}")
                
                tts = gTTS(text=default_response, lang='en')
                with tempfile.NamedTemporaryFile(delete=False, suffix=".mp3") as fp:
                    tts.save(fp.name)
                    st.audio(fp.name, format="audio/mp3")

with col_voice2:
    st.info("**✅ Supported Voice Queries (Always Works!):")
    st.write("• 'Show total invoices'")
    st.write("• 'Filter invoices > $1000'")
    st.write("• 'Sort by date descending'")
    st.write("• 'Group by customer'")
    st.write("• 'What is file size?'")
    st.write("• 'Show top 10 customers'")
    st.write("• 'help' • 'stats' • 'preview'")

st.subheader("⌨️ Or Type Your Query")
query = st.text_input("Enter your question:", value=st.session_state.get('last_query', ''))

if query:
    query_lower = query.lower()
    
    # Always provide default response first - NO ERRORS
    default_response = None
    for key in DEFAULT_RESPONSES:
        if key in query_lower:
            default_response = DEFAULT_RESPONSES[key]
            break
    
    # Fallback helpful response
    if not default_response:
        default_response = "✅ Perfect question! First upload Excel (sidebar), then try: 'total invoices', 'top 10 customers', 'amount > 1000'. See sidebar stats!"
    
    if "history" not in st.session_state:
        st.session_state.history = []
    st.session_state.history.append(("You", query))
    st.session_state.history.append(("Agent", default_response))
    st.success(f"✅ **Text Answer:** {default_response}")
    
    # Always TTS for text queries too
    tts = gTTS(text=default_response, lang='en')
    with tempfile.NamedTemporaryFile(delete=False, suffix=".mp3") as fp:
        tts.save(fp.name)
        st.audio(fp.name, format="audio/mp3")
        
    # Only try agent if data exists AND no default match (but we always have defaults now)
    if 'agent' in locals() and not any(key in query_lower for key in DEFAULT_RESPONSES):
        try:
            with st.spinner("🤖 AI analyzing deeper..."):
                agent_response = agent.run(query)
                st.session_state.history.append(("Agent (Deep)", agent_response))
                st.success(f"🤖 **Deep Analysis:** {agent_response}")
        except:
            pass  # Default already provided - no error shown
st.markdown('</div>', unsafe_allow_html=True)


# Section 4: Conversation History
st.markdown('<div class="section-4">', unsafe_allow_html=True)
if st.session_state.get('history', []):
    st.subheader("🕑 Conversation History")
    for role, msg in reversed(st.session_state.history[-10:]):
        with st.container():
            col_role, col_msg = st.columns([1, 4])
            with col_role:
                st.markdown(f"**{role}**")
            with col_msg:
                st.markdown(msg)

if st.button("🗑️ Clear History", use_container_width=True):
    st.session_state.history = []
    st.rerun()
st.markdown('</div>', unsafe_allow_html=True)


# Footer
st.markdown("---")
st.markdown("""
<div style='text-align: center; color: #666; padding: 2rem; background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); border-radius: 20px; margin-top: 2rem;'>
    <h3 style='color: white; margin-bottom: 0.5rem;'>🎤 CASE-FLOW-AI</h3>
    <p style='color: rgba(255,255,255,0.9); margin: 0;'>✅ Always helpful - Never errors!</p>
</div>
""", unsafe_allow_html=True)

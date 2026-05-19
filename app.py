import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import date
from pathlib import Path

st.set_page_config(page_title="Project Management Dashboard", page_icon="📊", layout="wide")

DATA_FILE = Path("project_data.xlsx")

STATUS_ORDER = ["Not Started", "In Progress", "On Hold", "Completed"]
PRIORITY_ORDER = ["Low", "Medium", "High", "Critical"]


def seed_data():
    projects = pd.DataFrame([
        {"Project ID": "25010", "Project Name": "Denka Tuas South", "Client": "Denka", "Project Manager": "Ye Min", "Start Date": "2026-05-01", "Target COD": "2026-12-15", "Status": "In Progress", "Budget SGD": 1200000, "Remarks": "Solar PV project"},
        {"Project ID": "25011", "Project Name": "ST Marine Carport", "Client": "ST Marine", "Project Manager": "Ye Min", "Start Date": "2026-05-15", "Target COD": "2027-01-30", "Status": "In Progress", "Budget SGD": 850000, "Remarks": "Carport PV with lighting"},
        {"Project ID": "25012", "Project Name": "REC Solarising", "Client": "REC", "Project Manager": "Ye Min", "Start Date": "2026-04-10", "Target COD": "2026-11-30", "Status": "In Progress", "Budget SGD": 950000, "Remarks": "Rooftop PV"},
    ])

    major_tasks = pd.DataFrame([
        {"Project ID": "25010", "Major Task": "Design & Engineering", "Weight %": 20, "Progress %": 60, "Owner": "Engineering", "Status": "In Progress"},
        {"Project ID": "25010", "Major Task": "Authority Submission", "Weight %": 15, "Progress %": 30, "Owner": "QP / LEW", "Status": "In Progress"},
        {"Project ID": "25010", "Major Task": "Procurement", "Weight %": 20, "Progress %": 10, "Owner": "Procurement", "Status": "In Progress"},
        {"Project ID": "25010", "Major Task": "Installation", "Weight %": 30, "Progress %": 0, "Owner": "EPC", "Status": "Not Started"},
        {"Project ID": "25010", "Major Task": "Testing & Commissioning", "Weight %": 15, "Progress %": 0, "Owner": "Commissioning", "Status": "Not Started"},
        {"Project ID": "25011", "Major Task": "Design & Engineering", "Weight %": 25, "Progress %": 45, "Owner": "Engineering", "Status": "In Progress"},
        {"Project ID": "25011", "Major Task": "Authority Submission", "Weight %": 15, "Progress %": 20, "Owner": "QP / LEW", "Status": "In Progress"},
        {"Project ID": "25011", "Major Task": "Procurement", "Weight %": 20, "Progress %": 5, "Owner": "Procurement", "Status": "In Progress"},
        {"Project ID": "25011", "Major Task": "Installation", "Weight %": 30, "Progress %": 0, "Owner": "EPC", "Status": "Not Started"},
        {"Project ID": "25011", "Major Task": "Testing & Commissioning", "Weight %": 10, "Progress %": 0, "Owner": "Commissioning", "Status": "Not Started"},
        {"Project ID": "25012", "Major Task": "Site Survey", "Weight %": 10, "Progress %": 100, "Owner": "PM / EPC", "Status": "Completed"},
        {"Project ID": "25012", "Major Task": "Design & Engineering", "Weight %": 25, "Progress %": 70, "Owner": "Engineering", "Status": "In Progress"},
        {"Project ID": "25012", "Major Task": "Authority Submission", "Weight %": 20, "Progress %": 35, "Owner": "QP / LEW", "Status": "In Progress"},
        {"Project ID": "25012", "Major Task": "Procurement", "Weight %": 20, "Progress %": 15, "Owner": "Procurement", "Status": "In Progress"},
        {"Project ID": "25012", "Major Task": "Installation", "Weight %": 25, "Progress %": 0, "Owner": "EPC", "Status": "Not Started"},
    ])

    tasks = pd.DataFrame([
        {"Project ID": "25010", "Task": "Complete layout drawing", "Major Task": "Design & Engineering", "Owner": "Engineering", "Start Date": "2026-05-01", "Due Date": "2026-05-25", "Status": "In Progress", "Priority": "High", "Progress %": 70, "Remarks": "Waiting for final building drawings"},
        {"Project ID": "25010", "Task": "Prepare SLD", "Major Task": "Design & Engineering", "Owner": "Engineering", "Start Date": "2026-05-05", "Due Date": "2026-05-28", "Status": "In Progress", "Priority": "High", "Progress %": 50, "Remarks": "To be reviewed by LEW"},
        {"Project ID": "25010", "Task": "Submit URA/BCA/JTC", "Major Task": "Authority Submission", "Owner": "QP", "Start Date": "2026-05-15", "Due Date": "2026-06-20", "Status": "In Progress", "Priority": "Critical", "Progress %": 30, "Remarks": "Authority submission in progress"},
        {"Project ID": "25010", "Task": "Finalize EPC procurement", "Major Task": "Procurement", "Owner": "Procurement", "Start Date": "2026-06-01", "Due Date": "2026-06-30", "Status": "Not Started", "Priority": "High", "Progress %": 0, "Remarks": "Pending approval"},
        {"Project ID": "25011", "Task": "Carport lighting design", "Major Task": "Design & Engineering", "Owner": "Engineering", "Start Date": "2026-05-18", "Due Date": "2026-06-05", "Status": "In Progress", "Priority": "Medium", "Progress %": 40, "Remarks": "Client requested lighting"},
        {"Project ID": "25011", "Task": "Trenching route confirmation", "Major Task": "Design & Engineering", "Owner": "EPC", "Start Date": "2026-05-20", "Due Date": "2026-06-10", "Status": "In Progress", "Priority": "High", "Progress %": 30, "Remarks": "Actual route increased"},
        {"Project ID": "25012", "Task": "Switch room survey", "Major Task": "Site Survey", "Owner": "PM / EPC", "Start Date": "2026-04-10", "Due Date": "2026-04-15", "Status": "Completed", "Priority": "High", "Progress %": 100, "Remarks": "Completed"},
        {"Project ID": "25012", "Task": "Roof survey with boom lift", "Major Task": "Site Survey", "Owner": "PM / EPC", "Start Date": "2026-04-16", "Due Date": "2026-04-20", "Status": "Completed", "Priority": "High", "Progress %": 100, "Remarks": "Completed"},
        {"Project ID": "25012", "Task": "Structural assessment", "Major Task": "Design & Engineering", "Owner": "PE", "Start Date": "2026-04-21", "Due Date": "2026-05-30", "Status": "In Progress", "Priority": "Critical", "Progress %": 60, "Remarks": "Pending final report"},
    ])

    with pd.ExcelWriter(DATA_FILE, engine="openpyxl") as writer:
        projects.to_excel(writer, sheet_name="Projects", index=False)
        major_tasks.to_excel(writer, sheet_name="Major Tasks", index=False)
        tasks.to_excel(writer, sheet_name="Tasks", index=False)


def load_data():
    if not DATA_FILE.exists():
        seed_data()
    projects = pd.read_excel(DATA_FILE, sheet_name="Projects")
    major_tasks = pd.read_excel(DATA_FILE, sheet_name="Major Tasks")
    tasks = pd.read_excel(DATA_FILE, sheet_name="Tasks")
    return projects, major_tasks, tasks


def save_data(projects, major_tasks, tasks):
    with pd.ExcelWriter(DATA_FILE, engine="openpyxl") as writer:
        projects.to_excel(writer, sheet_name="Projects", index=False)
        major_tasks.to_excel(writer, sheet_name="Major Tasks", index=False)
        tasks.to_excel(writer, sheet_name="Tasks", index=False)


def calc_project_progress(project_id, major_tasks):
    df = major_tasks[major_tasks["Project ID"].astype(str) == str(project_id)].copy()
    if df.empty:
        return 0.0
    total_weight = df["Weight %"].sum()
    if total_weight == 0:
        return round(df["Progress %"].mean(), 1)
    return round((df["Weight %"] * df["Progress %"]).sum() / total_weight, 1)


def status_badge(status):
    colors = {
        "Completed": "#DCFCE7",
        "In Progress": "#DBEAFE",
        "On Hold": "#FEF3C7",
        "Not Started": "#F3F4F6",
    }
    return f"background-color: {colors.get(status, '#F3F4F6')}; padding: 4px 10px; border-radius: 999px;"


st.markdown("""
<style>
.block-container {padding-top: 1.5rem;}
.metric-card {border: 1px solid #E5E7EB; padding: 18px; border-radius: 18px; background: #FFFFFF; box-shadow: 0 1px 2px rgba(0,0,0,0.04);} 
.big-title {font-size: 32px; font-weight: 800; margin-bottom: 0px;}
.subtle {color: #6B7280; font-size: 14px;}
.section-title {font-size: 22px; font-weight: 700; margin-top: 20px;}
</style>
""", unsafe_allow_html=True)

projects, major_tasks, tasks = load_data()
projects["Overall Progress %"] = projects["Project ID"].apply(lambda x: calc_project_progress(x, major_tasks))

st.sidebar.title("📌 Project Tracker")
page = st.sidebar.radio("Navigation", ["Overall Dashboard", "Individual Project", "Edit Data"], index=0)
st.sidebar.markdown("---")
st.sidebar.caption("Data source: project_data.xlsx")

if page == "Overall Dashboard":
    st.markdown('<div class="big-title">📊 Overall Project Dashboard</div>', unsafe_allow_html=True)
    st.markdown('<div class="subtle">Project summary, task summary, and overall progress overview.</div>', unsafe_allow_html=True)

    total_projects = len(projects)
    active_projects = len(projects[projects["Status"] == "In Progress"])
    completed_tasks = len(tasks[tasks["Status"] == "Completed"])
    total_tasks = len(tasks)
    avg_progress = round(projects["Overall Progress %"].mean(), 1) if total_projects else 0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Projects", total_projects)
    c2.metric("Active Projects", active_projects)
    c3.metric("Tasks Completed", f"{completed_tasks}/{total_tasks}")
    c4.metric("Average Progress", f"{avg_progress}%")

    st.markdown('<div class="section-title">Project Summary</div>', unsafe_allow_html=True)
    summary_cols = ["Project ID", "Project Name", "Client", "Project Manager", "Status", "Target COD", "Overall Progress %", "Budget SGD"]
    st.dataframe(projects[summary_cols], use_container_width=True, hide_index=True)

    left, right = st.columns(2)
    with left:
        fig = px.bar(projects, x="Project Name", y="Overall Progress %", text="Overall Progress %", title="Overall Project Progress")
        fig.update_traces(texttemplate="%{text}%", textposition="outside")
        fig.update_layout(yaxis_range=[0, 100])
        st.plotly_chart(fig, use_container_width=True)
    with right:
        task_status = tasks["Status"].value_counts().reset_index()
        task_status.columns = ["Status", "Count"]
        fig2 = px.pie(task_status, names="Status", values="Count", title="Task Status Summary", hole=0.45)
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown('<div class="section-title">Task Summary</div>', unsafe_allow_html=True)
    task_summary = tasks.groupby(["Project ID", "Status"]).size().reset_index(name="Task Count")
    st.dataframe(task_summary, use_container_width=True, hide_index=True)

elif page == "Individual Project":
    st.markdown('<div class="big-title">📁 Individual Project</div>', unsafe_allow_html=True)
    selected = st.selectbox("Select Project", projects["Project ID"].astype(str) + " - " + projects["Project Name"].astype(str))
    selected_id = selected.split(" - ")[0]
    project = projects[projects["Project ID"].astype(str) == selected_id].iloc[0]
    project_tasks = tasks[tasks["Project ID"].astype(str) == selected_id]
    project_major = major_tasks[major_tasks["Project ID"].astype(str) == selected_id]

    st.markdown('<div class="section-title">Project Overview</div>', unsafe_allow_html=True)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Project ID", project["Project ID"])
    c2.metric("Client", project["Client"])
    c3.metric("Status", project["Status"])
    c4.metric("Overall Progress", f"{project['Overall Progress %']}%")

    st.progress(int(project["Overall Progress %"]) / 100)

    overview = pd.DataFrame({
        "Item": ["Project Name", "Project Manager", "Start Date", "Target COD", "Budget SGD", "Remarks"],
        "Details": [project["Project Name"], project["Project Manager"], project["Start Date"], project["Target COD"], project["Budget SGD"], project["Remarks"]]
    })
    st.dataframe(overview, hide_index=True, use_container_width=True)

    st.markdown('<div class="section-title">Major Tasks</div>', unsafe_allow_html=True)
    st.dataframe(project_major, use_container_width=True, hide_index=True)
    if not project_major.empty:
        fig = px.bar(project_major, x="Major Task", y="Progress %", text="Progress %", title="Major Task Progress")
        fig.update_traces(texttemplate="%{text}%", textposition="outside")
        fig.update_layout(yaxis_range=[0, 100])
        st.plotly_chart(fig, use_container_width=True)

    st.markdown('<div class="section-title">Tasks</div>', unsafe_allow_html=True)
    st.dataframe(project_tasks, use_container_width=True, hide_index=True)

elif page == "Edit Data":
    st.markdown('<div class="big-title">✏️ Edit Data</div>', unsafe_allow_html=True)
    st.info("Edit the tables below and click Save. For heavier use, connect this app to Google Sheets, Airtable, Supabase, or PostgreSQL.")

    tab1, tab2, tab3 = st.tabs(["Projects", "Major Tasks", "Tasks"])
    with tab1:
        edited_projects = st.data_editor(projects.drop(columns=["Overall Progress %"], errors="ignore"), use_container_width=True, num_rows="dynamic")
    with tab2:
        edited_major = st.data_editor(major_tasks, use_container_width=True, num_rows="dynamic")
    with tab3:
        edited_tasks = st.data_editor(tasks, use_container_width=True, num_rows="dynamic")

    if st.button("💾 Save Changes", type="primary"):
        save_data(edited_projects, edited_major, edited_tasks)
        st.success("Saved successfully. Please refresh the page to see updated dashboard calculations.")

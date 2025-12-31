import asyncio
import os
from datetime import datetime
from typing import Optional, Dict
import streamlit as st
from strands import Agent, tool
from strands.models.openai import OpenAIModel
from openpyxl import Workbook

# ============================================================================
# STREAMLIT PAGE CONFIG
# ============================================================================

st.set_page_config(
    page_title="CPI Multi-Agent System",
    page_icon="🤖",
    layout="wide"
)

# ============================================================================
# SESSION STATE INITIALIZATION
# ============================================================================

if "messages" not in st.session_state:
    st.session_state.messages = []

if "orchestrator" not in st.session_state:
    st.session_state.orchestrator = None

if "initialized" not in st.session_state:
    st.session_state.initialized = False

if "agent_logs" not in st.session_state:
    st.session_state.agent_logs = []

if "show_domain_tabs" not in st.session_state:
    st.session_state.show_domain_tabs = True

if "show_report_buttons" not in st.session_state:
    st.session_state.show_report_buttons = False

if "current_domain" not in st.session_state:
    st.session_state.current_domain = None

if "pending_selection" not in st.session_state:
    st.session_state.pending_selection = None

# ============================================================================
# TOOL DEFINITIONS
# ============================================================================

@tool
async def ask_user(question: str) -> str:
    """
    Interact with the user by displaying a message in the chat.
    This tool handles agent-to-user communication in the Streamlit interface.

    Args:
        question: The question or message to display to the user
    Returns:
        Confirmation that the message was displayed
    """
    # Add agent message to chat
    st.session_state.messages.append({"role": "assistant", "content": question})
    
    # Log the interaction
    st.session_state.agent_logs.append({
        "timestamp": datetime.now().strftime("%H:%M:%S"),
        "type": "USER_INTERACTION",
        "message": question
    })
    
    return "Message displayed to user. Waiting for their response."


@tool
async def show_domain_options() -> str:
    """
    Display domain selection tabs for the user to choose a service category.
    Available domains: Reports, Payments, Mortgage, Claims
    
    Returns:
        Confirmation that options are displayed
    """
    st.session_state.show_domain_tabs = True
    st.session_state.show_report_buttons = False
    
    st.session_state.agent_logs.append({
        "timestamp": datetime.now().strftime("%H:%M:%S"),
        "type": "DOMAIN_OPTIONS_SHOWN",
        "message": "Domain selection tabs displayed"
    })
    
    return "Domain selection tabs are now displayed. Waiting for user to select a domain."


@tool
async def show_report_options() -> str:
    """
    Display report type buttons for the user to choose which CPI report to generate.
    Available reports: CPI ACH Refund, CPI Premium Billing, CPI D&L Impairment
    
    Returns:
        Confirmation that report options are displayed
    """
    st.session_state.show_report_buttons = True
    st.session_state.show_domain_tabs = False
    
    st.session_state.agent_logs.append({
        "timestamp": datetime.now().strftime("%H:%M:%S"),
        "type": "REPORT_OPTIONS_SHOWN",
        "message": "Report type buttons displayed"
    })
    
    return "Report type buttons are now displayed. Waiting for user to select a report type."


@tool
async def serve_excel_report(
    report_name: str,
    account_number: str,
    report_date: Optional[str] = None
) -> Dict:
    """
    Generate an Excel report and return file path details.

    Args:
        report_name: Name of the report (e.g., CPI ACH Refund)
        account_number: Account number
        report_date: Report date in YYYY-MM-DD format (optional)

    Returns:
        Dictionary containing report metadata and file path
    """
    
    # Log report generation
    st.session_state.agent_logs.append({
        "timestamp": datetime.now().strftime("%H:%M:%S"),
        "type": "REPORT_GENERATION",
        "report_name": report_name,
        "account_number": account_number
    })

    # Default report date
    if report_date is None:
        report_date = datetime.utcnow().strftime("%Y-%m-%d")

    # Mock SQL Data (CPI ACH Refund)
    mock_data = [
        {
            "Policy No": "CPI-PL-10001",
            "Borrower": "Giri",
            "Loan No": "LN-90001",
            "Loan SFx": "A1",
            "Issued Prem": 1450.75,
            "Free Amt": 200.00,
            "Tax Amt": 95.30,
            "Total": 1346.05,
            "Pmt Decrease": 42.15,
            "Orig Pmt": 385.20,
            "Reason": "Early Payoff",
            "Refund Type": "ACH",
            "Tran Date": "2025-12-10",
            "Eff Date": "2024-01-15",
            "Exp Date": "2026-01-15",
            "Can Date": "2025-12-05",
            "APR": 7.25,
            "Earned Prem": 104.70,
            "Process Date": "2025-12-11"
        }
    ]

    # Create Excel Workbook
    wb = Workbook()

    # Tab 1: Metadata
    ws_meta = wb.active
    ws_meta.title = "Report_Info"
    ws_meta.append(["Report Name", report_name])
    ws_meta.append(["Account Number", account_number])
    ws_meta.append(["Report Date", report_date])
    ws_meta.append(["Generated At", datetime.utcnow().isoformat()])
    ws_meta.append([])

    # Tab 2: Report Data
    ws_data = wb.create_sheet(title="CPI_ACH_Refund")

    headers = list(mock_data[0].keys())
    ws_data.append(headers)

    for row in mock_data:
        ws_data.append([row[h] for h in headers])

    # Save File
    os.makedirs("generated_reports", exist_ok=True)

    safe_report_name = report_name.replace(" ", "_")
    file_name = f"{safe_report_name}_{account_number}_{report_date}.xlsx"
    file_path = os.path.join("generated_reports", file_name)

    wb.save(file_path)
    
    # Store file path for download button
    st.session_state.messages.append({
        "role": "assistant", 
        "content": f"✅ Report generated successfully!\n\n**Report:** {report_name}\n**Account:** {account_number}\n**Date:** {report_date}",
        "file_path": file_path,
        "file_name": file_name
    })

    return {
        "status": "success",
        "report_name": report_name,
        "account_number": account_number,
        "report_date": report_date,
        "file_path": file_path
    }


# ============================================================================
# REPORT AGENT AS TOOL
# ============================================================================

@tool
async def report_agent_tool(user_request: str) -> str:
    """
    CPI Reporting Agent that handles report generation requests.
    
    Args:
        user_request: The user's request or query about CPI reports
        
    Returns:
        Response from the report agent
    """
    
    # Log agent activation
    st.session_state.agent_logs.append({
        "timestamp": datetime.now().strftime("%H:%M:%S"),
        "type": "AGENT_ACTIVATION",
        "agent": "Report Agent",
        "request": user_request
    })
    
    # Create Report Agent
    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        raise ValueError("OPENAI_API_KEY environment variable is not set")
    
    model = OpenAIModel(
        client_args={"api_key": api_key},
        model_id="gpt-4o",
        params={"max_tokens": 2000, "temperature": 0.2}
    )
    
    report_agent = Agent(
        model=model,
        tools=[ask_user, serve_excel_report, show_report_options],
        system_prompt="""
You are a CPI Reporting Assistant.

You can generate the following reports only:
- CPI ACH Refund
- CPI Premium Billing
- CPI D&L Impairment

Rules:
- When user first asks about reports or wants to generate a report, call show_report_options() to display the 3 report type buttons.
- After user selects a report type, use ask_user() to collect the account number.
- Report date is optional; use today's date if not provided.
- Do not generate a report until required inputs are valid.
- Call serve_excel_report() once inputs are complete.
- After generation, use ask_user() to ask if they need another report.

Never return plain text. Use only ask_user(), show_report_options(), or serve_excel_report().
"""
    )
    
    # Process the request
    response = await report_agent.invoke_async(user_request)
    
    # Log agent completion
    st.session_state.agent_logs.append({
        "timestamp": datetime.now().strftime("%H:%M:%S"),
        "type": "AGENT_COMPLETION",
        "agent": "Report Agent"
    })
    
    return response


# ============================================================================
# ORCHESTRATOR AGENT CREATION
# ============================================================================

async def create_orchestrator() -> Agent:
    """Create the orchestrator agent with report agent as a tool"""
    
    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        raise ValueError("OPENAI_API_KEY environment variable is not set")
    
    model = OpenAIModel(
        client_args={"api_key": api_key},
        model_id="gpt-4o",
        params={"max_tokens": 2000, "temperature": 0.2}
    )
    
    orchestrator = Agent(
        model=model,
        tools=[report_agent_tool, ask_user, show_domain_options],
        system_prompt="""
You are an Orchestrator Agent that routes user requests to the correct agent.

Available domains:
- Reports: CPI reports (handled by report_agent_tool)
- Payments: Coming soon
- Mortgage: Coming soon  
- Claims: Coming soon

Rules:
- When greeting users or they ask about available services, call show_domain_options() to display domain tabs.
- When user selects "Reports" domain or asks about CPI reports, call report_agent_tool() with their request.
- For other domains (Payments, Mortgage, Claims), use ask_user() to inform them it's coming soon and suggest Reports.
- Always communicate using tools: show_domain_options(), ask_user(), or report_agent_tool().

Never return plain text. Use only tools.
"""
    )
    
    return orchestrator


# ============================================================================
# ASYNC HANDLER FOR AGENT RESPONSES
# ============================================================================

async def process_user_message(user_message: str):
    """Process user message with the orchestrator agent"""
    
    # Log user message
    st.session_state.agent_logs.append({
        "timestamp": datetime.now().strftime("%H:%M:%S"),
        "type": "USER_MESSAGE",
        "message": user_message
    })
    
    # Log orchestrator processing
    st.session_state.agent_logs.append({
        "timestamp": datetime.now().strftime("%H:%M:%S"),
        "type": "ORCHESTRATOR_PROCESSING",
        "message": "Analyzing request..."
    })
    
    # Process with orchestrator
    if not st.session_state.initialized:
        await st.session_state.orchestrator.invoke_async(
            "Use ask_user() to greet the user warmly. Then call show_domain_options() to display the domain selection tabs."
        )
        st.session_state.initialized = True
    else:
        await st.session_state.orchestrator.invoke_async(
            f"User said: {user_message}\n\nAnalyze this request and respond appropriately using tools."
        )


# ============================================================================
# STREAMLIT UI
# ============================================================================

def main():
    # Header
    st.title("🤖 AP Portal Finance Agents")
    st.markdown("*Powered by Orchestrator and Report Agents*")
    
    # Sidebar for agent logs
    with st.sidebar:
        st.header("📊 Agent Activity Logs")
        st.markdown("*Real-time agent operations*")
        
        # Display logs in reverse order (newest first)
        if st.session_state.agent_logs:
            for log in reversed(st.session_state.agent_logs[-10:]):  # Show last 10 logs
                log_type = log.get("type", "UNKNOWN")
                timestamp = log.get("timestamp", "")
                
                if log_type == "AGENT_ACTIVATION":
                    st.info(f"🔄 **{timestamp}** - {log['agent']} activated")
                elif log_type == "AGENT_COMPLETION":
                    st.success(f"✅ **{timestamp}** - {log['agent']} completed")
                elif log_type == "REPORT_GENERATION":
                    st.warning(f"📄 **{timestamp}** - Generating {log['report_name']}")
                elif log_type == "USER_INTERACTION":
                    st.markdown(f"💬 **{timestamp}** - User interaction")
                elif log_type == "ORCHESTRATOR_PROCESSING":
                    st.info(f"🧠 **{timestamp}** - {log['message']}")
                elif log_type == "DOMAIN_OPTIONS_SHOWN":
                    st.success(f"🎯 **{timestamp}** - Domain tabs shown")
                elif log_type == "REPORT_OPTIONS_SHOWN":
                    st.success(f"📋 **{timestamp}** - Report options shown")
        else:
            st.markdown("*No activity yet*")
        
        # Clear logs button
        if st.button("Clear Logs"):
            st.session_state.agent_logs = []
            st.rerun()
    
    # Initialize orchestrator
    if st.session_state.orchestrator is None:
        with st.spinner("Initializing agents..."):
            st.session_state.orchestrator = asyncio.run(create_orchestrator())
    
    # Domain Selection Tabs (shown when agent calls show_domain_options)
    if st.session_state.show_domain_tabs:
        st.markdown("### 🎯 Select a Service Domain")
        
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            if st.button("📊 Reports", use_container_width=True, type="primary"):
                st.session_state.show_domain_tabs = False
                st.session_state.current_domain = "Reports"
                st.session_state.messages.append({"role": "user", "content": "I want to access Reports"})
                with st.spinner("Processing..."):
                    asyncio.run(process_user_message("User selected Reports domain"))
                st.rerun()
        
        with col2:
            if st.button("💳 Payments", use_container_width=True):
                st.session_state.show_domain_tabs = False
                st.session_state.current_domain = "Payments"
                st.session_state.messages.append({"role": "user", "content": "I want to access Payments"})
                with st.spinner("Processing..."):
                    asyncio.run(process_user_message("User selected Payments domain (coming soon)"))
                st.rerun()
        
        with col3:
            if st.button("🏠 Mortgage", use_container_width=True):
                st.session_state.show_domain_tabs = False
                st.session_state.current_domain = "Mortgage"
                st.session_state.messages.append({"role": "user", "content": "I want to access Mortgage"})
                with st.spinner("Processing..."):
                    asyncio.run(process_user_message("User selected Mortgage domain (coming soon)"))
                st.rerun()
        
        with col4:
            if st.button("📋 Claims", use_container_width=True):
                st.session_state.show_domain_tabs = False
                st.session_state.current_domain = "Claims"
                st.session_state.messages.append({"role": "user", "content": "I want to access Claims"})
                with st.spinner("Processing..."):
                    asyncio.run(process_user_message("User selected Claims domain (coming soon)"))
                st.rerun()
        
        st.markdown("---")
    
    # Report Type Buttons (shown when report agent calls show_report_options)
    if st.session_state.show_report_buttons:
        st.markdown("### 📋 Select Report Type")
        
        col1, col2, col3 = st.columns(3)
        
        with col1:
            if st.button("🔄 CPI ACH Refund", use_container_width=True, type="primary"):
                st.session_state.show_report_buttons = False
                st.session_state.messages.append({"role": "user", "content": "CPI ACH Refund"})
                with st.spinner("Processing..."):
                    asyncio.run(process_user_message("User selected CPI ACH Refund report"))
                st.rerun()
        
        with col2:
            if st.button("💰 CPI Premium Billing", use_container_width=True, type="primary"):
                st.session_state.show_report_buttons = False
                st.session_state.messages.append({"role": "user", "content": "CPI Premium Billing"})
                with st.spinner("Processing..."):
                    asyncio.run(process_user_message("User selected CPI Premium Billing report"))
                st.rerun()
        
        with col3:
            if st.button("📉 CPI D&L Impairment", use_container_width=True, type="primary"):
                st.session_state.show_report_buttons = False
                st.session_state.messages.append({"role": "user", "content": "CPI D&L Impairment"})
                with st.spinner("Processing..."):
                    asyncio.run(process_user_message("User selected CPI D&L Impairment report"))
                st.rerun()
        
        st.markdown("---")
    
    # Display chat messages
    for message in st.session_state.messages:
        with st.chat_message(message["role"]):
            st.markdown(message["content"])
            
            # Display download button if message contains file path
            if "file_path" in message and "file_name" in message:
                file_path = message["file_path"]
                file_name = message["file_name"]
                
                if os.path.exists(file_path):
                    with open(file_path, "rb") as file:
                        st.download_button(
                            label="📥 Download Report",
                            data=file,
                            file_name=file_name,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"download_{file_name}"
                        )
    
    # Chat input
    if prompt := st.chat_input("Type your message here..."):
        # Add user message to chat
        st.session_state.messages.append({"role": "user", "content": prompt})
        
        # Display user message
        with st.chat_message("user"):
            st.markdown(prompt)
        
        # Process with agent
        with st.chat_message("assistant"):
            with st.spinner("Thinking..."):
                asyncio.run(process_user_message(prompt))
        
        # Rerun to update UI
        st.rerun()


# ============================================================================
# ENTRY POINT
# ============================================================================

if __name__ == "__main__":
    # Check for API key
    api_key = os.environ.get("OPENAI_API_KEY")
    if not api_key:
        st.error("❌ Error: OPENAI_API_KEY environment variable not set")
        st.info("Please set OPENAI_API_KEY in your environment")
        st.stop()
    
    main()
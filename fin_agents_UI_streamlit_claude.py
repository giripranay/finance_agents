import asyncio
import os
from datetime import datetime
from typing import Optional, Dict
import streamlit as st
from strands import Agent, tool
from strands.models.gemini import GeminiModel
from strands.models.openai import OpenAIModel
from openpyxl import Workbook

# ============================================================================
# STREAMLIT PAGE CONFIG
# ============================================================================

st.set_page_config(
    page_title="AP Portal Finance Agents",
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
    api_key = os.environ.get("GOOGLE_API_KEY") or os.environ.get("OPENAI_API_KEY")
    if not api_key:
        raise ValueError("API key environment variable is not set")
    
    model = OpenAIModel(
        client_args={"api_key": api_key},
        model_id="gpt-4o",
        params={"max_tokens": 2000, "temperature": 0.2}
    )
    
    report_agent = Agent(
        model=model,
        tools=[ask_user, serve_excel_report],
        system_prompt="""
You are a CPI Reporting Assistant.

You can generate the following reports only:
- CPI ACH Refund
- CPI Premium Billing
- CPI D&L Impairment

Rules:
- Always communicate using the ask_user() tool.
- Collect report name and account number in a single question.
- Report date is optional; use today's date if not provided.
- Do not generate a report until required inputs are valid.
- Call serve_excel_report() once inputs are complete.
- After generation, ask if another report is needed.

Never return plain text. Use only ask_user() or serve_excel_report().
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
    
    api_key = os.environ.get("GOOGLE_API_KEY") or os.environ.get("OPENAI_API_KEY")
    if not api_key:
        raise ValueError("API key environment variable is not set")
    
    model = OpenAIModel(
        client_args={"api_key": api_key},
        model_id="gpt-4o",
        params={"max_tokens": 2000, "temperature": 0.2}
    )
    
    orchestrator = Agent(
        model=model,
        tools=[report_agent_tool, ask_user],
        system_prompt="""
You are an Orchestrator Agent that routes user requests to the correct agent.

Available agent:
- Report Agent (report_agent_tool) for all CPI report requests.

Rules:
- Always communicate using the ask_user() tool.
- Analyze the user request and route it to the correct agent.
- If the request is about CPI reports (report, CPI, ACH, refund, billing, premium, D&L, impairment), call report_agent_tool with the full user request.
- For unsupported services (payments, claims, mortgage), inform the user they are coming soon and offer CPI reports.
- For greetings, unclear requests, or capability questions, respond using ask_user().

Never return plain text. Use only ask_user() or agent tools.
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
            "Use ask_user() to greet the user warmly. Introduce yourself as the Orchestrator Agent. Explain that you can route them to specialized agents. List the available services: CPI Reports (ACH Refund, Premium Billing, D&L Impairment). Mention that Payments, Claims, and Mortgage services are coming soon. Ask how you can help them today."
        )
        st.session_state.initialized = True
    else:
        await st.session_state.orchestrator.invoke_async(
            f"User said: {user_message}\n\nAnalyze this request. If it's about CPI reports, call report_agent_tool(). Otherwise, use ask_user() to respond appropriately."
        )


# ============================================================================
# STREAMLIT UI
# ============================================================================

def main():
    # Header
    st.title("🤖 CPI Multi-Agent System")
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
    
    # Display chat messages
    for message in st.session_state.messages:
        with st.chat_message(message["role"]):
            st.markdown(message["content"])
            
            # Display download button if message contains file path
            if "file_path" in message.get("content", ""):
                # Extract file path (simple parsing)
                if "generated_reports/" in message["content"]:
                    try:
                        import re
                        match = re.search(r'generated_reports/([^\s]+\.xlsx)', message["content"])
                        if match:
                            file_path = f"generated_reports/{match.group(1)}"
                            if os.path.exists(file_path):
                                with open(file_path, "rb") as file:
                                    st.download_button(
                                        label="📥 Download Report",
                                        data=file,
                                        file_name=match.group(1),
                                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                    )
                    except Exception as e:
                        pass
    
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
    api_key = os.environ.get("GOOGLE_API_KEY") or os.environ.get("OPENAI_API_KEY")
    if not api_key:
        st.error("❌ Error: API key environment variable not set")
        st.info("Please set GOOGLE_API_KEY or OPENAI_API_KEY in your environment")
        st.stop()
    
    main()
import asyncio
import os
from datetime import datetime
from typing import Optional, Dict
from strands import Agent, tool
from strands.models.gemini import GeminiModel
from strands.models.openai import OpenAIModel
from openpyxl import Workbook
# ============================================================================
# SHARED STATE FOR USER INPUT COLLECTION
# ============================================================================

user_input_queue = asyncio.Queue()
pending_question = {"question": None, "resolved": False}


# ============================================================================
# TOOL DEFINITIONS FOR REPORT AGENT
# ============================================================================



@tool
async def ask_user(question: str) -> str:
    """
    Interact with the user for missing information and return their response.

    Args:
        question: The question to ask the user
    Returns:
        The user's answer as a string
    """
    return input(f"{question}: ")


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

    # -----------------------------
    # Default report date
    # -----------------------------
    if report_date is None:
        report_date = datetime.utcnow().strftime("%Y-%m-%d")

    print(f"\n🔄 Generating Excel report...")
    print(f"   Report: {report_name}")
    print(f"   Account: {account_number}")
    print(f"   Date: {report_date}")

    await asyncio.sleep(1)  # simulate processing delay

    # -----------------------------
    # Mock SQL Data (CPI ACH Refund)
    # -----------------------------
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

    # -----------------------------
    # Create Excel Workbook
    # -----------------------------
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

    # -----------------------------
    # Save File
    # -----------------------------
    os.makedirs("generated_reports", exist_ok=True)

    safe_report_name = report_name.replace(" ", "_")
    file_name = f"{safe_report_name}_{account_number}_{report_date}.xlsx"
    file_path = os.path.join("generated_reports", file_name)

    wb.save(file_path)

    print(f"\n✅ Report generated successfully")
    print(f"   File Path: {file_path}")

    # -----------------------------
    # Return path details
    # -----------------------------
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
    
    This agent interacts with users to collect necessary information and generate reports.
    
    Args:
        user_request: The user's request or query about CPI reports
        
    Returns:
        Response from the report agent
    """
    print("\n" + "="*80)
    print("🤖 REPORT AGENT ACTIVATED")
    print("="*80)
    
    # Create Report Agent with Gemini
    api_key = os.environ.get("GOOGLE_API_KEY")
    if not api_key:
        raise ValueError("GOOGLE_API_KEY environment variable is not set")
    
    # model = GeminiModel(
    #     client_args={
    #         "api_key": api_key,
    #     },
    #     model_id="gemini-2.0-flash-exp",  # Using 2.0 flash experimental
    #     params={
    #         "temperature": 0.2,
    #         "max_output_tokens": 2000,
    #     }
    # )
    model = OpenAIModel(
    client_args={"api_key": "xxx"},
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
- Report date is optional; use today’s date if not provided.
- Do not generate a report until required inputs are valid.
- Call serve_excel_report() once inputs are complete.
- After generation, ask if another report is needed.

Never return plain text. Use only ask_user() or serve_excel_report().
"""
    )
    
    # Process the request
    print(f"\n   [Report Agent thinking...]")
    response = await report_agent.invoke_async(user_request)
    
    print("\n" + "="*80)
    print("🤖 REPORT AGENT COMPLETED")
    print("="*80 + "\n")
    
    return response


# ============================================================================
# ORCHESTRATOR AGENT
# ============================================================================

async def create_orchestrator() -> Agent:
    """Create the orchestrator agent with report agent as a tool"""
    
    api_key = os.environ.get("GOOGLE_API_KEY")
    if not api_key:
        raise ValueError("GOOGLE_API_KEY environment variable is not set")
    
    # model = GeminiModel(
    #     client_args={
    #         "api_key": api_key,
    #     },
    #     model_id="gemini-2.0-flash-exp",
    #     params={
    #         "temperature": 0.3,
    #         "max_output_tokens": 2000,
    #     }
    # )
    model = OpenAIModel(
    client_args={"api_key": "xxx"},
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
# MAIN CONVERSATION LOOP
# ============================================================================

async def handle_user_input():
    """Background task to handle user input"""
    while True:
        try:
            # Check if there's a pending question from an agent
            if pending_question["question"] and not pending_question["resolved"]:
                user_input = await asyncio.get_event_loop().run_in_executor(
                    None, input, "👤 You: "
                )
                await user_input_queue.put(user_input.strip())
        except Exception as e:
            print(f"Error in input handler: {e}")
            await asyncio.sleep(0.1)


async def main():
    """Main conversation loop with terminal input"""
    
    print("\n" + "="*80)
    print("🤖 MULTI-AGENT SYSTEM - ORCHESTRATOR + REPORT AGENT")
    print("="*80)
    print("\nWelcome! Type your questions or requests below.")
    print("Commands: 'quit', 'exit', or 'stop' to end the conversation")
    # print("\n⚡ Using Google Gemini 2.0 Flash")
    print("\n⚡ Using Open AI GPT-4o")
    print("="*80 + "\n")
    
    # Create orchestrator agent
    orchestrator = await create_orchestrator()
    
    # Initial greeting - orchestrator will use ask_user tool
    print("🤖 Orchestrator: Initializing...\n")
    await orchestrator.invoke_async(
        "Use ask_user() to greet the user warmly. Introduce yourself as the Orchestrator Agent. Explain that you can route them to specialized agents. List the available services: CPI Reports (ACH Refund, Premium Billing, D&L Impairment). Mention that Payments, Claims, and Mortgage services are coming soon. Ask how you can help them today."
    )
    
    # Conversation loop
    while True:
        try:
            # Get user input
            user_input = input("👤 You: ").strip()
            
            if not user_input:
                continue
            
            # Put user input in queue for agent to process
            await user_input_queue.put(user_input)
            
            # Check for exit commands
            if user_input.lower() in ['quit', 'exit', 'stop', 'bye']:
                await orchestrator.invoke_async(
                    "The user wants to end the conversation. Use ask_user() to say a warm goodbye and thank them for using the service."
                )
                break
            
            # Process with orchestrator
            print(f"\n   [Orchestrator analyzing request...]\n")
            await orchestrator.invoke_async(
                f"User said: {user_input}\n\nAnalyze this request. If it's about CPI reports, call report_agent_tool(). Otherwise, use ask_user() to respond appropriately."
            )
            
        except KeyboardInterrupt:
            print("\n\n👋 Conversation interrupted. Goodbye!\n")
            break
        except Exception as e:
            print(f"\n❌ Error: {str(e)}")
            import traceback
            print(traceback.format_exc())
            print()
            continue


# ============================================================================
# ENTRY POINT
# ============================================================================

if __name__ == "__main__":
    # Check for API key
    api_key = os.environ.get("GOOGLE_API_KEY")
    if not api_key:
        print("❌ Error: GOOGLE_API_KEY environment variable not set")
        print("Please set it with: export GOOGLE_API_KEY='your-key-here'")
        print("\nOn Windows (PowerShell): $env:GOOGLE_API_KEY='your-key-here'")
        print("On Windows (CMD): set GOOGLE_API_KEY=your-key-here")
        exit(1)
    
    # Verify key is not empty
    if api_key.strip() == "":
        print("❌ Error: GOOGLE_API_KEY is empty")
        exit(1)
    
    print(f"✅ API Key loaded: {api_key[:20]}...{api_key[-4:]}")
    
    # Run the async main function
    asyncio.run(main())
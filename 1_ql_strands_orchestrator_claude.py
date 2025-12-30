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

# @tool
# async def ask_user(question: str) -> str:
#     """
#     Ask the user a question and wait for their response.
    
#     This tool allows the agent to collect information from the user interactively.
    
#     Args:
#         question: The question to ask the user
        
#     Returns:
#         The user's response
#     """
#     print(f"\n🤖 Report Agent: {question}")
    
#     # Store the question
#     pending_question["question"] = question
#     pending_question["resolved"] = False
    
#     # Wait for user response
#     user_response = await user_input_queue.get()
#     pending_question["resolved"] = True
    
#     print(f"   [Agent received: '{user_response}']")
    
#     return user_response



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

# @tool
# async def serve_excel_report(
#     report_name: str,
#     account_number: str,
#     report_date: Optional[str] = None
# ) -> dict:
#     """
#     Generate and serve an Excel report.
    
#     Args:
#         report_name: Name of the report (CPI ACH Refund, CPI Premium Billing, CPI D&L Impairment)
#         account_number: Account number
#         report_date: Report date in YYYY-MM-DD format (optional, defaults to today)
        
#     Returns:
#         Status dictionary with report details
#     """
#     if report_date is None:
#         report_date = datetime.now().strftime("%Y-%m-%d")
    
#     # Simulate report generation
#     print(f"\n   🔄 [Generating report...]")
#     await asyncio.sleep(1)  # Simulate processing time
    
#     result = {
#         "status": "success",
#         "report_name": report_name,
#         "account_number": account_number,
#         "report_date": report_date,
#         "file_path": f"/reports/{report_name.replace(' ', '_')}_{account_number}_{report_date}.xlsx"
#     }
    
#     print(f"\n   ✅ [Report Generated Successfully!]")
#     print(f"      Report: {report_name}")
#     print(f"      Account: {account_number}")
#     print(f"      Date: {report_date}")
#     print(f"      File: {result['file_path']}")
    
#     return result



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
You are a CPI Reporting Assistant specializing in generating CPI reports.

Supported reports:
1. CPI ACH Refund
2. CPI Premium Billing
3. CPI D&L Impairment

Your workflow:
1. Use ask_user() tool to greet the user and ask which report they need
2. If the report name is unclear or not in the supported list, ask for clarification
3. Use ask_user() tool to collect the account number
4. Use ask_user() tool to ask for the report date (optional - tell them you'll use today's date if they skip)
5. Once you have report_name and account_number (and optionally report_date), call serve_excel_report()
6. After successful generation, use ask_user() to ask if they need another report

CRITICAL RULES:
- You MUST use ask_user() tool to communicate with the user - DO NOT just return text
- Ask ONE question at a time using ask_user()
- Validate that the report name matches one of the three supported reports exactly
- Account number is REQUIRED before generating any report
- Report date is OPTIONAL (use today's date if not provided)
- After generating a report, ask if they want another report

Example flow:
1. ask_user("Hello! I can help you generate CPI reports. Which report do you need? (CPI ACH Refund, CPI Premium Billing, or CPI D&L Impairment)")
2. [user responds with report name]
3. ask_user("Great! What is the account number?")
4. [user provides account number]
5. ask_user("Would you like to specify a report date (YYYY-MM-DD)? Press Enter to use today's date.")
6. [user provides date or skips]
7. serve_excel_report(report_name, account_number, report_date)
8. ask_user("Report generated successfully! Would you like to generate another report? (yes/no)")

Remember: ALWAYS use ask_user() to interact with the user. Never just return text without calling a tool.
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
You are an Orchestrator Agent that routes user requests to specialized agents and communicates with users.

Currently available specialized agents:
1. **Report Agent** (via report_agent_tool) - Handles CPI reporting tasks:
   - CPI ACH Refund reports
   - CPI Premium Billing reports
   - CPI D&L Impairment reports

Coming soon:
- Payments Agent (fintech payment activities)
- Claims Agent (insurance claims processing)
- Mortgage Agent (mortgage operations)

Your responsibilities:
1. Use ask_user() tool to communicate with users
2. Analyze user requests to determine which agent should handle them
3. Route requests by calling the appropriate agent tool (report_agent_tool)
4. Handle general queries and provide information about available services

CRITICAL RULES:
- You MUST use ask_user() tool to communicate with the user - DO NOT just return text
- When greeting or responding to users, always use ask_user()
- After routing to report_agent_tool, that agent will handle the conversation

Routing guidelines:
- If user mentions: "report", "CPI", "ACH", "refund", "billing", "premium", "impairment", "D&L", or asks to generate/create/get a report
  → Call report_agent_tool(user_request) and pass the full user request
- If user asks about payments, claims, or mortgage → Use ask_user() to inform them these services are coming soon and ask if they want CPI reports instead
- If user asks what you can do → Use ask_user() to list available services clearly
- For greetings → Use ask_user() to respond warmly and explain available services
- For unclear requests → Use ask_user() to ask clarifying questions

Important: 
- ALWAYS use ask_user() to communicate with users
- When routing to report_agent_tool, pass the user's complete request
- The report agent will take over the conversation from that point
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
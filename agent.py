import os
from typing import TypedDict, Annotated, Sequence
import operator
from langchain_core.messages import BaseMessage, HumanMessage
from langgraph.prebuilt import ToolExecutor
from langchain_openai import ChatOpenAI
from langgraph.graph import StateGraph, END
from Agents.text_to_excel_agent.tools import text_to_excel, read_markdown_file

# Set up environment variables
os.environ["OPENAI_API_KEY"] = "your_openai_api_key"

# Define the state for the graph
class AgentState(TypedDict):
    messages: Annotated[Sequence[BaseMessage], operator.add]

# Set up the tools
tool_executor = ToolExecutor([text_to_excel, read_markdown_file])

# Set up the model
model = ChatOpenAI(temperature=0, streaming=True)

# Define the nodes for the graph
def should_continue(state):
    messages = state['messages']
    last_message = messages[-1]
    if "tool_calls" not in last_message.additional_kwargs:
        return "end"
    else:
        return "continue"

def call_model(state):
    messages = state['messages']
    response = model.invoke(messages)
    return {"messages": [response]}

def call_tool(state):
    messages = state['messages']
    last_message = messages[-1]
    tool_call = last_message.additional_kwargs["tool_calls"][0]
    action = {"tool": tool_call["function"]["name"], "tool_input": tool_call["function"]["arguments"]}
    response = tool_executor.invoke(action)
    return {"messages": [response]}

# Define the graph
workflow = StateGraph(AgentState)
workflow.add_node("agent", call_model)
workflow.add_node("action", call_tool)
workflow.set_entry_point("agent")
workflow.add_conditional_edges(
    "agent",
    should_continue,
    {
        "continue": "action",
        "end": END
    }
)
workflow.add_edge('action', 'agent')
app = workflow.compile()

# Run the agent
if __name__ == "__main__":
    print("Welcome to the Text to Excel Agent!")
    print("You can either provide text directly or the path to a markdown file.")
    user_input = input("Enter text or file path: ")

    if os.path.exists(user_input):
        inputs = {"messages": [HumanMessage(content=f"Read the content of the markdown file: {user_input}")]}
        for output in app.stream(inputs):
            for key, value in output.items():
                print(f"Output from node '{key}':")
                print("---")
                print(value)
            print("\n---\n")
        
        # Now that the content is read, we can ask the agent to convert it to excel
        file_content = "" # you would need to extract the content from the previous step
        inputs = {"messages": [HumanMessage(content=f"Convert the following text to an excel file:\n{file_content}")]}
    else:
        inputs = {"messages": [HumanMessage(content=f"Convert the following text to an excel file:\n{user_input}")]}

    for output in app.stream(inputs):
        for key, value in output.items():
            print(f"Output from node '{key}':")
            print("---")
            print(value)
        print("\n---\n")

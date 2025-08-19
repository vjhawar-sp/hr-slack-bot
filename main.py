from dotenv import load_dotenv
from slack_bolt import App
from slack_bolt.adapter.socket_mode import SocketModeHandler

from langgraph.prebuilt import create_react_agent
from office365.runtime.auth.user_credential import UserCredential
from office365.sharepoint.client_context import ClientContext
from langchain_community.document_loaders import SharePointLoader
from langchain.text_splitter import RecursiveCharacterTextSplitter
from langchain.vectorstores import FAISS
from langchain_openai import OpenAIEmbeddings
from langchain_openai import ChatOpenAI
from langchain.tools.retriever import create_retriever_tool
from langchain.prompts import ChatPromptTemplate

import os 
import tempfile

load_dotenv()

bot_token = os.environ.get("SLACK_BOT_TOKEN")
app_token = os.environ.get("SLACK_APP_TOKEN")
openai_api_key = os.environ.get("OPENAI_API_KEY")
sharepoint_site_url = os.environ.get("SHAREPOINT_SITE_URL")
sharepoint_username = os.environ.get("SHAREPOINT_USERNAME")
sharepoint_password = os.environ.get("SHAREPOINT_PASSWORD")

if not bot_token or not app_token:
    raise ValueError("Missing required environment variables: SLACK_BOT_TOKEN or SLACK_APP_TOKEN")

if not sharepoint_site_url or not sharepoint_username or not sharepoint_password:
    raise ValueError("Missing required environment variables for SharePoint connection")

# Initialize SharePoint context
def get_sharepoint_context():
    credentials = UserCredential(sharepoint_username, sharepoint_password)
    ctx = ClientContext(sharepoint_site_url).with_credentials(credentials)
    return ctx

# Function to load documents from SharePoint and create a vector store
def create_knowledge_base(folder_relative_url="/Shared Documents/HR Documents"):
    try:
        print(f"Loading documents from SharePoint folder: {folder_relative_url}")
        
        # Set up the SharePoint loader
        loader = SharePointLoader(
            document_library_name=folder_relative_url,
            site_url=sharepoint_site_url,
            username=sharepoint_username,
            password=sharepoint_password,
            local_temp_path=tempfile.gettempdir()
        )
        
        # Load documents from SharePoint
        documents = loader.load()
        print(f"Loaded {len(documents)} documents from SharePoint")
        
        # Split documents into chunks
        text_splitter = RecursiveCharacterTextSplitter(
            chunk_size=1000, 
            chunk_overlap=100
        )
        splits = text_splitter.split_documents(documents)
        
        # Create vector store using OpenAI embeddings
        print("Creating vector store with document chunks...")
        embeddings = OpenAIEmbeddings(
            api_key=openai_api_key,
            model="text-embedding-ada-002"
        )
        vector_store = FAISS.from_documents(splits, embeddings)
        
        # Create retriever
        retriever = vector_store.as_retriever(
            search_type="similarity",
            search_kwargs={"k": 5}
        )
        
        return retriever
    
    except Exception as e:
        print(f"Error creating knowledge base: {str(e)}")
        return None

# Create retriever tool for the LLM to use
print("Setting up SharePoint knowledge base...")
try:
    retriever = create_knowledge_base()
    retriever_tool = create_retriever_tool(
        retriever,
        name="hr_documents_search",
        description="Searches for information in HR documents stored in SharePoint. Use this tool for any HR policy questions or company procedure inquiries."
    )
    print("Knowledge base created successfully")
    
    tools = [retriever_tool]
except Exception as e:
    print(f"Failed to create knowledge base: {str(e)}")
    tools = []

app = App(token=bot_token)

@app.event("app_mention")
def handle_hello(body, say, client):
    print("Handle mention request")
    event = body["event"]
    message = event["text"]
    thread_ts = event.get("thread_ts", event["ts"])
    
    # Send immediate acknowledgment
    say(text="I'm looking into that for you...", thread_ts=thread_ts)
    
    try:
        # Create LLM using OpenAI
        llm = ChatOpenAI(
            api_key=openai_api_key,
            model="gpt-3.5-turbo", # You can use gpt-4 for better results
            temperature=0.2,
        )
        
        # Create agent with tools
        agent = create_react_agent(
            llm=llm,
            tools=tools,
        )
        
        # Create a system prompt that tells the agent to use the knowledge base
        system_prompt = """You are a helpful HR assistant for the company. 
        You have access to the company's HR documents through the hr_documents_search tool.
        Use this tool to find specific information about HR policies, benefits, and procedures.
        Always respond in a professional, helpful manner. If you don't know the answer, say so honestly.
        """
        
        # Invoke the agent
        response = agent.invoke({
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": message}
            ]
        })
        
        text = response["messages"][-1].content
        say(text=text, thread_ts=thread_ts)
    
    except Exception as e:
        say(text=f"I encountered an error: {str(e)}", thread_ts=thread_ts)

if __name__ == "__main__":
    handler = SocketModeHandler(app, app_token)
    handler.start()
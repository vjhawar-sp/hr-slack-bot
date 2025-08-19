# HR Slack Bot with SharePoint Knowledge Base

This bot connects to a SharePoint knowledge base to answer HR-related questions in Slack.

## Features

- Responds to mentions in Slack
- Uses SharePoint documents as a knowledge base
- Uses OpenAI for LLM processing and embeddings
- Answers HR policy and procedure questions based on company documents

## Setup

### Prerequisites

1. **OpenAI API key**: You'll need a valid OpenAI API key
2. **SharePoint access**: You'll need read access to your SharePoint site

### Environment Variables

Create a `.env` file with the following variables:

```
SLACK_BOT_TOKEN=your_slack_bot_token
SLACK_APP_TOKEN=your_slack_app_token
OPENAI_API_KEY=your_openai_api_key
SHAREPOINT_SITE_URL=your_sharepoint_site_url
SHAREPOINT_USERNAME=your_sharepoint_username
SHAREPOINT_PASSWORD=your_sharepoint_password
```

### Installation

Install the required dependencies:

```
pip install -e .
```

## Running the Bot

Run the bot:

```
python main.py
```

## Usage

In Slack, mention the bot with your HR question:

```
@hr-bot What is the company's work from home policy?
```

The bot will search the SharePoint knowledge base and respond with relevant information.

## Customization

- Update the SharePoint folder path in `create_knowledge_base()` to point to your HR documents
- Modify the system prompt in the agent configuration to change the bot's personality
- Adjust the embedding and LLM models in Ollama settings as needed

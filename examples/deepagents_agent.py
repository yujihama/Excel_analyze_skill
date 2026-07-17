"""Expose the Excel analyzer as tools to a Deep Agent.

Install optional dependencies first:
    pip install -e '.[langchain]'
    pip install deepagents

Set EXCEL_WIKI_MODEL to a model identifier supported by the configured
Deep Agents/LangChain provider.
"""

import os

from deepagents import create_deep_agent

from excel_application_wiki.langchain_tools import create_langchain_tools

model = os.environ["EXCEL_WIKI_MODEL"]

agent = create_deep_agent(
    model=model,
    tools=create_langchain_tools(),
    system_prompt=(
        "Analyze Excel workbooks as static applications. Use inspector tools for facts, "
        "distinguish cached values from executed results, and never execute embedded content."
    ),
)

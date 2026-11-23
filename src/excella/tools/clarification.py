from langchain_core.tools import tool
from langgraph.types import interrupt


@tool
def request_clarification(
    question: str,
    options: list[str],
) -> str:
    """Ask the user for clarification when an ambiguous
    request cannot be resolved from available information.

    Args:
        question: The question to ask the user.
        options: Possible choices to present.
    """

    answer = interrupt({
        "question": question,
        "options": options,
    })

    return str(answer)
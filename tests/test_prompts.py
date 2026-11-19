from excella.excel.environment import get_excel_environment
from excella.prompts import build_system_prompt


environment = get_excel_environment()

prompt = build_system_prompt(environment)

print(prompt)

import os
from openpyxl import Workbook, load_workbook
from ollama import Client

client = Client(host="http://127.0.0.1:11434")
MODEL = "llama3.2"
FILE_NAME = os.path.join(os.path.dirname(os.path.abspath(__file__)), "patients.xlsx")


def get_workbook():
    """Open the Excel file, or create it if it does not exist."""
    if os.path.exists(FILE_NAME):
        return load_workbook(FILE_NAME)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Patients"
    sheet.append(["Name", "Age", "Disease"])
    workbook.save(FILE_NAME)
    return workbook


def add_patient(name: str, age: int, disease: str) -> str:
    """Add a new patient to the Excel record.

    Args:
        name: Patient's name, for example Saman
        age: Patient's age, for example 12
        disease: Patient's disease, for example fever
    """
    age = int(age)
    try:
        workbook = get_workbook()
        workbook.active.append([name, age, disease])
        workbook.save(FILE_NAME)
    except PermissionError:
        return "Could not save. Please close the Excel file and try again."
    return f"Patient added: {name}, age: {age}, disease: {disease}"


def show_patients() -> str:
    """Show all patients with their details."""
    sheet = get_workbook().active
    rows = list(sheet.iter_rows(min_row=2, values_only=True))
    if not rows:
        return "No patients yet."
    lines = []
    for number, row in enumerate(rows, start=1):
        lines.append(f"{number}. {row[0]}, age: {row[1]}, disease: {row[2]}")
    return "\n".join(lines)


def open_excel() -> str:
    """Open the patients Excel file on the computer."""
    if not os.path.exists(FILE_NAME):
        return "No Excel file yet. Please add a patient first."
    os.startfile(FILE_NAME)
    return "Excel file opened."


available_tools = {
    "add_patient": add_patient,
    "show_patients": show_patients,
    "open_excel": open_excel,
}
tool_list = list(available_tools.values())

messages = [
    {
        "role": "system",
        "content": (
            "You are an assistant for clinic staff. The user is a staff member, "
            "not the patient. To add a patient you need name, age and disease. "
            "If anything is missing, ask for it. Never invent details."
        ),
    }
]

while True:
    question = input("User: ").strip()
    if question.lower() == "exit":
        break
    if not question.strip():
        continue

    messages.append({"role": "user", "content": question})
    response = client.chat(
        model=MODEL, messages=messages, tools=tool_list, options={"temperature": 0}
    )

    if not response.message.tool_calls and response.message.content.strip().startswith("{"):
        messages.pop()
        print("AI: Sorry, that did not work. Nothing was saved. Please try again.")
        continue

    messages.append(response.message)
    

    if not response.message.tool_calls:
        print("AI:", response.message.content)
        continue

    for call in response.message.tool_calls:
        name = call.function.name
        try:
            result = available_tools[name](**call.function.arguments)
        except Exception as error:
            result = f"Tool error: {error}"
        print("AI:", result)
        messages.append({"role": "tool", "tool_name": name, "content": str(result)})

print("Patient records are saved in:", FILE_NAME)
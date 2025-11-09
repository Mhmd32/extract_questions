import requests

with open("math_file.pdf", "rb") as f:
    files = {"file": f}
    response = requests.post("http://localhost:8000/extract", files=files)
    
with open("output_questions.xlsx", "wb") as f:
    f.write(response.content)

print("Excel file created successfully!")
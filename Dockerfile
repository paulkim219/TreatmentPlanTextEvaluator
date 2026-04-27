FROM python:3.12-slim

WORKDIR /app

COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r /app/requirements.txt

COPY export_constraints_to_excel.py /app/export_constraints_to_excel.py
COPY create_constraints_overview_docx.py /app/create_constraints_overview_docx.py
COPY watch_treatment_plan_pipeline.py /app/watch_treatment_plan_pipeline.py

CMD ["python", "/app/watch_treatment_plan_pipeline.py"]

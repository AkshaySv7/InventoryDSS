FROM python:3.10-slim

WORKDIR /app

COPY . /app

RUN pip install flask pandas openpyxl

EXPOSE 5000

CMD ["python", "app.py"]

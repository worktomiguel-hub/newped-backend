FROM python:3.11-slim

# cria pasta app
WORKDIR /app

# copia requirements e instala
COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r /app/requirements.txt

# copia código
COPY . /app

# porta que o uvicorn irá ouvir
EXPOSE 8000

# comando para rodar o app
CMD ["uvicorn", "main:app", "--host", "0.0.0.0", "--port", "8000"]

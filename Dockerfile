FROM python:3.12-slim
WORKDIR /app
COPY pyproject.toml README.md config.yaml app.py ./
COPY src ./src
COPY examples ./examples
RUN pip install --no-cache-dir ".[web]"
EXPOSE 8501
CMD ["streamlit", "run", "app.py", "--server.address=0.0.0.0", "--server.port=8501"]

FROM python:3.11-slim

# Create non-root user
RUN groupadd -r appuser && useradd -r -g appuser appuser

WORKDIR /app

# Copy requirements and install dependencies as root
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Create necessary directories and set permissions
RUN mkdir -p /app/logs && \
    chown -R appuser:appuser /app && \
    chmod 755 /app

# Copy application
COPY app.py .
RUN chown appuser:appuser app.py

# Switch to non-root user
USER appuser

# Expose port 8877
EXPOSE 8877

# Run the application
CMD ["python", "app.py"]
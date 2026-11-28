FROM python:3.12-slim

ENV PYTHONUTF8=1 PYTHONUNBUFFERED=1
WORKDIR /app

# 站点是自包含的静态页面：index.html + serve.py 即可运行
COPY serve.py index.html ./

EXPOSE 8787
HEALTHCHECK --interval=30s --timeout=5s --retries=3 \
  CMD python -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8787', timeout=3)"

CMD ["python", "serve.py", "8787"]

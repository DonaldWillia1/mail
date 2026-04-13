# 使用 Python 3.11 作为基础镜像
FROM python:3.11-slim

# 设置工作目录
WORKDIR /app

# 设置环境变量
ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    PIP_NO_CACHE_DIR=1

# 复制依赖文件
COPY requirements.txt .

# 安装依赖
RUN pip install --upgrade pip && \
    pip install -r requirements.txt && \
    pip install gunicorn

# 复制应用代码
COPY . .

# 创建数据目录
RUN mkdir -p /app/data

# 暴露端口（Render 会向容器注入 PORT，默认通常为 10000）
EXPOSE 10000

# 健康检查
HEALTHCHECK --interval=30s --timeout=5s --start-period=20s CMD /bin/sh -c "python -c \"import os, urllib.request as u; port = os.getenv('PORT', '10000'); u.urlopen(f'http://localhost:{port}/healthz', timeout=4).read()\""

# 启动应用（使用 Gunicorn，单 worker 避免 session 共享问题）
# 注意：禁用 --preload，避免在 master 进程中启动后台调度线程
CMD ["/bin/sh", "-c", "gunicorn -w 1 -b 0.0.0.0:${PORT:-10000} --timeout 120 --access-logfile - web_outlook_app:app"]

FROM docker.1ms.run/python:3.11-slim

# 设置工作目录
WORKDIR /app

# 复制依赖清单（利用缓存）
COPY requirements.txt .

# 使用清华镜像源
RUN pip install --no-cache-dir -i https://pypi.tuna.tsinghua.edu.cn/simple -r requirements.txt

# 复制项目代码（本地开发用 volumes 挂载，这行可保留也可注释）
COPY . .

# 启动命令（会被 docker-compose 覆盖）
CMD ["uvicorn", "app:app", "--host", "0.0.0.0", "--port", "8000"]

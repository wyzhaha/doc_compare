# 1. 基础镜像：使用网易镜像（国内可访问）
FROM cimg/python:3.9.25

USER root

# 2. 设置工作目录（容器内的项目路径）
WORKDIR /app

# 3. 安装系统依赖（文档对比必备：LibreOffice + 中文字体 + 工具）
RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice \
    fonts-wqy-zenhei \
    && rm -rf /var/lib/apt/lists/*

# 4. 复制本地文件到容器（环境文件+项目代码）
COPY environment.yml .
COPY requirements.txt .
COPY . .

# 5. 安装Python依赖（使用requirements.txt和国内镜像源）
RUN pip install --no-cache-dir -i https://pypi.tuna.tsinghua.edu.cn/simple -r requirements.txt

# 6. 暴露端口（如果你的项目是Web服务，比如Flask/FastAPI，修改为你的端口）
EXPOSE 5000

# 7. 容器启动命令（根据你的项目类型修改！）
# 情况1：如果是Web服务（如Flask）
CMD ["python", "app_new.py"]
# 情况2：如果是本地脚本（直接运行）
# CMD ["python", "your_script.py"]

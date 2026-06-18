FROM python:3.12-slim

RUN sed -i 's|http://deb.debian.org/debian|https://mirrors.ustc.edu.cn/debian|g' /etc/apt/sources.list.d/debian.sources

RUN apt-get update \
  && apt-get install -y --no-install-recommends bash libreoffice-calc \
  && rm -rf /var/lib/apt/lists/*

RUN pip install --no-cache-dir -i https://pypi.tuna.tsinghua.edu.cn/simple openpyxl==3.1.5

WORKDIR /app
COPY input.xlsx /app/input.xlsx

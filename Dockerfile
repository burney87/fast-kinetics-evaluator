FROM mcr.microsoft.com/devcontainers/python:3.11

RUN apt-get update && apt-get install -y --no-install-recommends \
    python3-tk \
    fonts-liberation \
    xvfb \
    x11vnc \
    fluxbox \
    novnc \
    websockify \
    && rm -rf /var/lib/apt/lists/*

COPY requirements.txt /tmp/requirements.txt
RUN pip install --no-cache-dir -r /tmp/requirements.txt && rm /tmp/requirements.txt

RUN printf '#!/bin/bash\n\
export DISPLAY=:1\n\
Xvfb :1 -screen 0 1366x768x24 >/tmp/xvfb.log 2>&1 &\n\
sleep 1\n\
fluxbox >/tmp/fluxbox.log 2>&1 &\n\
x11vnc -display :1 -forever -shared -nopw -rfbport 5901 >/tmp/x11vnc.log 2>&1 &\n\
websockify --web=/usr/share/novnc/ 6080 localhost:5901 >/tmp/novnc.log 2>&1 &\n\
sleep 1\n\
python Fast_Kinetics_Evaluator_1.0.0.py >/tmp/fke.log 2>&1 &\n' > /usr/local/bin/start-desktop.sh \
    && chmod +x /usr/local/bin/start-desktop.sh

# -*- coding: utf-8 -*-
import os
import sys
import subprocess
import time
import threading

def stream_logs(pipe, prefix):
    try:
        for line in iter(pipe.readline, ''):
            if line:
                print(f"[{prefix}] {line.strip()}", flush=True)
    except Exception:
        pass

print("=== STARTING POULTRYHEALTH INTELLIGENCE SYSTEM ===", flush=True)

# 1. Start FastAPI Backend
backend_dir = os.path.abspath(r"Poultry_Project\Poultry UI And Backend\Poultry_API")
print(f"Starting Backend in: {backend_dir}", flush=True)
backend_proc = subprocess.Popen(
    [sys.executable, "-u", "app.py"],
    cwd=backend_dir,
    stdout=subprocess.PIPE,
    stderr=subprocess.STDOUT,
    text=True,
    bufsize=1
)
threading.Thread(target=stream_logs, args=(backend_proc.stdout, "BACKEND"), daemon=True).start()

# 2. Start Vite Web Frontend
frontend_dir = os.path.abspath(r"Poultry_Project\Poultry UI And Backend\apps\web")
print(f"Starting Frontend in: {frontend_dir}", flush=True)
frontend_proc = subprocess.Popen(
    ["npm.cmd", "run", "dev"],
    cwd=frontend_dir,
    stdout=subprocess.PIPE,
    stderr=subprocess.STDOUT,
    text=True,
    bufsize=1
)
threading.Thread(target=stream_logs, args=(frontend_proc.stdout, "FRONTEND"), daemon=True).start()

# Wait 5 seconds before starting tunnel to ensure port 3000 is open
time.sleep(5)

# 3. Start Localtunnel for Public Access
print("Starting Localtunnel for Public Access...", flush=True)
tunnel_proc = subprocess.Popen(
    ["npx.cmd", "--yes", "localtunnel", "--port", "3000"],
    stdout=subprocess.PIPE,
    stderr=subprocess.STDOUT,
    text=True,
    bufsize=1
)
threading.Thread(target=stream_logs, args=(tunnel_proc.stdout, "TUNNEL"), daemon=True).start()

print("All components initialized. Serving continuously...", flush=True)

try:
    while True:
        time.sleep(2)
        # Check if any process terminated
        if backend_proc.poll() is not None:
            print(f"[ERROR] Backend exited with code {backend_proc.poll()}", flush=True)
            break
        if frontend_proc.poll() is not None:
            print(f"[ERROR] Frontend exited with code {frontend_proc.poll()}", flush=True)
            break
except KeyboardInterrupt:
    print("Shutting down...", flush=True)
    backend_proc.terminate()
    frontend_proc.terminate()
    tunnel_proc.terminate()

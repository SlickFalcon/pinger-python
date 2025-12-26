# pinger

import tkinter as tk
import threading
from concurrent.futures import ThreadPoolExecutor
from tkinter import Toplevel, Label
from tkinter import font
from tkinter import messagebox, filedialog
from tkinter import ttk
import paramiko
import socket
import subprocess
import json
import os
import posixpath
import sys
import re
import shlex
import ctypes
import configparser
import win32com.client
from tabulate import tabulate
import time
from datetime import datetime, timedelta
import smtplib
from email.message import EmailMessage
from cryptography.fernet import Fernet

monitor_thread = None
stop_monitor_event = threading.Event()
thread_limiter = threading.Semaphore(10)
is_refreshing = False
pinger_ver = "1.0"
last_coll_log = {}
if getattr(sys, 'frozen', False):
    # Running as compiled EXE
    work_dir = os.path.dirname(sys.executable)
    exe_name = os.path.basename(sys.executable)
else:
    # Running as script
    work_dir = os.path.dirname(os.path.abspath(__file__))
    exe_name = os.path.basename(os.path.abspath(__file__))
work_dir_as = os.path.join(work_dir, "autostartconfig")
bat_path = os.path.join(work_dir_as, "autostart_pinger.bat")
autoini_path = os.path.join(work_dir_as, "autostart_pinger.ini")
as_exe_path = os.path.join(work_dir_as, "autostart_pinger.exe")
startup_folder = os.path.join(
    os.environ["APPDATA"], r"Microsoft\Windows\Start Menu\Programs\Startup"
)
shortcut_path = os.path.join(startup_folder, f"{exe_name}.lnk")

def show_progress(title):
    progress_win = Toplevel(app)
    progress_win.title(title)
    progress_win.resizable(False, False)
    Label(progress_win, text=title).pack(pady=20, padx=20)
    progress_win.update_idletasks()  # Ensure geometry info is accurate

    # Calculate position to center the popup on the parent (app)
    parent_x = app.winfo_x()
    parent_y = app.winfo_y()
    parent_width = app.winfo_width()
    parent_height = app.winfo_height()

    popup_width = progress_win.winfo_width()
    popup_height = progress_win.winfo_height()

    x = parent_x + (parent_width - popup_width) // 2
    y = parent_y + (parent_height - popup_height) // 2

    progress_win.geometry(f"+{x}+{y}")
    progress_win.grab_set()
    return progress_win

def check_size_health():
    global servers
    timestamp = datetime.now().strftime("%Y-%m-%d %I:%M:%S %p")
    results = []
    usage_results = []
    error_servers = []
    alerts = []
    size_commands = {
        "Linux": "df -h -t ext -t ext2 -t ext3 -t ext4 -t xfs --output=target,pcent | tail -n +2",
        "Windows": "powershell -Command \"Get-WmiObject Win32_LogicalDisk -Filter 'DriveType=3' | "
                   "Select-Object DeviceID,@{Name='Use%';Expression={[math]::Round((($_.Size - $_.FreeSpace)/$_.Size*100),0)}} | "
                   "ConvertTo-Csv -NoTypeInformation -Delimiter '|' | Select-Object -Skip 1\""
    }
    usage_commands = {
        "Linux": {
            "CPU": "top -bn1 | grep 'Cpu(s)' | awk '{print 100 - $8}'",
            "RAM": "free | awk '/Mem:/ {printf(\"%.0f\", $3/$2 * 100)}'"
        },
        "Windows": {
            "CPU": 'powershell -Command "Get-CimInstance Win32_Processor | Measure-Object -Property LoadPercentage -Average | Select -ExpandProperty Average"',
            "RAM": 'powershell -Command "Get-CimInstance Win32_OperatingSystem | ForEach-Object { [math]::Round((($_.TotalVisibleMemorySize - $_.FreePhysicalMemory) / $_.TotalVisibleMemorySize * 100),0) }"'
        }
    }
    for server in servers:
        first_valid_service = None
        for service in server.get("services", []):
            username = service.get("username")
            password = service.get("password")
            if username and password:   # check if both are filled
                first_valid_service = service
                break   # stop at the first valid service
                
        if first_valid_service:
            # you can now use this service for connecting
            ip = server.get("ip")
            service_name = first_valid_service.get("name")
            username = first_valid_service.get("username")
            password = first_valid_service.get("password")
            os_type = first_valid_service.get("ostyp")
            cmd = size_commands[os_type]
            
            try:
                ssh = paramiko.SSHClient()
                ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
                ssh.connect(ip,username=username,password=password,timeout=5)
                #print(cmd)
                stdin, stdout, stderr = ssh.exec_command(cmd)
                output = stdout.read().decode().strip()
                error = stderr.read().decode().strip()
                if error.strip():
                    error_servers.append({"ip": ip, "error": f"{error.strip()}"})
                    continue
                
                # Go forward with collecting DISK usage                
                if os_type == "Linux":
                    for line in output.splitlines():
                        fs, use = line.split()
                        results.append([ip, "Linux", fs, use])
                        
                        #DISK ALERTS
                        use = use.strip().replace('"', "").replace("%", "")
                        use_value = float(use)
                        #print(use_value)
                        if use_value > 84:
                            alert_body = f"The DISK {fs} on Linux Server {ip} is currently on {use}% use."
                            alerts.append(alert_body)
                            if email_notify_running:
                                send_email_background(f"{ip} - DISK - {fs} - {use}%", alert_body)
                                
                elif os_type == "Windows":
                    for line in output.splitlines():
                        # CSV: "Drive|Use%"
                        drive, use = line.split("|")
                        fs = drive.strip().replace('"', '')
                        results.append([ip, "Windows", fs, use.strip().replace('"', '')+"%"])
                        
                        #DISK ALERTS
                        use = use.strip().replace('"', "").replace("%", "")
                        use_value = float(use)
                        #print(use_value)
                        if use_value > 84:
                            alert_body = f"The DISK {fs} on Windows Server {ip} is currently on {use}% use."
                            alerts.append(alert_body)
                            if email_notify_running:
                                send_email_background(f"{ip} - DISK - {fs} - {use}%", alert_body)
                                
                else:
                    continue #unknown os
                
                # Go forward with collecting CPU and RAM usage
                cpu_cmd = usage_commands[os_type]["CPU"]
                ram_cmd = usage_commands[os_type]["RAM"]

                stdin, stdout, stderr = ssh.exec_command(cpu_cmd)
                cpu = stdout.read().decode().strip()
                stderr.read()  # clear error

                stdin, stdout, stderr = ssh.exec_command(ram_cmd)
                ram = stdout.read().decode().strip()
                stderr.read()  # clear error

                # Clean numbers
                cpu = cpu.split()[0] if cpu and cpu.split() else "N/A"
                ram = ram.split()[0] if ram and ram.split() else "N/A"

                usage_results.append({
                    "ip": ip,
                    "os": os_type,
                    "cpu": cpu+"%",
                    "ram": ram+"%"
                })
                #CPU / RAM ALERTS
                cpu_value = float(cpu.strip().replace('"', "").replace("%", ""))
                if cpu_value > 89 and not cpu_value == 100:
                    alert_body = f"The CPU Usage on Server {ip} is currently on {cpu}%."
                    alerts.append(alert_body)
                    if email_notify_running:
                        send_email_background(f"{ip} - CPU - {cpu}%", alert_body)
                ram_value = float(ram.strip().replace('"', "").replace("%", ""))
                if ram_value > 89:
                    alert_body = f"The RAM Usage on Server {ip} is currently on {ram}%."
                    alerts.append(alert_body)
                    if email_notify_running:
                        send_email_background(f"{ip} - RAM - {ram}%", alert_body)
                
            except Exception as e:
                error_servers.append({"ip": ip, "error": str(e).strip()})
                #print("here")
                continue
            finally:
                try:
                    ssh.close()
                except:
                    pass
                
        else: # Collect servers without any credentials
            error_servers.append({"ip": server.get("ip"),"error": "No SSH Credentials Available."})
            
    # Print as table
    #print(tabulate(results, headers=["Server", "OS", "Drive", "Use%"]))
    
    return timestamp, alerts, results, usage_results, error_servers

def health_check_window():
    timestamp, alerts, results, usage_results, error_servers = check_size_health()
    h_window = tk.Toplevel(app)
    h_window.title("Servers Health")
    
    # Make it modal
    h_window.transient(app)
    h_window.grab_set()
    h_window.focus_force()
    
    # Center on main window
    h_window.update_idletasks()
    x = app.winfo_rootx() + app.winfo_width() // 2 - 200
    y = app.winfo_rooty() + app.winfo_height() // 2 - 300
    h_window.geometry(f"550x550+{x}+{y}")
    
    content_frame = tk.Frame(h_window, bg="#f0f0f0")  # Set background to gray
    content_frame.pack(fill="both", expand=True)

    # Scrollbar
    scrollbar = tk.Scrollbar(content_frame)
    scrollbar.grid(row=0, column=1, sticky="ns")

    # Text widget styled to blend into background
    log_text = tk.Text(
        content_frame,
        wrap="none",
        yscrollcommand=scrollbar.set,
        bg=content_frame.cget("bg"),  # Match parent background
        relief="flat",                # No 3D border
        bd=0,                         # No border
        highlightthickness=0,         # Remove border highlight
        font=("Consolas", 10),        # Optional: monospaced font
        fg="black"                    # Optional: text color
    )
    log_text.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
    content_frame.grid_rowconfigure(0, weight=1)
    content_frame.grid_columnconfigure(0, weight=1)

    scrollbar.config(command=log_text.yview)
    #print(error_servers)
    
    log_text.delete("1.0", "end")  # clear old content
    # configure a bold tag once
    log_text.tag_configure("bold", font=("Consolas", 10, "bold"))
    log_text.insert("1.0", f"[{timestamp}]\n\n")
    if alerts:
        log_text.insert("end", "ALERTS:\n", "bold")
        log_text.insert("end", "----------------\n", "bold")
        for alert in alerts:
            log_text.insert("end", alert + "\n", "alert")
        log_text.insert("end", "\n\n")
    # First add results
    if results:
        log_text.insert("end", "ALL DISK USAGE:\n", "bold")
        log_text.insert(
            "end",
            tabulate(results, headers=["Server", "OS", "Drive", "Use%"])
            + "\n\n"
        )
    # Next Add CPU RAM
    if usage_results:
        log_text.insert("end", "\nALL CPU / RAM USAGE:\n", "bold")
        log_text.insert("end", tabulate(
            [(u["ip"], u["os"], u["cpu"], u["ram"]) for u in usage_results],
            headers=["Server", "OS", "CPU%", "RAM%"]
        ) + "\n\n")
    # Then add error servers
    if error_servers:
        log_text.insert("end", "\nNO DATA:\n", "bold")
        log_text.insert(
            "end",
            tabulate(
                [(e["ip"], e["error"]) for e in error_servers],
                headers=["Server", "Error"]
            )
            + "\n"
        )

def detect_os_type(ip, username, password):
    try:
        ssh = paramiko.SSHClient()
        ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        ssh.connect(ip, username=username, password=password,timeout=10)

        # Try Windows detection
        stdin, stdout, stderr = ssh.exec_command('powershell -Command "Write-Output Windows"')
        output = stdout.read().decode().strip()
        if "Windows" in output:
            ssh.close()
            return "Windows"

        # Fallback: check for Linux
        stdin, stdout, stderr = ssh.exec_command('uname')
        output = stdout.read().decode().strip()
        ssh.close()
        if output.lower() in ["linux", "ubuntu", "debian", "rhel"]:
            return "Linux"
    except Exception as e:
        #print(f"OS detection failed: {e}")
        return (f"OS detection failed: {e}")
    
def run_action_with_progress(title, action_fn):
    progress_win = show_progress(title)

    def task():
        try:
            action_fn()
        finally:
            progress_win.destroy()

    threading.Thread(target=task).start()

# Hardcoded key (generate once, use forever)
KEY = b'nfBGTVN38LHvThJ-L_vhPaZTcNmRPGk5xfSCX9QlLfA='  # keep this consistent

fernet = Fernet(KEY)

# Global variable to store last refresh time
last_refresh_time = ""
last_activity = ""
auto_refresh_thread = None
auto_refresh_running = False
auto_recover_running = False
email_notify_running = False
log_notify_running = False
coll_error_lines = []
IGNORE_FILE = "ignore.txt"
BACK_TASK_NAME = "PingerBackgroundStart"

def load_ignore_patterns(file_path=IGNORE_FILE):
    try:
        with open(file_path, "r") as f:
            return [line.strip().lower() for line in f if line.strip()]
    except FileNotFoundError:
        return []

ignore_patterns = load_ignore_patterns()

def restart_app():
    """Exit the current application and reopen it."""
    python = sys.executable
    os.execl(python, python, *sys.argv)

def update_last_refresh_time():
    global last_refresh_time, auto_refresh_running

    last_refresh_time = datetime.now()
    last_str = last_refresh_time.strftime("%I:%M %p")
    if auto_refresh_running:
        next_refresh_time = last_refresh_time + timedelta(minutes=int(refresh_interval_var.get()))
        next_str = next_refresh_time.strftime("%I:%M %p")
        lbl_last_refresh.config(text=f"Last refreshed on {last_str}, Next refresh: {next_str}")
    else:
        lbl_last_refresh.config(text=f"Last refreshed on {last_str}")
    
def update_last_activity(activity_txt):
    global last_activity
    last_activity_time = datetime.now().strftime("%I:%M %p")
    lbl_last_activity.config(text=f"{last_activity_time}: {activity_txt}")

# JSON file path
json_file = "servers.enc"
enc_file = "activity.enc"

# Check if port is alive
def check_port(ip, port, timeout=4):
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.settimeout(timeout)
            s.connect((ip, int(port)))
            return "open"
    except socket.timeout:
        return "timeout"
    except ConnectionRefusedError:
        return "refused"
    except socket.gaierror:
        return "invalid_host"
    except OSError as e:
        if "Network is unreachable" in str(e):
            return "unreachable"
        return f"os_error: {e}"
    except Exception as e:
        return f"error: {e}"

# Load and decrypt servers from encrypted file
def load_servers():
    if os.path.exists(json_file):
        with open(json_file, "rb") as file:
            try:
                encrypted_data = file.read()
                decrypted_data = fernet.decrypt(encrypted_data)
                # print(json.loads(decrypted_data.decode()))
                return json.loads(decrypted_data.decode())
            except Exception as e:
                print("Failed to load servers:", e)
                return []
    return []

def load_activity():
    if os.path.exists(enc_file):
        with open(enc_file, "rb") as file:
            try:
                encrypted_data = file.read()
                decrypted_data = fernet.decrypt(encrypted_data)
                return json.loads(decrypted_data.decode())
            except Exception as e:
                print("Failed to load activity:", e)
                return []
    return []

# Save encrypted servers to file
def save_servers(servers):
    # Convert Python dict to JSON string
    json_data = json.dumps(servers, indent=4)
    
    # Encrypt the JSON string
    encrypted_data = fernet.encrypt(json_data.encode())

    # Save encrypted data to file
    with open(json_file, "wb") as file:
        file.write(encrypted_data)

# Add activity log for pinger
def log_activity(activity_msg):
    
    # Decrypt existing log if exists
    if os.path.exists(enc_file):
        with open(enc_file, "rb") as f:
            try:
                existing_data = fernet.decrypt(f.read()).decode()
            except Exception as e:
                existing_data = "[!] Failed to decrypt log\n"
    else:
        existing_data = ""
    
    # New log message with timestamp
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    new_entry = f"[{timestamp}] {activity_msg}\n"

    # Prepend the new entry
    full_log = new_entry + existing_data

    # Encrypt and write back
    with open(enc_file, "wb") as f:
        f.write(fernet.encrypt(full_log.encode()))

def kill_port(server, service):
    is_port = False
    port_or_service = service['port']
    ptype = service['ptyp']
    if ptype == 'M' or ptype == 'P':
        is_port = True
        ports = [int(p.strip()) for p in port_or_service.split(',')]
        
    if service['username'] and service['password'] and is_port:
        try:
            ssh = paramiko.SSHClient()
            ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
            ssh.connect(
                hostname=server['ip'],
                username=service['username'],
                password=service['password']
            )

            sudocmd = False
            os_type = service.get('ostyp', '').lower()
            
            for port in ports:
                if os_type == 'windows':
                    command = f'for /f "tokens=5" %a in (\'netstat -ano ^| findstr :{port}\') do taskkill /PID %a /F >nul 2>&1'
                    stdin, stdout, stderr = ssh.exec_command(command)
                else: 
                    command = (
                        "[ -f /etc/profile ] && source /etc/profile; "
                        "[ -f ~/.bash_profile ] && source ~/.bash_profile; "
                        "[ -f ~/.bashrc ] && source ~/.bashrc; "
                        f"kill -9 $(lsof -t -i:{port})"
                    )
                    stdin, stdout, stderr = ssh.exec_command(command)
                
                exit_status = stdout.channel.recv_exit_status()
                output = stdout.read().decode().strip()
                error = stderr.read().decode().strip()
                
            ssh.close()
            
            # Handle sudo message noise
            # if sudocmd and error.startswith("[sudo] password for") and exit_status == 0:
                # error = ""
                # output = "- in sudo mode"
            
            # Logging
            print(exit_status)
            print(f"Output: {output}")
            if error:
                print(f"Error: {error}")
            
            output = output.replace("\r\n", " ").strip()
            output = output.replace("\n", " ").strip()

            if exit_status == 0:
                update_status(service['name'], f"Stop: Force Killed port(s) {port_or_service}. Refresh Status... Output: {output}")
                log_activity(f"FORCE KILLED {service['name']} port(s) {port_or_service}")
                update_last_activity(f"FORCE KILLED {service['name']} port(s) {port_or_service}")
                #messagebox.showinfo("Kill Port", f"Force Killed port(s) {port_or_service}: {output}")

            elif error: 
                error = error.replace("\r\n", " ").strip()
                error = error.replace("\n", " ").strip()
                update_status(service['name'], f"Stop: Force Killed FAILED on port(s) {port_or_service}. Error: {error}")
                log_activity(f"FORCE KILLED FAILED for {service['name']} port(s) {port_or_service}")
                update_last_activity(f"FORCE KILLED FAILED on{service['name']} port(s) {port_or_service}")
                #messagebox.showerror("Kill Port", f"Force Killed FAILED on port(s) {port_or_service}: {error}")
            else:
                #messagebox.showinfo("Kill Port",f"Process Executed: {output}")
                log_activity(f"FORCE KILL EXECUTED for {service['name']} port(s) {port_or_service}")
                update_last_activity(f"FORCE KILL EXECUTED on{service['name']} port(s) {port_or_service}")
                update_status(service['name'], f"Stop: Force Kill Executed on port(s) {port_or_service}. Refresh Status... Output: {output}")

        except Exception as e:
                #messagebox.showerror("Kill Port", f"Kill Port Error: {e}")
                print("hereeee")
                update_status(service['name'], f"Stop: Force Killed FAILED on port(s) {port_or_service}. Error: {e}")
                log_activity(f"FORCE KILLED FAILED for {service['name']} port(s) {port_or_service}")
                update_last_activity(f"FORCE KILLED FAILED on{service['name']} port(s) {port_or_service}")
       
    else:
        #messagebox.showerror("Kill Port", "Missing server parameters. Need Username, Password and PORT should be given")
        update_status(service['name'], f"Stop error: Missing server parameters. Need Username, Password and PORT should be given")
    
    return False

def remove_service(ip, service_name):
    global servers  # Assuming your server list is stored in a global variable called `servers`
    
    service_name = str(service_name) #to avoid issue if the service alias is a number
    for server in servers:
        if server['ip'] == ip:
            original_len = len(server['services'])
            server['services'] = [s for s in server['services'] if s['name'] != service_name]
            if len(server['services']) < original_len:
                #print(f"Removed service '{service_name}' from server '{ip}'")
                log_activity(f"REMOVED service '{service_name}' from server '{ip}'")

                # If no services remain, optionally remove the server too
                if not server['services']:
                    servers.remove(server)
                    log_activity(f"REMOVED server '{ip}' as it has no remaining services")
                
                save_servers(servers)
                update_table(servers)
                return True
                
    print(f"Service '{service_name}' not found under server '{ip}'")
    return False

def save_new_order():
    global servers, tree
    server_data= servers
    """
    Updates the 'order' field of each service in servers_send
    based on the current order of rows in the Treeview.
    """
    # Get ordered rows from Treeview
    if server_data:
        rows = tree.get_children()
        
        order_counter = 1  # start from 1 (you can change to 0 if needed)

        for item in rows:
            values = tree.item(item, "values")
            ip = values[0]
            service_name = values[1]

            # Find this service in servers_send and update its order
            for server in server_data:
                if server["ip"] == ip:
                    for service in server["services"]:
                        if service["name"] == service_name:
                            service["order"] = order_counter
                            order_counter += 1
                            break
                    break  # move to next row once found

        save_servers(server_data)
        servers = server_data
        #print(servers)
        # btn_refresh.invoke()
        log_activity("Reordered Services")
        update_last_activity("Reordered Services")

        print("New order saved to servers.env")
        btn_ordrch.pack_forget()
        btn_ordrcan.pack_forget()
        chk_reorder.pack(side="right", padx=2, pady=2)
        reorder_var.set(False)
        chk_auto_refresh.config(state="normal")
        btn_refresh.config(state="normal")
        tree.selection_remove(tree.selection())
        messagebox.showinfo("Updated Service Order", "New Services Order is saved succesfully.")

def cancel_new_order():
    global servers
    update_table(servers)
    btn_ordrch.pack_forget()
    btn_ordrcan.pack_forget()
    chk_reorder.pack(side="right", padx=2, pady=2)
    reorder_var.set(False)
    tree.selection_remove(tree.selection())
    chk_auto_refresh.config(state="normal")
    btn_refresh.config(state="normal")
    btn_refresh.invoke()

def open_server_modal(mode, selected_alias, selected_ip):
    print(mode)
    server_data= servers
    def run_validate_with_progress():
        progress_win = show_progress('Validating Service... ')

        def task():
            try:
                save_modal_data()
            finally:
                progress_win.destroy()

        threading.Thread(target=task).start()
    
    def save_modal_data():
        nonlocal mode
        portype = ''
        os_type = ''
        ip = ip_entry.get().strip()
        username = username_entry.get().strip()
        password = password_entry.get().strip()
        if username and password:
            os_type = detect_os_type(ip, username, password)
            if os_type not in ["Linux", "Windows"]:
                messagebox.showerror("Error Validating service", os_type)
                return
        
        alias = alias_entry.get().strip()
        port = port_entry.get().strip().strip(",")
        if os_type not in ["Windows"]: #Only windows services can have spaces in thier name
            port = port.replace(' ', '')
        
        # Blocklist (all lower-case for case-insensitive check)
        BLACKLISTED = [
            "rm -rf", "reboot", "poweroff", "halt",
            "init 0", "init 6",
            "mkfs", "fdisk", "parted", "dd ", "kill -9 1",
            ">: /dev/", ">/dev/sd",  # disk overwrite tricks
            ":(){",  # fork bomb

            # Windows
            "reboot",
            "format", "del c:\\", "erase c:\\", "rd /s /q",
            "taskkill /f /im winlogon.exe",
            "bcdedit", "sdelete", "cipher /w",
        ]

        def is_safe_command(cmd: str) -> bool:
            cmd_lower = cmd.lower()
            for bad in BLACKLISTED:
                if bad in cmd_lower:   #substring match
                    return bad
            return ""
        
        start_script = start_entry.get().strip().strip('"')
        stop_script = stop_entry.get().strip().strip('"')
        logfile = logfile_entry.get().strip().strip('"')
        
        # Validation before saving
        for field, value in [("Start script", start_script), ("Stop script", stop_script), ("Log file", logfile)]:
            if is_safe_command(value):
                messagebox.showerror("Invalid Command", f"{field} contains dangerous command! \n{value}")
                return
        
        if alias_entry.get().strip().isdigit():
            messagebox.showerror("Invalid Alias", "Digits-only entries not allowed in Service Alias field.")
            return

        loglen = log_length_dropdown.get().strip()
        critical = critical_var.get()
        if not ip or not alias:
            messagebox.showerror("Missing Fields", "IP and Service Alias are mandatory.")
            return
        
        if port.isdigit():
            portype = 'P'
        elif port.replace(',', '').isdigit():
            portype = 'M'
        elif not port:
            portype = 'R'
                
        if not portype and not username and not password:
            messagebox.showerror("Error Validating service", f"Service {port} needs Username and Password.")
            return
        if start_script or stop_script or logfile:
            if not username and not password:
                messagebox.showerror("Error Validating service", "Scripts/Log checks need Username and Password.")
                return
        
        alias_list = [service['name'] for server in server_data for service in server['services']]
        
        def get_ip_mode(ip):
            for server in server_data:
                if server['ip'] == ip:
                    return "addplus"  # IP exists, add to existing server
            return "add"
        
        # If they changed IP address, it means remove exisitng entry and go in add mode
        if selected_ip and not ip == selected_ip:
            remove_service(selected_ip, selected_alias)
            alias_list.remove(selected_alias)
            mode = get_ip_mode(ip)

        if mode == "add" or mode == "addplus":
            # Check duplicate alias
            if alias in alias_list:
                messagebox.showerror("Duplicate Alias", f"Service Alias '{alias}' already exists.")
                return

            updated_status = f"ADDED{' CRITICAL' if critical else ''} service {alias}"
            new_service = {
                "name": alias,
                "username": username,
                "password": password,
                "port": port,
                "ptyp": portype,
                "ostyp": os_type,
                "start_script": start_script,
                "stop_script": stop_script,
                "logfile": logfile,
                "loglen" : loglen,
                "critical": critical,
                "status": updated_status + ", Refresh Status..."
            }

            # Try to find an existing server entry
            found = False
            for server in server_data:
                if server['ip'] == ip:
                    server['services'].append(new_service)
                    found = True
                    break

            # If not found, create new server entry
            if not found:
                new_server = {
                    "ip": ip,
                    "services": [new_service]
                }
                server_data.append(new_server)

            # Save and refresh
            save_servers(server_data)
            update_table(server_data)
            log_activity(updated_status)
            update_last_activity(updated_status)
            modal.destroy()

        elif mode == "edit":
            if alias != selected_alias and alias in alias_list:
                messagebox.showerror("Duplicate Alias", f"Alias '{alias}' already exists.")
                return
            
            found = False
            newip = False
            updated_status = f"EDITED{' CRITICAL' if critical else ''} service {alias}"

            for server in server_data:
                for service in server.get("services", []):
                    if service.get("name", "") == selected_alias:
                        # Update server-wide fields (optional: only if needed)
                        # server['ip'] = ip

                        # Update the matched service
                        service['name'] = alias
                        service['username'] = username
                        service['password'] = password
                        service['port'] = port
                        service['ptyp'] = portype
                        service['ostyp'] = os_type
                        service['start_script'] = start_script
                        service['stop_script'] = stop_script
                        service['logfile'] = logfile
                        service['loglen'] = loglen
                        service['critical'] = critical
                        service['status'] = updated_status + ", Refresh Status..."
                        
                        found = True
                        break  # Stop inner loop
                if found:
                    break  # Stop outer loop once service is found

            if found:
                save_servers(server_data)
                update_table(server_data)
                # btn_refresh.invoke()
                log_activity(updated_status)
                update_last_activity(updated_status)
                modal.destroy()
            else:
                messagebox.showerror("Not Found", f"Service with alias '{selected_alias}' not found.")

        servers = load_servers()

    modal = tk.Toplevel(app)
    modal.title("Add Service" if mode == "add" or mode == "addplus" else f"Edit Service - {selected_alias}")
    modal.geometry("800x500")
    modal.transient(app)
    modal.grab_set()
    #modal.resizable(False, False)

    # Center on main window
    modal.update_idletasks()
    x = app.winfo_rootx() + app.winfo_width() // 2 - 100
    y = app.winfo_rooty() + app.winfo_height() // 2 - 250
    modal.geometry(f"500x500+{x}+{y}")

    tk.Label(modal, text="IP Address*:").pack(anchor="w", padx=10, pady=5)
    ip_entry = ttk.Entry(modal)
    ip_entry.pack(fill="x", padx=10)

    tk.Label(modal, text="Username:").pack(anchor="w", padx=10, pady=5)
    username_entry = ttk.Entry(modal)
    username_entry.pack(fill="x", padx=10)

    tk.Label(modal, text="Password:").pack(anchor="w", padx=10, pady=5)
    password_entry = ttk.Entry(modal, show="*")
    password_entry.pack(fill="x", padx=10)

    tk.Label(modal, text="Service Alias*:").pack(anchor="w", padx=10, pady=5)
    alias_entry = ttk.Entry(modal)
    alias_entry.pack(fill="x", padx=10)

    tk.Label(modal, text="Port(s)/Service:").pack(anchor="w", padx=10, pady=5)
    port_entry = ttk.Entry(modal)
    port_entry.pack(fill="x", padx=10)

    tk.Label(modal, text="Start Script:").pack(anchor="w", padx=10, pady=5)
    start_entry = ttk.Entry(modal)
    start_entry.pack(fill="x", padx=10)

    tk.Label(modal, text="Stop Script:").pack(anchor="w", padx=10, pady=5)
    stop_entry = ttk.Entry(modal)
    stop_entry.pack(fill="x", padx=10)

    tk.Label(modal, text="Logfile Path:").pack(anchor="w", padx=10, pady=5)
    logfile_entry = ttk.Entry(modal)
    logfile_entry.pack(fill="x", padx=10)
    
    row = tk.Frame(modal)
    row.pack(anchor="w", padx=10, pady=10)
    
    tk.Label(row, text="Error check last",
        font=("Arial", 9)).pack(side="left", padx=0, pady=2)

    log_length_dropdown = ttk.Combobox(
        row,
        values=["1", "5", "10", "15", "20", "30", "35", "40", "45", "50"],
        state="readonly",
        width=3
    )
    log_length_dropdown.set("50")
    log_length_dropdown.pack(side="left", padx=0)
    tk.Label(row, text="lines",
        font=("Arial", 9)).pack(side="left", padx=(0,30), pady=2)
        
    # Inline label
    tk.Label(row, text="(Enables AutoStart* and Emails)",
             fg="slategray", font=("Arial", 8)).pack(side="right", padx=0, pady=2)

    # Checkbox
    critical_var = tk.BooleanVar()
    ttk.Checkbutton(row, text="Critical Service", variable=critical_var).pack(side="right", padx=0)

    
    ttk.Button(modal, text="Save Service", command=run_validate_with_progress).pack(pady=3)
    
    if mode == "addplus":
        modal.after(100, lambda: alias_entry.focus_set())
    
    def get_server_and_service_by_alias(alias, servers_list):
        for server in servers_list:
            for service in server.get("services", []):
                if service.get("name", "") == alias:
                    return server, service  # Return both
        return None, None

    # Prefill if editing
    if mode == "edit" and server_data and selected_alias:
        selected_server, selected_service = get_server_and_service_by_alias(selected_alias,server_data)
        if selected_server and selected_service:
            ip_entry.insert(0, selected_server.get("ip", ""))
            alias_entry.insert(0, selected_service.get("name", ""))
            username_entry.insert(0, selected_service.get("username", ""))
            password_entry.insert(0, selected_service.get("password", ""))
            port_entry.insert(0, selected_service.get("port", ""))
            start_entry.insert(0, selected_service.get("start_script", ""))
            stop_entry.insert(0, selected_service.get("stop_script", ""))
            logfile_entry.insert(0, selected_service.get("logfile", ""))
            log_length_dropdown.set(selected_service.get("loglen", "50"))
            critical_var.set(selected_service.get("critical", False))
    # Prefill if editing
    elif mode == "addplus" and server_data and selected_alias:
        selected_server, selected_service = get_server_and_service_by_alias(selected_alias,server_data)
        if selected_server and selected_service:
            ip_entry.insert(0, selected_server.get("ip", ""))
            username_entry.insert(0, selected_service.get("username", ""))
            password_entry.insert(0, selected_service.get("password", ""))

# Function for All activity button
def open_activity():
    log_window = tk.Toplevel(app)
    log_window.title("📜 All Activity")
    log_window.geometry("800x600")
    
    # Make it modal
    log_window.transient(app)
    log_window.grab_set()
    log_window.focus_force()
    
    content_frame = tk.Frame(log_window, bg="#f0f0f0")  # Set background to gray
    content_frame.pack(fill="both", expand=True)

    # Scrollbar
    scrollbar = tk.Scrollbar(content_frame)
    scrollbar.grid(row=0, column=1, sticky="ns")

    # Text widget styled to blend into background
    log_text = tk.Text(
        content_frame,
        wrap="none",
        yscrollcommand=scrollbar.set,
        bg=content_frame.cget("bg"),  # Match parent background
        relief="flat",                # No 3D border
        bd=0,                         # No border
        highlightthickness=0,         # Remove border highlight
        font=("Consolas", 10),        # Optional: monospaced font
        fg="black"                    # Optional: text color
    )
    log_text.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
    content_frame.grid_rowconfigure(0, weight=1)
    content_frame.grid_columnconfigure(0, weight=1)

    scrollbar.config(command=log_text.yview)

    # Load log file (decrypted)
    if os.path.exists(enc_file):
        try:
            with open(enc_file, "rb") as f:
                encrypted_data = f.read()
            decrypted_data = fernet.decrypt(encrypted_data).decode()
            log_text.insert("1.0", decrypted_data)
        except Exception as e:
            log_text.insert("1.0", f"Error reading log: {e}")
    else:
        log_text.insert("1.0", "No activity log found.")
        
    # Make it read-only
    log_text.config(state="disabled")
    
    # Wait here until the log window is closed
    log_window.wait_window()

def monitor_services():
    global is_refreshing, coll_error_lines, email_notify_running, log_notify_running, ignore_patterns
    is_refreshing = True
    
    print("[Monitor] Started")
    btn_refresh.pack_forget()
    lbl_last_refresh.config(text=f"Refreshing...")
    chk_auto_refresh.config(state="disabled")
    chk_reorder.config(state="disabled")
    btn_health.config(state="disabled")
    btn_stopall.config(state="disabled")
    ignore_patterns = load_ignore_patterns()
    #print(ignore_patterns)
    tree.selection_remove(tree.selection())

    def check_server_services(server):
        for service in server['services']:
            if stop_monitor_event.is_set():
                print(f"[Monitor] Stopping check on {server['ip']}")
                return
            #print(f"[Monitor] Checking: {service['name']}")
            check_service(server, service)

    with ThreadPoolExecutor(max_workers=7) as executor:
        futures = [executor.submit(check_server_services, server) for server in servers]
        for future in futures:
            if stop_monitor_event.is_set():
                print("[Monitor] Stop signal received. Exiting early.")
                return
            future.result()
            
    if auto_refresh_running and email_notify_running:
        check_size_health_runnable() # ----CHECK SERVER HEALTH in MONITOR mode
        #print (coll_error_lines)
        if coll_error_lines and log_notify_running:
            formatted_coll_error = "<br><br>".join(line for line in coll_error_lines)
            #print(formatted_coll_error)
            send_email_background(f"LOG ERRORS in {len(coll_error_lines)} Services",f"{formatted_coll_error}")
    
    update_last_refresh_time()
    chk_auto_refresh.config(state="normal")
    chk_reorder.config(state="normal")
    btn_health.config(state="normal")
    btn_stopall.config(state="normal")
    lbl_last_refresh.pack_forget()
    selected_items = tree.selection()
    if selected_items:
        btn_start.config(state="normal")
        btn_download.config(state="normal")
        btn_stop.config(state="normal")
    btn_refresh.pack(side="left", padx=5)
    lbl_last_refresh.pack(side="left", padx=10, pady=5)
    is_refreshing = False
    coll_error_lines = []
    print("[Monitor] Finished monitoring cycle")

def start_monitor_services():
    global monitor_thread, stop_monitor_event

    # Stop old one if running
    if monitor_thread and monitor_thread.is_alive():
        print("[Monitor] Stopping old thread")
        stop_monitor_event.set()
        monitor_thread.join(timeout=2)  # Wait max 5s for clean stop

    # Clear stop signal and start new thread
    stop_monitor_event.clear()
    monitor_thread = threading.Thread(target=monitor_services)
    monitor_thread.start()

# Monitor services
def check_service(server, service):
    global auto_recover_running, email_notify_running
    
    os_type = ''
    criticality = ''
    startable = False
    is_port = False
    dead_ports = []
    service_status = 'Invalid Config...'
    ports = []
    os_type = service['ostyp']
    username = service['username']
    password = service['password']
    ptype = service['ptyp']
    start_script = service['start_script']
    if service.get('critical', False): # if critical is True
        criticality = '*'
    
    if os_type:
        service['status'] = f"{'Checking alive status..., '} {os_type}"
    else:
        service['status'] = f"{'Checking alive status....'}"
    
    update_status(service['name'], service['status'])
        
    if username and password and (not ptype or start_script):
        startable = True
    
    if ptype == 'M' or ptype == 'P':
        is_port = True
    
    # Determine if it's a port number or a service name
    port_or_service = service['port']
    is_alive = True  # Assume alive until proven otherwise
    is_unreachable = False
    
    if is_port:
        ports = [int(p.strip()) for p in port_or_service.split(',')]

        for port in ports:
            port_status = check_port(server['ip'], port)
            print(port_status + " here")
            if port_status == "open":
                service_status = "Alive"
            elif port_status == "refused": #or port_status == "timeout"
                dead_ports.append(port)
            else:
                is_alive = False
                service_status = f"Unreachable ({port_status})"
                is_unreachable = True

        if dead_ports: #and not service_status.startswith("Unreach"):
            is_alive = False
            service_status = "Dead"

    elif ptype == 'R':
        extras =""
        if service['start_script']:
            extras = extras + ", Start "
        if service['stop_script']:
            extras = extras + "& Stop "
        if extras:
            extras = extras + "Available"
        
        service_status = "No Port" + extras

    elif username and password and not is_port:
        status = check_service_status(server, service, port_or_service, os_type)
        
        if status.lower() in ["active", "running"]:
            service_status = "Alive"
        elif status.lower() in ["inactive", "failed", "stopped", "paused", "stop pending"]:
            is_alive = False
            service_status = "Dead"
        elif status:
            is_alive = False
            service_status = f"Unreachable ({status})"
            is_unreachable = True
    
    # Check log
    if service['logfile']:
        logpaths = service['logfile']
    else:
        logpaths = ""
    if username and password and not is_unreachable and (service['logfile'] or not is_port):    
        service['status'] = f"{service_status}, {os_type}, Checking logfile status..."
        update_status(service['name'], service['status'])
        logfile_status = check_logfile(server, service, logpaths)
    else:
        logfile_status = ""
    
    service['status'] = f"{service_status}{criticality}{'('+','.join(map(str, dead_ports))+')' if dead_ports and len(ports)>1 else ''}{', ' if os_type else ''}{os_type}{', ' if logfile_status else ''}{logfile_status}"
    
    if not is_alive and criticality:
        if email_notify_running and (is_unreachable or not startable or not auto_recover_running):
            send_email_background(f"{service['name']} is DOWN", f"The Critical Service <b>{service['name']}</b>({','.join(map(str, dead_ports)) if dead_ports else port_or_service}) on <b>{server['ip']}</b> is currently <b>DOWN</b> ({service_status}). Check Server.")
        if auto_recover_running and startable:
            #run_action_with_progress("AUTO RECOVER: Start Critical Service"". Please wait......", lambda: start_service(server, service))
            execute_remote_service_action(server, service, "start")
            return
    
    update_status(service['name'], service['status'])

# New helper to check service status remotely
def check_service_status(server, service, service_name, os_type):
    import paramiko
    try:
        ssh = paramiko.SSHClient()
        ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        ssh.connect(server['ip'], username=service['username'], password=service['password'], timeout=5)

        if os_type == "Linux":
            cmd = f"systemctl is-active {service_name}"
        elif os_type == "Windows":
            # Simplified version using PowerShell
            cmd = f'powershell -Command "(Get-Service -Name \'{service_name}\' -ErrorAction SilentlyContinue).Status"'
        else:
            return False

        stdin, stdout, stderr = ssh.exec_command(cmd)
        output = stdout.read().decode().strip().lower()
        ssh.close()

        return output
    except Exception as e:
        print(f"[!] Service status check error: {e}")
        return str(e)
        
# Update status of a service in the table
def update_status(servicename, newstatus):
    for row in tree.get_children():
        service_name = tree.item(row, "values")[1]  # Get the service name from the row
        if service_name == servicename:
            tree.item(row, values=(tree.item(row, "values")[0], servicename, tree.item(row, "values")[2], newstatus))
            status_text = newstatus[:6]
            if status_text.startswith("Dead*") or status_text.startswith("Un"):
                tree.item(row, tags=("dead_critical_status",))
            elif status_text.startswith("Alive*"):
                tree.item(row, tags=("critical_status",))
            elif status_text.startswith("Dead"):
                tree.item(row, tags=("dead_status",))
            elif status_text.startswith(".") or status_text.startswith("S") or status_text.startswith("A"):
                tree.item(row, tags=("run_status",))
            else:
                tree.item(row, tags=())
            break

# Handles Start and Stop of Service/Scripts
def execute_remote_service_action(server, service, action_type):
    global auto_recover_running, email_notify_running
    # Validate action_type
    is_port = False
    if action_type not in ["start", "stop"]:
        #messagebox.showerror("Service Action", f"Unknown action type: {action_type}")
        print ("INVALID ACTION")
        return
    update_status(service['name'], f"...{'Auto Recover: ' if auto_recover_running else ''} {action_type.capitalize()} requested. Connecting...")
    btn_refresh.pack_forget()
    lbl_last_refresh.pack_forget()
    lbl_action_run.pack(side="left", padx=10, pady=5)
    chk_auto_refresh.config(state="disabled")
    btn_stopall.config(state="disabled")

    log_activity(f"{'AUTO RECOVER: ' if auto_recover_running else ''}{action_type} service requested for {service['name']} on {server['ip']}")
    update_last_activity(f"{'AUTO RECOVER: ' if auto_recover_running else ''}{action_type} service requested for {service['name']}")
    
    script_key = f"{action_type}_script"
    script = service.get(script_key, "").strip()
    port_or_service = service['port']
    ptype = service['ptyp']
    if ptype == 'M' or ptype == 'P':
        is_port = True
    
    if service['username'] and service['password'] and (script or (port_or_service and not is_port)):
        try:
            ssh = paramiko.SSHClient()
            ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
            ssh.connect(
                hostname=server['ip'],
                username=service['username'],
                password=service['password']
            )

            sudocmd = False
            os_type = service.get('ostyp', '').lower()
            
            if os_type == 'windows':
                if script:
                    update_status(service['name'], f'... Windows. RUNNING {action_type.capitalize()} script...')
                    # Step 1. Check if user session is active
                    stdin, stdout, stderr = ssh.exec_command("query user")
                    output = stdout.read().decode()
                    print("Session check:\n", output)
                    jobname = service['name'].replace(" ", "").replace('"', '')
                    username=service['username']
                    password=service['password']
                    
                    active_sessions = []
                    for line in output.splitlines():
                        if "Active" in line and username in line:
                            parts = line.split()
                            # first column is username, second is session name, third is ID, etc.
                            if parts[0].lower() == username.lower():
                                active_sessions.append(parts[0])

                    # now check if exactly one active session for this user
                    if len(active_sessions) == 1:
                        # Safe to use /IT
                        full_command = (
                            fr'schtasks /create /tn "{jobname}" /tr "\"{script}\"" '
                            fr'/sc once /st 23:59 /f /RL HIGHEST /IT '
                            fr'& schtasks /run /tn "{jobname}"'
                        )
                    else:
                        response = messagebox.askyesno(
                            title=f"Confirm Script {action_type.capitalize()}",
                            message=f"The Windows User '{username}' has not logged in. \nProceed with Background as SYSTEM account? {action_type.capitalize()} (No visible CMD window)"
                        )
                        if response:
                            # Fall back to /ru /rp
                            full_command = (
                                fr'schtasks /create /tn "{jobname}" /tr "\"{script}\"" '
                                fr'/sc once /st 23:59 /ru SYSTEM /RL HIGHEST /f '
                                fr'& schtasks /run /tn "{jobname}"'
                            )
                        else:
                            return
                else:
                    update_status(service['name'], f'... Windows. RUNNING {action_type.capitalize()} service...')
                    command = port_or_service.replace('"', '')
                    full_command = f'powershell -Command "{action_type.capitalize()}-Service -Name ""{command}"""'
                stdin, stdout, stderr = ssh.exec_command(full_command)
            else:
                # For Linux: if it is a Service name and no script then add the sudo command before.
                if port_or_service and not script:
                    update_status(service['name'], f'... Linux. RUNNING {action_type.capitalize()} service...')
                    script = f"sudo systemctl {action_type} {port_or_service}"
                    sudocmd = True
                if script.lower().startswith("sudo"):
                    sudo_command = f"echo '{service['password']}' | sudo -S {script[5:].strip()}"
                    full_command = (
                        "[ -f /etc/profile ] && source /etc/profile; "
                        "[ -f ~/.bash_profile ] && source ~/.bash_profile; "
                        "[ -f ~/.bashrc ] && source ~/.bashrc; "
                        f"{sudo_command}"
                    )
                    sudocmd = True
                else:
                    update_status(service['name'], f'... Linux. RUNNING {action_type.capitalize()} script...')
                    parts = shlex.split(script)  # respects quotes
                    if parts[0] == "cd":
                        script_path = parts[1]  # correctly handles quoted paths
                    else:
                        script_path = parts[0]
                    script_dir = posixpath.dirname(script_path) or "$HOME"
                    log_file = posixpath.join(script_dir, "nohup.out")

                    # Base environment setup
                    env_load = (
                        "[ -f /etc/profile ] && source /etc/profile; "
                        "[ -f ~/.bash_profile ] && source ~/.bash_profile; "
                        "[ -f ~/.bashrc ] && source ~/.bashrc; "
                        "shopt -s expand_aliases; "
                    )

                    # Decide if bash -c is needed (for multi-command scripts)
                    if any(op in script for op in ["&&", ";", "||"]):
                        # Wrap entire workflow in bash -c for multi-command scripts
                        safe_script = f"nohup bash -c '{env_load} {script}' > {log_file} 2>&1 &"
                    else:
                        # Single command — can run directly with environment sourced
                        safe_script = f"nohup {env_load} {script} > {log_file} 2>&1 &"

                    full_command = safe_script

                if sudocmd: #commands that require password prompts need TTY
                    stdin, stdout, stderr = ssh.exec_command(full_command, get_pty=True)
                else:
                    stdin, stdout, stderr = ssh.exec_command(full_command)
            
            exit_status = stdout.channel.recv_exit_status()
            output = stdout.read().decode().strip()
            error = stderr.read().decode().strip()
            ssh.close()
            
            # Handle sudo message noise
            if sudocmd and error.startswith("[sudo] password for") and exit_status == 0:
                error = ""
                output = "- in sudo mode"
            
            # Logging
            print (full_command)
            print(exit_status)
            print(f"Output: {output}")
            if error:
                print(f"Error: {error}")
            
            if f"failed to {action_type}" in output.lower() and not error:
                error = output
                output = ""
            
            output = output.replace("\r\n", " ").strip()
            output = output.replace("\n", " ").strip()

            if exit_status == 0 and not error:
                update_status(service['name'], f"{'Auto Recover: ' if auto_recover_running else ''}{action_type.capitalize()} performed. REFRESH Status..  {'Output: ' if output else ''}{output}")
                #messagebox.showinfo(f"{action_type.capitalize()} Service", f"Success {action_type}ing service: {output}")
                if auto_recover_running and email_notify_running:
                    send_email_background(f"{service['name']}({service['port']}) was DOWN and RECOVERED", f"The Critical Service <b>{service['name']}</b> on <b>{server['ip']}</b> was <b>DOWN</b> and is successfully AUTO RECOVERED to <b>Alive</b> state.")
                
                log_activity(f"{'AUTO RECOVER: ' if auto_recover_running else ''}{action_type} service SUCCESS for {service['name']}({service['port']}) on {server['ip']}")
                update_last_activity(f"{'AUTO RECOVER: ' if auto_recover_running else ''}{action_type} service SUCCESS for {service['name']}")

            elif error: 
                update_status(service['name'], f"{'Auto Recover: ' if auto_recover_running else ''}{action_type.capitalize()} perform FAILED... {'Error: ' if error else ''}{error}")
                #messagebox.showerror(f"{action_type.capitalize()} Service", f"Failed to {action_type} service: {error}")
                if auto_recover_running and email_notify_running:
                    send_email_background(f"{service['name']} is DOWN and FAILED to Recover.", f"The Critical Service <b>{service['name']}</b>({service['port']}) on <b>{server['ip']}</b> is <b>DOWN</b> and AUTO RECOVER <b>FAILED</b>. Error: {error}")
                    
                log_activity(f"{'AUTO RECOVER: ' if auto_recover_running else ''}{action_type} service FAILED for {service['name']}({service['port']}) on {server['ip']} with error {error}")
                update_last_activity(f"{'AUTO RECOVER: ' if auto_recover_running else ''}{action_type} service FAILED for {service['name']}")
            else:
                #messagebox.showinfo(f"{action_type.capitalize()} Service", f"Service {action_type}ed successfully:\n{output}")
                update_status(service['name'], f"{'Auto Recover: ' if auto_recover_running else ''}{action_type.capitalize()} performed. REFRESH Status..  {'Output: ' if output else ''}{output}")

        except Exception as e:
            update_status(service['name'], f"{'Auto Recover: ' if auto_recover_running else ''}{action_type.capitalize()} perform FAILED... {'Error: ' if e else ''}{e}")
                
    elif service['username'] and service['password'] and is_port and action_type == "stop":
        #confirm_kill_port(port_or_service, service['name'])
            kill_port(server, service)
    else:
        if not auto_recover_running:
            update_status(service['name'],f"{action_type.capitalize()} error: Missing server parameters. Need Username, Password with Service Name or {action_type.capitalize()} Script.")
    
    chk_auto_refresh.config(state="normal")
    btn_stopall.config(state="normal")
    lbl_action_run.pack_forget()
    btn_refresh.pack(side="left", padx=5)
    lbl_last_refresh.pack(side="left", padx=10, pady=5)

def start_service(server, service):
    execute_remote_service_action(server, service, "start")

def stop_service(server, service):
    execute_remote_service_action(server, service, "stop")

def download_logfile(server, service):

    username = service.get("username")
    password = service.get("password")
    logfile_path = service.get("logfile", "").strip()
    is_windows = service.get("ostyp", "").lower() == "windows"
    service_name = service.get("port", "").strip()
    if service_name:
        is_service_name = not service_name.isdigit()
    else:
        is_service_name = False
    loglen = 50

    if username and password:
        try:
            ssh = paramiko.SSHClient()
            ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
            ssh.connect(hostname=server["ip"], username=username, password=password, timeout=5)

            if logfile_path:
                if is_windows:
                    if "*" in logfile_path:
                        # Handle wildcard case → pick latest matching file
                        command = (
                            f'powershell -Command "'
                            f'$file = Get-ChildItem -Path \'{logfile_path}\' | Sort-Object LastWriteTime -Descending | Select-Object -First 1; '
                            f'if ($file) {{ Get-Content -Path $file.FullName -Tail {loglen} }}"'
                        )
                    else:
                        # Direct file case
                        command = f'powershell -Command "Get-Content -Path \'{logfile_path}\' -Tail {loglen}"'
                    stdin, stdout, stderr = ssh.exec_command(command)
                else:
                    if "*" in logfile_path:
                        # Wildcard → pick latest file, but show error if none match
                        command = (
                            f"sh -c \"file=$(ls -1t {logfile_path} | head -n 1); "
                            f"if [ -n \\\"$file\\\" ]; then tail -n {loglen} \\\"$file\\\"; "
                            f"else echo 'No files matched pattern: {logfile_path}' >&2; fi\""
                        )
                    else:
                        # Exact filename
                        command = f"tail -n {loglen} {logfile_path}"
                    stdin, stdout, stderr = ssh.exec_command(command)
            elif not is_windows and is_service_name:
                # Fallback to journalctl
                command = f"echo '{password}' | sudo -S journalctl -u {service_name} --no-pager -n 50"
                stdin, stdout, stderr = ssh.exec_command(command, get_pty=True)
            else:
                messagebox.showerror("Download Logfile", "No logfile path or Linux service name found.")
                ssh.close()
                return
            
            output = stdout.read().decode()
            error = stderr.read().decode().strip()
            ssh.close()

            # Handle sudo password prompt noise
            if error.startswith("[sudo] password for") and output:
                error = ""

            if error and not output:
                messagebox.showerror("Download Logfile", f"Error: {error}")
                return

            local_path = f"{service['name']}_log.txt"
            with open(local_path, "w", encoding="utf-8") as local_file:
                local_file.write(output)

            try:
                subprocess.run(["notepad", local_path], check=True)
            except FileNotFoundError:
                print("Notepad not found. Make sure this is run on Windows.")
            except Exception as e:
                print(f"Error opening logfile: {e}")

        except Exception as e:
            messagebox.showerror("Download Logfile", f"Error downloading logfile: {e}")
    else:
        messagebox.showerror("Download Logfile", "Missing server username or password.")

def update_table(servers_send):
    global last_coll_log
    last_coll_log = {}

    # Clear existing rows in Treeview
    for i in tree.get_children():
        tree.delete(i)

    # Flatten all services into a single list with their IP
    all_services = []
    for server in servers_send:
        ip = server.get('ip', '')
        for service in server.get('services', []):
            all_services.append({
                "ip": ip,
                "service": service
            })

    # Sort globally by 'order' if present, otherwise keep original relative order
    all_services = sorted(all_services, key=lambda x: x['service'].get('order', float('inf')))
    
    # Insert all rows in Treeview
    for entry in all_services:
        ip = entry['ip']
        service = entry['service']
        tree.insert(
            "", "end",
            values=(
                ip,
                service.get('name', ''),
                service.get('port', ''),
                service.get('status', '')
            )
        )
        last_coll_log[service.get('name', '')] = ""

def get_selected_service():
    try:
        selected_item = tree.selection()[0]  # Get selected row ID
        row_values = tree.item(selected_item, "values")
        ip, service_name, port = row_values[:3]

        # Find the matching service in the servers list
        for server in servers:
            if server['ip'] == ip:
                for service in server['services']:
                    if service['name'] == service_name and str(service['port']) == str(port):
                        return server, service
        return None, None
    except IndexError:
        messagebox.showerror("Selection Error", "No service selected!")
        return None, None

def check_size_health_runnable():
    run_action_with_progress("Checking ALL Servers Health. Please wait......", lambda: check_size_health())
    
def check_health_window_runnable():
    run_action_with_progress("Checking ALL Servers Health. Please wait......", lambda: health_check_window())

def run_service_action_in_thread(server, service, action):
    # Try to acquire a worker slot (non-blocking)
    if not thread_limiter.acquire(blocking=False):
        messagebox.showerror("Too Many Tasks", "A maximum of 10 service operations can run at once.")
        return

    def worker():
        try:
            tree.selection_remove(tree.selection())
            if action == "start" or action == "stop":
                execute_remote_service_action(server, service, action)
            elif action == "kill":
                kill_port(server, service)
            else:
                print("INVALID ACTION")
        finally:
            thread_limiter.release()   # release slot no matter what happens

    threading.Thread(target=worker, daemon=True).start()

def stop_selected_service():
    server, service = get_selected_service()
    if server and service:
        run_service_action_in_thread(server, service, "stop")

def start_selected_service():
    tree.item(tree.selection()[0], tags=("dead_status",))
    server, service = get_selected_service()
    if server and service:
        run_service_action_in_thread(server, service, "start")

def download_selected_logfile():
    server, service = get_selected_service()
    if server and service:
        run_action_with_progress("Downloading and Viewing Log.....", lambda: download_logfile(server, service))

def on_selection_change(event):
    check_selection()

def check_selection():
    # Check if a row is selected and not in any start/stop process
    selected_items = tree.selection()
    if selected_items and not is_refreshing:
        values = tree.item(selected_items[0], "values")
        col4 = values[3]
        if col4 and not col4.split()[0] == "...":
            btn_start.config(state="normal")
            btn_download.config(state="normal")
            btn_stop.config(state="normal")
        else:
            btn_start.config(state="disabled")
            btn_download.config(state="disabled")
            btn_stop.config(state="disabled")
    else:
        btn_start.config(state="disabled")
        btn_download.config(state="disabled")
        btn_stop.config(state="disabled")

# Check logfile for errors
def check_logfile(server, service, logfile_path):
    global coll_error_lines, ignore_patterns, email_notify_running, log_notify_running, last_coll_log
    try:
        servicemode = False
        # Establish SSH connection
        log_error_lines=[]
        ssh = paramiko.SSHClient()
        ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        servicename = service['name']
        ssh.connect(
            hostname=server['ip'],
            username=service['username'],
            password=service['password'],
            timeout=5
        )
        loglen = service.get('loglen') or 50
        
        # Determine command based on OS type
        if service.get('ostyp', '').lower() == 'windows':
            # Use PowerShell to read last loglen lines
            if logfile_path:
                if "*" in logfile_path:
                    # Handle wildcard case → pick latest matching file
                    command = (
                        f'powershell -Command "'
                        f'$file = Get-ChildItem -Path \'{logfile_path}\' | Sort-Object LastWriteTime -Descending | Select-Object -First 1; '
                        f'if ($file) {{ Get-Content -Path $file.FullName -Tail {loglen} }}"'
                    )
                else:
                    # Direct file case
                    command = f'powershell -Command "Get-Content -Path \'{logfile_path}\' -Tail {loglen}"'
                stdin, stdout, stderr = ssh.exec_command(command) 
            else: # when it is a Widnows service and no logpath given
                return ""
        else:
            if service.get('ptyp', '') == 'R' and not logfile_path:
                return "" #empty port / service
            if service.get('ostyp', '').lower() == 'linux' and not logfile_path:
                command = f"echo '{service['password']}' | sudo -S journalctl -u {service['name']} --no-pager -n {loglen}"
                servicemode = True
                stdin, stdout, stderr = ssh.exec_command(command, get_pty=True)
            else:# Linux tail
                if "*" in logfile_path:
                    # Wildcard → pick latest file, but show error if none match
                    command = (
                        f"sh -c \"file=$(ls -1t {logfile_path} | head -n 1); "
                        f"if [ -n \\\"$file\\\" ]; then tail -n {loglen} \\\"$file\\\"; "
                        f"else echo 'No files matched pattern: {logfile_path}' >&2; fi\""
                    )
                else:
                    # Exact filename
                    command = f"tail -n {loglen} {logfile_path}"
                stdin, stdout, stderr = ssh.exec_command(command)   
        
        output = stdout.read().decode()
        error = stderr.read().decode().strip()
        log_lines = output.splitlines()
        #print (log_lines)
        ssh.close()
        if servicemode:
            # Handle sudo noise
            if error.startswith("[sudo] password for") and output:
                error = ""
        
        if error:
            return f"Log read Error: {error}"
        # elif "No entries" in output or "not found" in output:
            # return "Service Log: Not Found"
        
        # Check for errors or exceptions in the logfile
        for line in log_lines:
            line = line.strip()
            lower_line = line.lower()
            if ("error" in lower_line or "exception" in lower_line) and not lower_line.startswith("at com."):
                # Skip if line matches any ignore pattern
                if any(pattern in lower_line for pattern in ignore_patterns):
                    continue
                log_error_lines.append(line)
        
        if log_error_lines:
            newlasterr = log_error_lines[-1].strip()
            
            # LOG EMAIL logic
            if service.get('critical', False) and email_notify_running and log_notify_running:
                oldlasterr = ''
                if servicename in last_coll_log:
                    oldlasterr = last_coll_log[servicename]
                
                #reversed_lines = log_error_lines[::-1] # Possible upgrade
                # Collect the logs after the old log error to send mail notify
                if oldlasterr in log_error_lines:
                    index = log_error_lines.index(oldlasterr)
                    lat_log_error_lines = log_error_lines[index + 1:]
                else:
                    lat_log_error_lines = log_error_lines
                    
                if lat_log_error_lines:
                    #send_email_background(f"{service['name']} LOG ERROR({len(lat_log_error_lines)})",f"{log_lines}")
                    formatted_errors = "<br>".join(line for line in lat_log_error_lines)
                    coll_error_lines.append(f"<b><u>{service['name']} - {len(lat_log_error_lines)} NEW / {len(log_error_lines)} TOTAL errors in last {loglen} lines:</u></b> <br> {formatted_errors}")
                    
                if servicename in last_coll_log:
                    last_coll_log[servicename] = newlasterr
                
            return f"Log Errors({len(log_error_lines)}) in last {loglen} lines -> {newlasterr}"
        else:
            return f"No Log Errors in last {loglen} lines."
    except Exception as e:
        return f"Log Read Error: {str(e)}"

# Refresh services
def refresh_services():
    # Change refresh button to text
    btn_refresh.pack_forget()
    lbl_last_refresh.config(text=f"Refreshing...")
    
    # Loop through all rows in the Treeview
    for row_id in tree.get_children():
        # Update the 'Status' column to an empty string
        tree.set(row_id, column="Status", value="..refreshing..")

    def refresh_and_restore():
        if servers:
            start_monitor_services()
        else:
            update_last_refresh_time()
            lbl_last_refresh.pack_forget()
            btn_refresh.pack(side="left", padx=5)
            lbl_last_refresh.pack(side="left", padx=10, pady=5)

    # Run refresh in a thread
    refresh_and_restore()
    
def on_auto_refresh_toggle():
    global auto_refresh_thread, auto_refresh_running, auto_recover_running, email_notify_running, log_notify_running
    is_on = auto_refresh_var.get()
    if is_on:
        # Hide manual buttons
        btn_start.pack_forget()
        btn_stop.pack_forget()
        btn_download.pack_forget()
        btn_stopall.pack_forget()
        btn_health.pack_forget()
        chk_reorder.pack_forget()
        lbl_auto_banner.pack(side="right", padx=5, pady=5)
        chk_auto_start.config(state="normal")
        chk_email.config(state="normal")
        interval_dropdown.config(state="disabled")
        tree.selection_remove(tree.selection())
        lbl_auto_banner.config(text=f". . . running MONITOR mode every {refresh_interval_var.get()} min...")
        
        # Start thread if not already running
        if not auto_refresh_running:
            auto_refresh_running = True
            auto_refresh_thread = threading.Thread(target=auto_refresh_loop, daemon=True)
            auto_refresh_thread.start()
            
    else:
        # Show manual buttons
        btn_start.pack(side="right", padx=5)
        btn_stop.pack(side="right", padx=5)
        tree.selection_remove(tree.selection())
        btn_download.pack(side="right", padx=5)
        btn_stopall.pack(side="right", padx=5)
        btn_health.pack(side="right", padx=5)
        chk_reorder.pack(side="right", padx=2, pady=2)
        lbl_last_refresh.pack(side="left", padx=10, pady=5)
        lbl_auto_banner.pack_forget()
        chk_auto_start.config(state="disabled")
        chk_email.config(state="disabled")
        chk_log_email.config(state="disabled")
        auto_start_var.set(False)
        email_var.set(False)
        log_var.set(False)
        interval_dropdown.config(state="readonly")
        last_str = last_refresh_time.strftime("%I:%M %p")
        lbl_last_refresh.config(text=f"Last refreshed on {last_str}")
        
        # Stop thread
        auto_refresh_running = False
        auto_recover_running = False
        email_notify_running = False
        log_notify_running = False

def update_auto_banner():
    mode = "MONITOR"
    if auto_start_var.get():
        mode += " + RECOVER*"
    if email_var.get():
        mode += " + EMAIL*"
    lbl_auto_banner.config(text=f". . . running {mode} mode every {refresh_interval_var.get()} min...")
    log_activity(f"PINGER running {mode} mode every {refresh_interval_var.get()} min.")
    # update_last_activity(f"PINGER running {mode} mode")

def on_auto_start_toggle():
    global auto_recover_running
    update_auto_banner()
    if auto_start_var.get():
        auto_recover_running = True
    else:
        auto_recover_running = False
    print(f"Auto Recover {auto_start_var.get()} yay {auto_recover_running}")

def on_email_toggle():
    global email_notify_running
    update_auto_banner()
    if email_var.get():
        email_notify_running = True
        chk_log_email.config(state="normal")
    else:
        email_notify_running = False
        log_var.set(False)
        chk_log_email.config(state="disabled")
    print(f"Auto Email {email_notify_running}")
    
def on_log_email_toggle():
    global log_notify_running
    if log_var.get():
        log_notify_running = True
    else:
        log_notify_running = False
    print(f"Auto LOG Email {log_notify_running}")

def auto_refresh_loop():
    refresh_interval = int(refresh_interval_var.get())*60

    while auto_refresh_running:
        print("Auto-refreshing...")

        # Simulate pressing the "Refresh All Servers" button
        btn_refresh.invoke()

        for i in range(refresh_interval):
            if not auto_refresh_running:
                print("Auto refresh stopped.")
                return
            time.sleep(1)  # Wait 1 second

        if auto_refresh_running:
            print("Next auto refresh in 10 minutes.")

#EMAIL CODE
def open_email_settings_modal():
    
    # Attempt to load existing settings
    existing = {}
    if os.path.exists("mail.enc"):
        try:
            with open("mail.enc", "rb") as f:
                data = fernet.decrypt(f.read()).decode()
                existing = json.loads(data)
        except Exception:
            existing = {}
    
    modal = tk.Toplevel(app)
    modal.title("Email Settings")
    modal.grab_set()  # Make it modal
    modal.transient(app)
    #modal.resizable(False, False)

    # Center on main window
    modal.update_idletasks()
    x = app.winfo_rootx() + app.winfo_width() // 2 - 200
    y = app.winfo_rooty() + app.winfo_height() // 2 - 150
    modal.geometry(f"500x230+{x}+{y}")

    # Variables, defaulting to existing or blank
    env       = tk.StringVar(value=existing.get("env",""))
    smtp      = tk.StringVar(value=existing.get("smtp",""))
    port      = tk.StringVar(value=existing.get("port","587"))
    sender    = tk.StringVar(value=existing.get("sender",""))
    pwd       = tk.StringVar(value=existing.get("password",""))
    recipients= tk.StringVar(value=existing.get("recipients",""))
    use_tls   = tk.BooleanVar(value=existing.get("use_tls", True))
    

    # Layout
    entries = [
        ("Environment Name*", env),
        ("SMTP Server*", smtp),
        ("SMTP Port*", port),
        ("Sender Email*", sender),
        ("Sender Password", pwd),
        ("Recipient Emails*", recipients)
    ]

    for i, (label, var) in enumerate(entries):
        ttk.Label(modal, text=label).grid(row=i, column=0, sticky="w", padx=10, pady=3)
        ttk.Entry(modal, textvariable=var, width=55, show="*" if "Password" in label else "").grid(row=i, column=1, padx=5, pady=3)

    ttk.Checkbutton(modal, text="Use TLS", variable=use_tls).grid(row=6, column=1, sticky="w", padx=5)
    
    def is_valid_email(email):
        # Basic email pattern
        pattern = r"^[\w\.-]+@[\w\.-]+\.\w+$"
        return re.match(pattern, email)
    
    def save_email_settings():
        # Get all values
        env_val = env.get().strip()
        smtp_val = smtp.get().strip()
        port_val = port.get().strip()
        sender_val = sender.get().strip()
        pwd_val = pwd.get()
        recipients_val = recipients.get().strip()
        use_tls_val = use_tls.get()

        # Validate required fields
        if not env_val or not smtp_val or not sender_val or not recipients_val:
            messagebox.showerror("Validation Error", "Please fill all required fields marked mandatory.")
            return

        # Validate recipients email list
        recipient_list = [r.strip() for r in recipients_val.split(",") if r.strip()]
        if not recipient_list:
            messagebox.showerror("Validation Error", "Please enter at least one valid recipient email.")
            return

        for email in recipient_list:
            if not is_valid_email(email):
                messagebox.showerror("Validation Error", f"Invalid email format: {email}")
                return

        # Prepare data
        data = {
            "env": env_val,
            "smtp": smtp_val,
            "port": port_val,
            "sender": sender_val,
            "password": pwd_val,
            "recipients": ", ".join(recipient_list),
            "use_tls": use_tls_val
        }

        # Encrypt and save
        encrypted = fernet.encrypt(json.dumps(data).encode())
        with open("mail.enc", "wb") as f:
            f.write(encrypted)

        messagebox.showinfo("Saved", "Email settings saved successfully.")
        modal.destroy()
        
    ttk.Button(modal, text="Save", command=save_email_settings).grid(row=7, column=1, sticky="e", pady=10, padx=5)

def open_actions_modal():
    global servers, only_needed_var
    modal = tk.Toplevel(app)
    modal.title("Actions")
    modal.grab_set()
    modal.transient(app)

    modal.update_idletasks()
    x = app.winfo_rootx() + app.winfo_width() // 2 - 200
    y = app.winfo_rooty() + app.winfo_height() // 2 - 150
    modal.geometry(f"400x240+{x}+{y}")

    # -----------------------------
    # UI COMPONENTS
    # -----------------------------

    ttk.Label(modal, text="Choose action & order to execute: ").pack(pady=(15, 10))

    def needed_txt_change(needed_action):
        if needed_action == "start":
            chk_only_needed.config(text="Start only Dead Services (In current Refresh state)")
        elif needed_action == "stop":
            chk_only_needed.config(text="Stop only Alive Services (In current Refresh state)")
        else:
            print("INVALID NEEDED ACTION")

    choice_action = tk.StringVar()

    radio_frame = ttk.Frame(modal)
    radio_frame.pack()

    rbstart = ttk.Radiobutton(
        radio_frame,
        text="START All Services",
        variable=choice_action,
        value="start",
        command=lambda: needed_txt_change("start")
    )

    rbstop = ttk.Radiobutton(
        radio_frame,
        text="STOP All Services",
        variable=choice_action,
        value="stop",
        command=lambda: needed_txt_change("stop")
    )

    rbstart.grid(row=0, column=0, padx=5, pady=3, sticky="w")
    rbstop.grid(row=0, column=1, padx=5, pady=3, sticky="w")

    choice_order = tk.StringVar()

    radio_frame2 = ttk.Frame(modal)
    radio_frame2.pack()

    rb1 = ttk.Radiobutton(radio_frame2, text="Top to Bottom", variable=choice_order, value="top")
    rb2 = ttk.Radiobutton(radio_frame2, text="Bottom to Top", variable=choice_order, value="bottom")

    rb1.grid(row=0, column=0, padx=10, sticky="w")
    rb2.grid(row=0, column=1, padx=10, sticky="w")

    # Text field
    ttk.Label(modal, text="Enter 'confirm' to proceed:").pack(pady=(15, 5))
    text_entry = ttk.Entry(modal, width=40)
    text_entry.pack(pady=(0, 10))

    chk_only_needed = ttk.Checkbutton(
        modal,
        text="Stop only Alive Services (In current Refresh state)",
        variable=only_needed_var
    )
    chk_only_needed.pack(padx=2, pady=2)

    # Default selection
    rbstop.invoke()
    rb2.invoke()
    # -----------------------------
    # OK Button Validation
    # -----------------------------
    def on_ok():
        selectedaction = choice_action.get()
        selectedorder = choice_order.get()
        txt = text_entry.get().strip()
        action_on_needed = only_needed_var.get()
        print(selectedorder)

        if not selectedaction and not selectedorder:
            messagebox.showerror("Error", "Please select action & order.")
            return

        if txt.lower() != "confirm":
            messagebox.showerror("Error", "Type 'confirm' in the text box to continue.")
            return

        if selectedaction and selectedorder:            
            modal.destroy()  # Close modal
            # SUCCESS → You can return these values or close modal
            print("Selected:", selectedaction)
            print("Onlyneeded:", action_on_needed)

            def worker():
                try:
                    tree.selection_remove(tree.selection())
                    rows = tree.get_children()
                    if selectedorder == "bottom":
                        rows = reversed(rows)
                    for item in rows:
                        ip = tree.set(item, "#1")
                        service_name = tree.set(item, "#2")
                        if action_on_needed:
                            status_txt = tree.set(item, "#4")
                            print(status_txt)
                            if selectedaction == "start" and status_txt.startswith("Alive"):
                                continue
                            elif selectedaction == "stop" and status_txt.startswith("Dead"):
                                continue
                            else:
                                print("OK for action")
                                
                        for server in servers:
                            if server['ip'] == ip:
                                for service in server['services']:
                                    if service['name'] == service_name:
                                        execute_remote_service_action(server, service, selectedaction)
                                        break
                finally:
                    thread_limiter.release()   # release slot no matter what happens

            threading.Thread(target=worker, daemon=True).start()

    btn_frame = ttk.Frame(modal)
    btn_frame.pack(pady=10)

    ttk.Button(btn_frame, text="OK", command=on_ok).grid(row=0, column=0, padx=10)
    ttk.Button(btn_frame, text="Cancel", command=modal.destroy).grid(row=0, column=1, padx=10)

# EMAIL sending Function using SMTP
def send_email_notification(subject, body):
    global pinger_ver, refresh_interval_var
    try:
        # Load and decrypt email settings
        with open("mail.enc", "rb") as f:
            decrypted = fernet.decrypt(f.read()).decode()
            settings = json.loads(decrypted)
        
        env_name = settings["env"]
        smtp_server = settings["smtp"]
        smtp_port = int(settings.get("port", 587))
        sender = settings["sender"]
        password = settings.get("password", "")
        recipients = [email.strip() for email in settings["recipients"].split(",") if email.strip()]
        use_tls = settings.get("use_tls", True)

        # Prepare email
        msg = EmailMessage()
        msg["Subject"] = "[Pinger] "+ env_name + " - " + subject
        msg["From"] = sender
        msg["To"] = ", ".join(recipients)
        msg.set_content(body)
        msg.add_alternative(f"""
            <html>
              <body style="font-family: Consolas;">
              </br>
                {body}
              </br></br></br>  
              Pinger {pinger_ver}</br>
              Running every {refresh_interval_var.get()} min </br>
              {env_name}
              </body>
            </html>
            """, subtype="html")
        # Send email
        with smtplib.SMTP(smtp_server, smtp_port, timeout=10) as server:
            if use_tls:
                server.starttls()

            if password.strip():
                server.login(sender, password)  # Use auth only if password is provided

            server.send_message(msg)

        print("Email sent successfully.")
        return True

    except Exception as e:
        print("Email sending failed:", str(e))
        update_last_activity(f"EMAIL ERR: {str(e)}")
        return False

def send_email_background(subject, body):
    threading.Thread(target=send_email_notification, args=(subject, body)).start()

def save_ignore_patterns(patterns, file_path=IGNORE_FILE):
    with open(file_path, "w") as f:
        for p in patterns:
            f.write(p + "\n")
    log_activity("UPDATED LOG Errors Ignore Keywords")
    update_last_activity("UPDATED LOG Errors Ignore Keywords")
            
def open_log_ignore_modal():
    global ignore_patterns
    ignore_patterns = load_ignore_patterns()

    modal = tk.Toplevel(app)
    modal.title("Log Errors - Ignore Keywords")
    modal.grab_set()
    modal.transient(app)

    # Center
    modal.update_idletasks()
    x = app.winfo_rootx() + app.winfo_width() // 2 - 250
    y = app.winfo_rooty() + app.winfo_height() // 2 - 300
    modal.geometry(f"500x570+{x}+{y}")
    
    # --- UI Components ---
    entry_frame = tk.Frame(modal)
    entry_frame.pack(pady=10, fill="x")

    entry = ttk.Entry(entry_frame, font=("Consolas", 10))
    entry.pack(side="left", fill="x", expand=True, padx=(10, 5))

    def add_pattern():
        val = entry.get().strip().lower()
        if val and val not in ignore_patterns:
            ignore_patterns.append(val)
            entry.delete(0, "end")
            refresh_list()
            save_ignore_patterns(ignore_patterns)
        else:
            messagebox.showinfo("Info", "Already exists or empty!")

    add_btn = ttk.Button(entry_frame, text="Add", command=add_pattern)
    add_btn.pack(side="left", padx=(5, 10))

    # container for keyword tags
    list_frame = tk.Frame(modal)
    list_frame.pack(fill="both", expand=True, padx=10, pady=10)

    def remove_pattern(val):
        ignore_patterns.remove(val)
        refresh_list()
        save_ignore_patterns(ignore_patterns)

    def refresh_list():
        # Clear old
        for widget in list_frame.winfo_children():
            widget.destroy()

        # Render each keyword like a row with ❌
        for pat in ignore_patterns:
            row = tk.Frame(list_frame)
            row.pack(fill="x", pady=2)

            lbl = ttk.Label(row, font=("Consolas", 10), text=pat, anchor="w")
            lbl.pack(side="left", fill="x", expand=True)

            btn = ttk.Button(row, text="❌", command=lambda v=pat: remove_pattern(v))
            btn.pack(side="right")

    refresh_list()

def open_sett_modal():
    modal = tk.Toplevel(app)
    modal.title("Settings - Pinger")
    modal.grab_set()
    modal.transient(app)

    modal.update_idletasks()
    x = app.winfo_rootx() + app.winfo_width() // 2 - 250
    y = app.winfo_rooty() + app.winfo_height() - 350
    modal.geometry(f"540x170+{x}+{y}")
    
    var_auto_mon = tk.BooleanVar(value=False)
    var_auto_strt = tk.BooleanVar(value=False)
    var_auto_recover = tk.BooleanVar(value=False)
    var_auto_email = tk.BooleanVar(value=False)
    var_auto_log_email = tk.BooleanVar(value=False)
    auto_refresh_interval_var = tk.StringVar(value="30")  

    entry_frame = tk.Frame(modal)
    entry_frame.pack(pady=10, fill="x")
    
    chk_auto_windows = tk.Checkbutton(
        entry_frame,
        text="Automatically start Pinger when Windows Starts, with below settings:"
    )
    chk_auto_windows.pack(side="left", padx=2, pady=2)
    
    mid_frame = tk.Frame(modal)
    mid_frame.pack(fill="x", padx=25) 
    
    chk_auto_strt = tk.Checkbutton(
        mid_frame,
        text="Auto Start all critical* services",
        variable=var_auto_strt
    )
    chk_auto_strt.pack(side="left", padx=2)
    
    downer_frame = tk.Frame(modal)
    downer_frame.pack(fill="x", padx=25)  

    chk_auto_mon = tk.Checkbutton(
        downer_frame,
        text="Monitor every",
        variable=var_auto_mon,
        command=lambda: toggle_monitor()
    )
    chk_auto_mon.pack(side="left", padx=2, pady=2)

    auto_interval_dropdown = ttk.Combobox(
        downer_frame,
        textvariable=auto_refresh_interval_var,
        values=["1", "10", "15", "30", "60", "75", "90"],
        state="readonly",
        width=3
    )
    auto_interval_dropdown.pack(side="left", padx=(0,2))
    
    chk_auto_recover = tk.Checkbutton(
        downer_frame,
        text="Auto Recover*",
        variable=var_auto_recover
    )
    chk_auto_recover.pack(side="left", padx=2, pady=2)

    chk_auto_email = tk.Checkbutton(
        downer_frame,
        text="Email*",
        variable=var_auto_email,
        command=lambda: toggle_email()
    )
    chk_auto_email.pack(side="left", padx=2, pady=2)

    chk_auto_log_email = tk.Checkbutton(
        downer_frame,
        text="Log Mail*",
        variable=var_auto_log_email
    )
    chk_auto_log_email.pack(side="left", padx=2, pady=2)

    def toggle_monitor():
        if var_auto_mon.get():
            chk_auto_recover.configure(state="normal")
            chk_auto_email.configure(state="normal")
        else:
            chk_auto_recover.configure(state="disabled")
            chk_auto_email.configure(state="disabled")
            chk_auto_log_email.configure(state="disabled")
            var_auto_recover.set(False)
            var_auto_email.set(False)
            var_auto_log_email.set(False)

    def toggle_email():
        if var_auto_email.get():
            chk_auto_log_email.configure(state="normal")
        else:
            chk_auto_log_email.configure(state="disabled")
            var_auto_log_email.set(False)

    chk_auto_recover.configure(state="disabled")
    chk_auto_email.configure(state="disabled")
    chk_auto_log_email.configure(state="disabled")
    
    downlast_frame = tk.Frame(modal)
    downlast_frame.pack(fill="x",pady=(25,0), padx=25) 
    
    def save_settings():
        args = ""
        if var_auto_strt.get():
            args += " -s"
        if var_auto_mon.get():
            args += f" -m={auto_refresh_interval_var.get()}"
        if var_auto_recover.get():
            args += " -r"
        if var_auto_email.get():
            args += " -e"
        if var_auto_log_email.get():
            args += " -l"

        #create_startup_shortcut(args.strip())
        messagebox.showinfo("Settings", "Startup shortcut created with arguments:\n" + args)

    btn_auto_sett_save = ttk.Button(
        downlast_frame,
        text="Save",
        command=save_settings
    )
    btn_auto_sett_save.pack(side="right", padx=0)

def treeview_sort_column(tv, col, reverse):
    # Get current values and sort
    try:
        l = [(tv.set(k, col), k) for k in tv.get_children("")]
        l.sort(key=lambda t: float(t[0]) if t[0].replace('.', '', 1).isdigit() else t[0].lower(), reverse=reverse)
    except Exception:
        l = [(tv.set(k, col), k) for k in tv.get_children("")]
        l.sort(reverse=reverse)

    # Rearrange rows
    for index, (val, k) in enumerate(l):
        tv.move(k, "", index)

    # Reverse sort next time
    tv.heading(col, command=lambda: treeview_sort_column(tv, col, not reverse))

#Autostart checkbox code
def toggle_autostart():
    if is_autostart_enabled():
        response = messagebox.askyesno(
            title="Disable AutoStart*",
            message="The AutoStart* Scheduled Task which starts all critical* services at startup, will be removed from this machine. \n\n"
            "Are you sure you want to DISABLE AutoStart*?"
        )
        if response:
            disable_autostart()
            auto_var.set(False) 
        else:
            auto_var.set(True) 
    else:
        response = messagebox.askyesno(
            title="Enable AutoStart*",
            message="AutoStart* enabling will perform the following: \n\n"
            f"1. Create a Scheduled Task which verifies status and auto-starts ALL CRITICAL*-only services, {delay_interval_var.get()} MINUTES after the start of this machine and sends an Email.  \n\n"
            "2. Shows the Pinger App UI after logon. \n\n"
            "Are you sure you want to ENABLE AutoStart*?"
        )
        if response:
            add_autostart()
            auto_var.set(True)
            delay_dropdown.config(state="disabled")
        else:
            auto_var.set(False)
            delay_dropdown.config(state="normal")
        
def add_autostart():
    global work_dir_as, bat_path, autoini_path, exe_name, shortcut_path, delay_interval_var

    # Contents of the batch file
    bat_contents = f"""@echo off
        cd /d "{work_dir_as}"
        start autostart_pinger.exe
        """
    delay_str = "00" + delay_interval_var.get() + ":00"
    autoini_contents = f"""[Settings]
delay_minutes = {delay_interval_var.get()}
"""
    try:
        # Build the /TR command with proper quotes
        #tr_cmd = f'cmd /c cd /d {work_dir} && {exe_path}'
        print (bat_path)
        # Full schtasks command
        schtasks_cmd = f'schtasks /Create /TN "{BACK_TASK_NAME}" /TR "{bat_path}" /SC ONSTART /F /RU SYSTEM /DELAY {delay_str}'
        print (schtasks_cmd)
        # Run as admin
        resu = ctypes.windll.shell32.ShellExecuteW(None, "runas", "cmd.exe", f"/c {schtasks_cmd}", None, 1)
        print (resu)
        print("AutoStart task created successfully.")
        
        # Write or overwrite the autostart bat file
        with open(bat_path, "w", encoding="utf-8") as f:
            f.write(bat_contents)
        
        with open(autoini_path, "w", encoding="utf-8") as f:
            f.write(autoini_contents)

        # Create shortcut in Windows Startup Apps folder
        shell = win32com.client.Dispatch("WScript.Shell")
        shortcut = shell.CreateShortCut(shortcut_path)
        shortcut.Targetpath = os.path.join(work_dir, exe_name)
        shortcut.WorkingDirectory = work_dir
        shortcut.IconLocation = work_dir
        shortcut.save()

        update_last_activity("AutoStart* ENABLED")
        log_activity("AutoStart* ENABLED")
        messagebox.showinfo("Pinger AutoStart*","AutoStart* is ENABLED")

    except subprocess.CalledProcessError as e:
        print("Failed to create AutoStart task:", e)

def disable_autostart():
    global work_dir_as, bat_path, shortcut_path
    # Build command as a single string, not a list
    cmd = f'schtasks /Delete /TN "{BACK_TASK_NAME}" /F'

    # Run as admin using ShellExecuteW
    result = ctypes.windll.shell32.ShellExecuteW(
        None, "runas", "cmd.exe", f"/c {cmd}", None, 1
    )
    print(result)
    if os.path.exists(bat_path) or os.path.exists(shortcut_path):
        try:
            os.remove(bat_path)
            os.remove(autoini_path)
            print(f"Deleted batch file:\n{bat_path}")
            os.remove(shortcut_path)
            print(f"Startup shortcut removed: {shortcut_path}")
            update_last_activity("AutoStart* DISABLED")
            log_activity("AutoStart* DISABLED")
            messagebox.showinfo("Pinger AutoStart*","AutoStart* is DISABLED")
            delay_dropdown.config(state="normal")
        except Exception as e:
            print(f"Error deleting batch/shortcut file: {e}")

def is_autostart_enabled():
    global work_dir_as, bat_path
    #cmd = ["schtasks", "/Query", "/TN", BACK_TASK_NAME]
    #result = subprocess.run(cmd, shell=True, capture_output=True, text=True)
    #print (result)
    #return result.returncode == 0
    
    if os.path.exists(bat_path) or os.path.exists(shortcut_path):
        print(f"Batch file already exists at:\n{bat_path}")
        return True
    else:
        return False

# UI setup
app = tk.Tk()
app.title(f"Siemens CApS Pinger {pinger_ver}")
app.geometry("1000x600")

# Buttons frame
button_frame = ttk.Frame(app)
button_frame.pack(anchor="nw", pady=5, fill="x")

# Create a style
style = ttk.Style()
style.configure("Blue.TButton",
                background="#0078D7",  # Blue background
                foreground="black")    # White text

# App Name Label (left aligned)
app_name_font = font.Font(weight="bold", size=14)
app_side_font = font.Font(family="Consolas", weight="bold", size=10)
app_name_label = tk.Label(button_frame, text="Pinger", font=app_name_font, fg="darkblue")
app_name_label.pack(side="left", padx=10)

# Add Server Button
# btn_add_server = ttk.Button(button_frame, text="Edit Servers", command=create_editable_table)
# btn_add_server.pack(side="left", padx=5)

# Refresh Button
btn_refresh = ttk.Button(button_frame, text="Refresh Status", command=refresh_services)
btn_refresh.pack(side="left", padx=5)

# Label for last refresh time
lbl_last_refresh = tk.Label(button_frame, text="", font=("Arial", 8), fg="darkblue")
lbl_last_refresh.pack(side="left", padx=10, pady=5)

lbl_action_run = tk.Label(button_frame, text="Running Action...", font=("Arial", 8), fg="darkblue")

# Restart Service button
btn_start = ttk.Button(
    button_frame,
    text="Start Service",
    command=lambda: start_selected_service(),
    state="disabled"  # Initially disabled
)
btn_start.pack(side="right", padx=5)

# Restart Service button
btn_stop = ttk.Button(
    button_frame,
    text="Stop Service",
    command=lambda: stop_selected_service(),
    state="disabled"  # Initially disabled
)
btn_stop.pack(side="right", padx=5)

# Download Logfile button
btn_download = ttk.Button(
    button_frame,
    text="View Logfile (last 50 lines)",
    command=lambda: download_selected_logfile(),
    state="disabled"  # Initially disabled
)
btn_download.pack(side="right", padx=5)

btn_stopall = ttk.Button(
    button_frame,
    text="Actions",
    command=open_actions_modal,
    width=8
)
btn_stopall.pack(side="right", padx=5)

btn_health = ttk.Button(
    button_frame,
    text="Health",
    command=check_health_window_runnable,
    width=7
)
btn_health.pack(side="right", padx=5)

btn_ordrcan = ttk.Button(
    button_frame,
    text="Cancel",
    command=cancel_new_order,
    width=6,
    style="Blue.TButton"  # Assign the style
)
#btn_ordrcan.pack(side="right", padx=5)

btn_ordrch = ttk.Button(
    button_frame,
    text="Save New Order",
    command=save_new_order,
    style="Blue.TButton"  # Assign the style
)
#btn_ordrch.pack(side="right", padx=5)

reorder_var = tk.BooleanVar(value=False)
only_needed_var = tk.BooleanVar(value=True)
chk_reorder = ttk.Checkbutton(
    button_frame,
    text="Reorder",
    variable=reorder_var
)
chk_reorder.pack(side="right", padx=2, pady=2)

lbl_auto_banner = tk.Label(button_frame, text="...running Auto MONITOR mode..", font=app_side_font, fg="darkblue")

# Scrollable Treeview Frame (Better layout)
tree_frame = tk.Frame(app)
tree_frame.pack(fill="both", expand=True, padx=10, pady=10)


# Create vertical scrollbar
tree_scrollbar_y = tk.Scrollbar(tree_frame)
tree_scrollbar_y.pack(side="right", fill="y")

# Treeview setup
tree = ttk.Treeview(
    tree_frame,
    selectmode="browse",
    columns=("IP", "Service", "Port", "Status"),
    show="headings",
    yscrollcommand=tree_scrollbar_y.set
)

# Sorting DISABLED as, Reorder came into picture
#tree.heading("IP", text="IP", command=lambda: treeview_sort_column(tree, "IP", False))
#tree.heading("Service", text="Service Alias", command=lambda: treeview_sort_column(tree, "Service", False))
#tree.heading("Port", text="Port/Service", command=lambda: treeview_sort_column(tree, "Port", False))
#tree.heading("Status", text="Status", command=lambda: treeview_sort_column(tree, "Status", False))

tree.heading("IP", text="IP")
tree.heading("Service", text="Service Alias")
tree.heading("Port", text="Port/Service")
tree.heading("Status", text="Status")

tree.column("IP", width=120, anchor="center", stretch=False)
tree.column("Service", width=220, anchor="center", stretch=False)
tree.column("Port", width=170, anchor="center", stretch=False)
tree.column("Status", width=400, anchor="w", stretch=True)

# Scrollbar linking
tree_scrollbar_y.config(command=tree.yview)

# Pack Treeview
tree.pack(fill="both", expand=True)

#enable buttons on selecting a row
tree.bind("<<TreeviewSelect>>", on_selection_change)

# Optional: tag for red text
tree.tag_configure("dead_critical_status", foreground="red")
tree.tag_configure("dead_status", foreground="darkgray")
tree.tag_configure("run_status", foreground="darkblue")

def show_context_menu(event):
    # Check if an item was clicked
    row_id = tree.identify_row(event.y)
    context_menu = tk.Menu(app, tearoff=0)

    if row_id:
        tree.selection_set(row_id)
        selected_item = tree.item(row_id)
        service_alias = selected_item['values'][1]
        service_ip = selected_item['values'][0]
        service_port = str(selected_item['values'][2])
        is_port = service_port.replace(',', '').isdigit()
        print(f"{selected_item['values'][1]}")
        context_menu.add_command(
            label="Edit Service",
            command=lambda alias=service_alias: open_server_modal("edit", service_alias, service_ip)
        )
        context_menu.add_command(
            label=f"Add New Service of {service_ip}",
            command=lambda alias=service_alias: open_server_modal("addplus", service_alias, "")
        )
        context_menu.add_command(
            label=f"Remove Service {service_alias}",
            command=lambda: confirm_remove_service(service_ip, service_alias)
        )
        context_menu.add_separator()
        context_menu.add_command(
            label="View Logfile (last 50 lines)",
            command=lambda: download_selected_logfile()
        )
        context_menu.add_command(
            label="Log Errors Ignore Keywords",
            command=open_log_ignore_modal
        )
        if is_port:
            context_menu.add_command(
                label=f"Force Kill Port(s) {service_port}",
                command=lambda: confirm_kill_port(service_port, service_alias)
            )
        context_menu.add_separator()
        context_menu.add_command(
            label="Add New Service",
            command=lambda: open_server_modal("add", "", "")
        )
        context_menu.add_command(
            label="Refresh Status",
            command=refresh_services
        )
    else:
        context_menu.add_command(
            label="Add New Service",
            command=lambda: open_server_modal("add", "", "")
        )
        context_menu.add_command(
            label="Refresh Status",
            command=refresh_services
        )
    
    context_menu.tk_popup(event.x_root, event.y_root)

def on_right_click(event):
    if is_refreshing:
        messagebox.showinfo("Action Disabled", "Right-click is disabled. Wait for REFRESH to complete.")
    elif auto_refresh_running:
        messagebox.showinfo("Action Disabled", "Right-click is disabled while MONITOR mode is running.")
    else:
        # Normal right-click behavior
        show_context_menu(event)

# Global drag variable
_drag_data = {"item": None}

def on_tree_click(event):
    item = tree.identify_row(event.y)
    if item:
        _drag_data["item"] = item

def on_tree_drag(event):
    global auto_refresh_running, is_refreshing
    if reorder_var.get() and not auto_refresh_running and not is_refreshing:
        item = _drag_data.get("item")
        if not item:
            return

        target = tree.identify_row(event.y)
        if target and target != item:
            tree.move(item, tree.parent(target), tree.index(target))
            btn_ordrcan.pack(side="right", padx=5)
            btn_ordrch.pack(side="right", padx=5)
            chk_reorder.pack_forget()
            btn_refresh.config(state="disabled")
            chk_auto_refresh.config(state="disabled")
    #else:
        #messagebox.showinfo("Action Disabled", "Service Reorder is disabled while REFRESH or MONITOR is running.")

def on_tree_release(event):
    _drag_data["item"] = None

tree.bind("<ButtonPress-1>", on_tree_click)
tree.bind("<B1-Motion>", on_tree_drag)
tree.bind("<ButtonRelease-1>", on_tree_release)
tree.bind("<Button-3>", on_right_click)

def confirm_remove_service(ip, service_name):
    response = messagebox.askyesno(
        title="Confirm Remove",
        message=f"Are you sure you want to remove service '{service_name}' from IP '{ip}'?"
    )
    if response:
        remove_service(ip, service_name)
        messagebox.showinfo("Removed", f"Service '{service_name}' removed from {ip}.")
        update_last_activity(f"Service '{service_name}' REMOVED from {ip}.")
    else:
        messagebox.showinfo("Cancelled", "Service removal cancelled.")

def confirm_kill_port(service_port, service_alias):
    response = messagebox.askyesno(
        title="Confirm Force Kill",
        message=f"Are you sure you want to Force Kill Port(s) '{service_port}' of '{service_alias}'?"
    )
    if response:
        server, service = get_selected_service()
        run_service_action_in_thread(server, service, "kill")

# def on_tree_click(event):
    # item = tree.identify_row(event.y)
    # if item in tree.selection():
        # tree.selection_remove(item)
    # else:
        # tree.selection_set(item)

# tree.bind("<Button-1>", on_tree_click)

down_frame = ttk.Frame(app)
down_frame.pack(anchor="nw", pady=5, fill="x")

auto_refresh_var = tk.BooleanVar(value=False)
auto_start_var = tk.BooleanVar(value=False)
email_var = tk.BooleanVar(value=False)
log_var = tk.BooleanVar(value=False)

chk_auto_refresh = ttk.Checkbutton(
    down_frame,
    text="Monitor every",
    variable=auto_refresh_var,
    command=on_auto_refresh_toggle
)
chk_auto_refresh.pack(side="left", padx=2, pady=2)

# Create a StringVar to hold the selected interval
auto_refresh_interval_var = tk.StringVar(value="30")
refresh_interval_var = tk.StringVar(value="30")

# Dropdown (Combobox) next to Monitor Mode checkbox
interval_dropdown = ttk.Combobox(
    down_frame,  # or your frame
    textvariable=refresh_interval_var,
    values=["1", "10", "15", "30", "60", "75", "90"],
    state="readonly",
    width=3
)
interval_dropdown.pack(side="left", padx=(0,2))

# Label for last performed activity
# lbl_min = tk.Label(down_frame, text=" min", font=("Arial", 8))
# lbl_min.pack(side="left", padx=2)

chk_auto_start = ttk.Checkbutton(
    down_frame,
    text="Auto Recover*",
    variable=auto_start_var,
    state="disabled",
    command=on_auto_start_toggle
)
chk_auto_start.pack(side="left", padx=2)

chk_email = ttk.Checkbutton(
    down_frame,
    text="Service Mail*",
    variable=email_var,
    state="disabled",
    command=on_email_toggle
)
chk_email.pack(side="left", padx=2)

chk_log_email = ttk.Checkbutton(
    down_frame,
    text="Log Mail*",
    variable=log_var,
    state="disabled",
    command=on_log_email_toggle
)
chk_log_email.pack(side="left", padx=2)

btn_mail_settings = ttk.Button(
    down_frame,
    text="Settings",
    command=open_email_settings_modal,
    width=8
)
btn_mail_settings.pack(side="left", padx=0)

btn_windows = ttk.Button(
    down_frame,
    text="Auto",
    command=open_sett_modal,
    width=6
)
#btn_windows.pack(side="left", padx=5)
autosteb = False
if is_autostart_enabled():
    auto_var = tk.BooleanVar(value=True)
    autosteb = True
else:
    auto_var = tk.BooleanVar(value=False)
chk_autos = ttk.Checkbutton(
    down_frame,
    text="AutoStart* w/ delay",
    variable=auto_var,
    command=toggle_autostart
)
if os.path.exists(as_exe_path): #enable Autostart only if exe found
    chk_autos.pack(side="left", padx=5)

if autosteb:
    config = configparser.ConfigParser()
    config.read(autoini_path)
    delay_str = config.get('Settings', 'delay_minutes')
    delay_minutes = int(delay_str)
    delay_interval_var = tk.StringVar(value=delay_str)
else:
    delay_interval_var = tk.StringVar(value="15")
# Dropdown (Combobox) next to Autostart checkbox
delay_dropdown = ttk.Combobox(
    down_frame,  # or your frame
    textvariable=delay_interval_var,
    values=["05", "10", "15", "20", "25", "30", "35","40", "45","50", "55", "60"],
    width=3
)
if os.path.exists(as_exe_path): #enable Autostart only if exe found
    delay_dropdown.pack(side="left", padx=(0,2))
if autosteb:
    delay_dropdown.config(state="disabled")

btn_activity = ttk.Button(
    down_frame,
    text="All activity",
    command=open_activity
)
btn_activity.pack(side="right", padx=5)

# Label for last performed activity
lbl_last_activity = tk.Label(down_frame, text="TIP: Right-click above area to Add New Service", font=("Arial", 8), fg="slategray")
lbl_last_activity.pack(side="right", padx=5)

# Initialize data
servers = load_servers()
update_table(servers)
update_last_refresh_time()
log_activity(f"PINGER start")
print(work_dir)
print(exe_name)
print(shortcut_path)

if servers:
    btn_refresh.pack_forget()
    lbl_last_refresh.config(text=f"Refreshing...")
    # Loop through all rows in the Treeview
    for row_id in tree.get_children():
        # Update the 'Status' column to an empty string
        tree.set(row_id, column="Status", value="..refreshing..")
    threading.Thread(target=monitor_services).start()
    #auto_refresh_var.set(1)
    #on_auto_refresh_toggle()
else:
    messagebox.showinfo("Welcome", "No servers found. Please add a new server to start monitoring.")

# def on_app_close():
    # global auto_refresh_running
    # auto_refresh_running = False
    # app.destroy()

app.mainloop()


# app.protocol("WM_DELETE_WINDOW", on_app_close)

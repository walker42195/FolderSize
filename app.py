# Skriven av Petter Sandgren och AI 2025-11-01
# Webbläsarbaserad version av FolderSize applikationen

import os
import json
import pandas as pd
import matplotlib
matplotlib.use('Agg')  # Backend för att spara bilder utan GUI
import matplotlib.pyplot as plt
import base64
from io import BytesIO, StringIO
from flask import Flask, render_template, request, jsonify, send_file, Response
import threading
import time
from datetime import datetime

app = Flask(__name__)

WARNING_SIZE = 1 * 1024**3  # 1 GB

# Global variabel för att lagra mappdata
folder_cache = {}
scan_progress = {"status": "idle", "current_path": "", "progress": 0}

def get_folder_info(path):
    """Beräkna mappstorlek och antal filer"""
    total_size = 0
    file_count = 0
    try:
        for root, dirs, files in os.walk(path, topdown=True):
            for f in files:
                try:
                    fp = os.path.join(root, f)
                    if os.path.exists(fp):
                        total_size += os.path.getsize(fp)
                        file_count += 1
                except (OSError, UnicodeError, PermissionError) as e:
                    print(f"Kunde inte läsa fil {f}: {e}")
                    continue
    except (OSError, UnicodeError, PermissionError) as e:
        print(f"Kunde inte läsa mapp {path}: {e}")
    return total_size, file_count

def sizeof_fmt(num, suffix="B"):
    """Formatera bytes till läsbar storlek"""
    for unit in ["", "K", "M", "G", "T"]:
        if abs(num) < 1024.0:
            return f"{num:3.1f} {unit}{suffix}"
        num /= 1024.0
    return f"{num:.1f} P{suffix}"

def scan_folder_recursive(path, max_depth=3, current_depth=0):
    """Skanna mapp rekursivt och returnera träd-struktur"""
    global scan_progress
    
    scan_progress["current_path"] = path
    
    if current_depth > max_depth:
        return None
    
    try:
        folder_size, file_count = get_folder_info(path)
        
        folder_info = {
            "name": os.path.basename(path) or path,
            "path": path,
            "size": folder_size,
            "size_formatted": sizeof_fmt(folder_size),
            "file_count": file_count,
            "is_warning": folder_size >= WARNING_SIZE,
            "children": [],
            "is_folder": True
        }
        
        # Lägg till undermappar
        try:
            entries = sorted(os.listdir(path), key=str.lower)
            for entry in entries:
                full_path = os.path.join(path, entry)
                if os.path.isdir(full_path):
                    child_info = {
                        "name": entry,
                        "path": full_path,
                        "size": 0,
                        "size_formatted": "Inte beräknad",
                        "file_count": 0,
                        "is_warning": False,
                        "children": [],
                        "is_folder": True,
                        "lazy_load": True  # Markera för lazy loading
                    }
                    folder_info["children"].append(child_info)
                else:
                    # Lägg till filer
                    try:
                        file_size = os.path.getsize(full_path)
                        file_info = {
                            "name": entry,
                            "path": full_path,
                            "size": file_size,
                            "size_formatted": sizeof_fmt(file_size),
                            "file_count": 1,
                            "is_warning": file_size >= WARNING_SIZE,
                            "children": [],
                            "is_folder": False
                        }
                        folder_info["children"].append(file_info)
                    except (OSError, PermissionError):
                        file_info = {
                            "name": entry,
                            "path": full_path,
                            "size": 0,
                            "size_formatted": "Åtkomst nekad",
                            "file_count": 0,
                            "is_warning": False,
                            "children": [],
                            "is_folder": False
                        }
                        folder_info["children"].append(file_info)
        
        except (OSError, PermissionError, UnicodeError) as e:
            print(f"Kunde inte läsa innehåll i {path}: {e}")
        
        return folder_info
        
    except Exception as e:
        print(f"Fel vid skanning av {path}: {e}")
        return None

@app.route('/')
def index():
    """Huvudsida"""
    return render_template('index.html')

@app.route('/api/drives')
def get_drives():
    """Hämta tillgängliga enheter (Windows)"""
    drives = []
    if os.name == 'nt':  # Windows
        import string
        for letter in string.ascii_uppercase:
            drive = f"{letter}:\\"
            if os.path.exists(drive):
                try:
                    # Försök få enhetsinformation
                    total, used, free = os.statvfs(drive) if hasattr(os, 'statvfs') else (0, 0, 0)
                    drives.append({
                        "path": drive,
                        "name": f"Enhet {letter}:",
                        "type": "drive"
                    })
                except:
                    drives.append({
                        "path": drive,
                        "name": f"Enhet {letter}:",
                        "type": "drive"
                    })
    else:  # Unix/Linux
        drives.append({
            "path": "/",
            "name": "Root",
            "type": "drive"
        })
        # Lägg till vanliga mount points
        for mount in ["/home", "/usr", "/var", "/tmp"]:
            if os.path.exists(mount):
                drives.append({
                    "path": mount,
                    "name": mount,
                    "type": "folder"
                })
    
    return jsonify(drives)

@app.route('/api/scan', methods=['POST'])
def start_scan():
    """Starta skanning av vald mapp"""
    global scan_progress, folder_cache
    
    data = request.get_json()
    path = data.get('path', '')
    
    if not os.path.exists(path):
        return jsonify({"error": "Sökvägen finns inte"}), 400
    
    # Återställ progress
    scan_progress = {"status": "scanning", "current_path": path, "progress": 0}
    
    # Starta skanning i bakgrunden
    def scan_task():
        global scan_progress, folder_cache
        try:
            result = scan_folder_recursive(path, max_depth=1)  # Bara första nivån först
            folder_cache[path] = result
            scan_progress["status"] = "completed"
        except Exception as e:
            scan_progress["status"] = "error"
            scan_progress["error"] = str(e)
    
    thread = threading.Thread(target=scan_task)
    thread.daemon = True
    thread.start()
    
    return jsonify({"message": "Skanning startad"})

@app.route('/api/progress')
def get_progress():
    """Hämta skannings-progress"""
    return jsonify(scan_progress)

@app.route('/api/folder/<path:folder_path>')
def get_folder_data(folder_path):
    """Hämta data för specifik mapp"""
    if folder_path in folder_cache:
        return jsonify(folder_cache[folder_path])
    
    # Om inte cached, skanna mappen
    if os.path.exists(folder_path):
        result = scan_folder_recursive(folder_path, max_depth=1)
        if result:
            folder_cache[folder_path] = result
            return jsonify(result)
    
    return jsonify({"error": "Mappen kunde inte läsas"}), 404

@app.route('/api/expand', methods=['POST'])
def expand_folder():
    """Expandera en mapp och beräkna storleker för barn"""
    data = request.get_json()
    path = data.get('path', '')
    
    if not os.path.exists(path):
        return jsonify({"error": "Sökvägen finns inte"}), 400
    
    try:
        # Läs mappens innehåll
        children = []
        entries = sorted(os.listdir(path), key=str.lower)
        
        for entry in entries:
            full_path = os.path.join(path, entry)
            
            if os.path.isdir(full_path):
                # Beräkna mappstorlek
                folder_size, file_count = get_folder_info(full_path)
                child_info = {
                    "name": entry,
                    "path": full_path,
                    "size": folder_size,
                    "size_formatted": sizeof_fmt(folder_size),
                    "file_count": file_count,
                    "is_warning": folder_size >= WARNING_SIZE,
                    "children": [],
                    "is_folder": True,
                    "has_children": len([x for x in os.listdir(full_path) if os.path.isdir(os.path.join(full_path, x))]) > 0
                }
                children.append(child_info)
            else:
                # Fil
                try:
                    file_size = os.path.getsize(full_path)
                    file_info = {
                        "name": entry,
                        "path": full_path,
                        "size": file_size,
                        "size_formatted": sizeof_fmt(file_size),
                        "file_count": 1,
                        "is_warning": file_size >= WARNING_SIZE,
                        "children": [],
                        "is_folder": False,
                        "has_children": False
                    }
                    children.append(file_info)
                except (OSError, PermissionError):
                    file_info = {
                        "name": entry,
                        "path": full_path,
                        "size": 0,
                        "size_formatted": "Åtkomst nekad",
                        "file_count": 0,
                        "is_warning": False,
                        "children": [],
                        "is_folder": False,
                        "has_children": False
                    }
                    children.append(file_info)
        
        return jsonify({"children": children})
        
    except Exception as e:
        return jsonify({"error": f"Kunde inte läsa mapp: {str(e)}"}), 500

@app.route('/api/export/csv', methods=['POST'])
def export_csv():
    """Exportera data som CSV"""
    data = request.get_json()
    folder_data = data.get('data', [])
    
    if not folder_data:
        return jsonify({"error": "Ingen data att exportera"}), 400
    
    # Konvertera till DataFrame
    df = pd.DataFrame(folder_data)
    
    # Skapa CSV i minnet
    output = StringIO()
    df.to_csv(output, index=False, encoding='utf-8-sig')
    output.seek(0)
    
    # Returnera som fil
    return Response(
        output.getvalue(),
        mimetype='text/csv',
        headers={
            'Content-Disposition': f'attachment; filename=foldersize_{datetime.now().strftime("%Y%m%d_%H%M%S")}.csv'
        }
    )

@app.route('/api/export/excel', methods=['POST'])
def export_excel():
    """Exportera data som Excel"""
    data = request.get_json()
    folder_data = data.get('data', [])
    
    if not folder_data:
        return jsonify({"error": "Ingen data att exportera"}), 400
    
    # Konvertera till DataFrame
    df = pd.DataFrame(folder_data)
    
    # Skapa Excel i minnet
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='FolderSize', index=False)
    output.seek(0)
    
    # Returnera som fil
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'foldersize_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
    )

@app.route('/api/chart', methods=['POST'])
def generate_chart():
    """Generera cirkeldiagram för största mapparna"""
    data = request.get_json()
    folder_data = data.get('data', [])
    
    if not folder_data:
        return jsonify({"error": "Ingen data för diagram"}), 400
    
    # Sortera och ta topp 10
    sorted_data = sorted(folder_data, key=lambda x: x.get('size', 0), reverse=True)[:10]
    
    if not sorted_data:
        return jsonify({"error": "Ingen data för diagram"}), 400
    
    # Förbered data för diagram
    labels = [os.path.basename(item.get('path', '')) or item.get('name', 'Okänd') for item in sorted_data]
    sizes = [item.get('size', 0) for item in sorted_data]
    
    # Skapa diagram
    plt.figure(figsize=(10, 8))
    plt.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=140)
    plt.title('Topp 10 största mappar/filer')
    plt.axis('equal')
    
    # Spara diagram i minnet som base64
    img_buffer = BytesIO()
    plt.savefig(img_buffer, format='png', bbox_inches='tight', dpi=150)
    img_buffer.seek(0)
    
    # Konvertera till base64
    img_str = base64.b64encode(img_buffer.getvalue()).decode()
    plt.close()  # Stäng figuren för att frigöra minne
    
    return jsonify({"image": f"data:image/png;base64,{img_str}"})

if __name__ == '__main__':
    app.run(debug=True, host='127.0.0.1', port=5000)
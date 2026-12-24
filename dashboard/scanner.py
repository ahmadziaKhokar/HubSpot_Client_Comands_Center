import json
import os
import datetime

# Configuration
BASE_DIR = os.environ.get('HUBSPOT_WORKSPACE') or os.path.dirname(os.path.abspath(__file__))
DOWNLOADS_DIR = os.path.expanduser('~/Downloads')
CLIENTS_ROOT = os.path.join(BASE_DIR, 'clients')
KNOWLEDGE_FILE = os.path.join(BASE_DIR, 'clients_knowledge.json')
PENDING_REVIEW_FILE = os.path.join(BASE_DIR, 'pending_review.json')

def load_knowledge():
    if not os.path.exists(KNOWLEDGE_FILE):
        return {}
    with open(KNOWLEDGE_FILE, 'r') as f:
        return json.load(f)

def get_client_for_file(filename, knowledge):
    filename_lower = filename.lower()
    for client, keywords in knowledge.items():
        for kw in keywords:
            if kw.lower() in filename_lower:
                return client
    return None

def scan_downloads():
    knowledge = load_knowledge()
    pending = []
    
    for item in os.listdir(DOWNLOADS_DIR):
        full_path = os.path.join(DOWNLOADS_DIR, item)
        if os.path.isdir(full_path): continue
        
        client = get_client_for_file(item, knowledge)
        if client:
            # Determine category
            ext = os.path.splitext(item)[1].lower()
            if ext in ['.png', '.jpg', '.jpeg', '.svg']: category = 'images'
            elif ext in ['.pdf', '.docx', '.xlsx', '.csv']: category = 'docs'
            elif ext in ['.js', '.py', '.html', '.css']: category = 'code_snippets'
            else: category = 'archives'
            
            target_path = os.path.join(CLIENTS_ROOT, client, 'assets', category, item)
            pending.append({
                'file': item,
                'source': full_path,
                'target': target_path,
                'client': client
            })
            
    with open(PENDING_REVIEW_FILE, 'w') as f:
        json.dump(pending, f, indent=4)
    print(f"Scanned Downloads. Found {len(pending)} files for review.")

if __name__ == "__main__":
    scan_downloads()

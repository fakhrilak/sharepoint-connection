import msal
import requests
import urllib3
import sys
import os
from types import SimpleNamespace

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

CLIENT_ID = "d3590ed6-52b3-4102-aeff-aad2292ab01c" 
AUTHORITY = "https://login.microsoftonline.com/metrodata.co.id"
SCOPES = ["https://graph.microsoft.com/Files.Read"]
CACHE_FILE = "token_cache.bin"

def load_cache():
    cache = msal.SerializableTokenCache()
    if os.path.exists(CACHE_FILE):
        cache.deserialize(open(CACHE_FILE, "r").read())
    return cache

def save_cache(cache):
    if cache.has_state_changed:
        with open(CACHE_FILE, "w") as f:
            f.write(cache.serialize())

def get_token():
    cache = load_cache()
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY, token_cache=cache)
    
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        if result:
            return result.get("access_token")
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        print("Gagal inisiasi login.")
        sys.exit(1)

    print(f"\n TOKEN EXPIRED/BELUM ADA. SILAHKAN LOGIN:")
    print(f" URL : {flow['verification_uri']}")
    print(f" KODE: {flow['user_code']}")
    
    result = app.acquire_token_by_device_flow(flow)
    save_cache(cache)
    return result.get('access_token')



def download_file(token, item_id, file_name):
    print(f"Mendownload: {file_name}...")
    url = f"https://graph.microsoft.com/v1.0/me/drive/items/{item_id}/content"
    headers = {"Authorization": f"Bearer {token}"}
    response = requests.get(url, headers=headers, verify=False, stream=True)
    if response.status_code == 200:
        with open(file_name, 'wb') as f:
            for chunk in response.iter_content(chunk_size=8192):
                f.write(chunk)
        print(f"Tersimpan di: {os.path.abspath(file_name)}")
    else:
        print(f"Gagal: {response.status_code}")

def list_items(token, folder_id="root"):
    """Mengambil isi folder berdasarkan ID (default root)."""
    url = f"https://graph.microsoft.com/v1.0/me/drive/{folder_id}/children"
    # url = f"https://graph.microsoft.com/v1.0/sites/mtdlmii.sharepoint.com:/sites/BerkahMulia"
    headers = {"Authorization": f"Bearer {token}", "User-Agent": "Mozilla/5.0"}
    
    response = requests.get(url, headers=headers, verify=False)
    # print(response.text," - ini text")
    if response.status_code == 200:
        return response.json().get('value', [])
    return []

    
def main():
    token = get_token()
    if not token: return

    current_folder_id = "root"
    path_stack = [("root", "My Files")]

    while True:
        items = list_items(token, current_folder_id)
        current_path_name = " / ".join([p[1] for p in path_stack])
        
        print(f"\n Lokasi: {current_path_name}")
        print("-" * 65)
        print(f"{'ID':<3} | {'TIPE':<10} | {'NAMA ITEM'}")
        print("-" * 65)
        
        item_map = {}
        if len(path_stack) > 1:
            print(f"{'..':<3} | {'[BACK]':<10} | Kembali ke folder sebelumnya")

        for idx, item in enumerate(items):
            tipe = "Folder" if "folder" in item else "File"
            display_tipe = f"[{tipe.upper()}]"
            print(f"{idx:<3} | {display_tipe:<10} | {item['name']}")
            item_map[str(idx)] = item
        
        print("-" * 65)
        pilihan = input("\nMasukkan NOMOR (Folder=Buka, File=Download) atau 'q' untuk keluar: ").strip().lower()

        if pilihan == 'q':
            break
        elif pilihan == '..' and len(path_stack) > 1:
            path_stack.pop()
            current_folder_id = path_stack[-1][0]
        elif pilihan in item_map:
            selected = item_map[pilihan]
            if "folder" in selected:
                current_folder_id = selected['id']
                path_stack.append((selected['id'], selected['name']))
            else:
                download_file(token, selected['id'], selected['name'])
        else:
            print(" Pilihan tidak valid.")

if __name__ == "__main__":
    main()
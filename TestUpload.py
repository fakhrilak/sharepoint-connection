import requests
import os
from sharepointBI import get_token

def simple_upload(file_path, folder_id="root"):
    token = get_token()
    if not token:
        print("Gagal mendapatkan akses.")
        return

    if not os.path.exists(file_path):
        print(f"File '{file_path}' tidak ditemukan!")
        return

    file_name = os.path.basename(file_path)
    url = f"https://graph.microsoft.com/v1.0/me/drive/items/{folder_id}:/{file_name}:/content"
    
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/octet-stream"
    }

    print(f"Sedang mengunggah {file_name}...")
    with open(file_path, 'rb') as f:
        response = requests.put(url, headers=headers, data=f, verify=False)

    if response.status_code in [200, 201]:
        print(f"Berhasil! File tersimpan di OneDrive.")
    else:
        print(f"Gagal: {response.status_code}")
        print(response.text)

if __name__ == "__main__":
    target = input("Masukkan path file yang mau diupload: ")
    simple_upload(target)
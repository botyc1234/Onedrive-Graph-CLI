import json
import time
import requests

def device_code_login(client_id, tenant="common"):
    """Device code flow login, returns refresh_token"""
    # Step 1: Request device code
    resp = requests.post(
        f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/devicecode",
        data={
            "client_id": client_id,
            "scope": "Files.Read offline_access",
        },
    )
    resp.raise_for_status()
    device_info = resp.json()

    print(f"\nOpen this link: {device_info['verification_uri']}")
    print(f"Enter code: {device_info['user_code']}\n")

    # Step 2: Poll for token
    while True:
        time.sleep(device_info.get("interval", 5))
        token_resp = requests.post(
            f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token",
            data={
                "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "client_id": client_id,
                "device_code": device_info["device_code"],
            },
        )
        token_data = token_resp.json()

        if "access_token" in token_data:
            return token_data
        if token_data.get("error") == "authorization_pending":
            continue
        if token_data.get("error") == "expired_token":
            raise Exception("Device code has expired, please run login again")
        raise Exception(f"Login failed: {token_data.get('error_description')}")

def load_config():
    with open("config.json", encoding="utf-8") as f:
        return json.load(f)

class OneDriveClient:
    def __init__(self, config):
        self.client_id = config["client_id"]
        self.tenant = config["tenant"]
        self.refresh_token = config["refresh_token"]
        self.access_token = None
        self.refresh_access_token()

    def refresh_access_token(self):
        resp = requests.post(
            f"https://login.microsoftonline.com/{self.tenant}/oauth2/v2.0/token",
            data={
                "client_id": self.client_id,
                "grant_type": "refresh_token",
                "refresh_token": self.refresh_token,
                "scope": "https://graph.microsoft.com/.default",
            },
        )
        if resp.status_code != 200:
            raise Exception("Failed to refresh token: " + resp.text)
        data = resp.json()
        self.access_token = data["access_token"]

        if "refresh_token" in data and data["refresh_token"] != self.refresh_token:
            self.refresh_token = data["refresh_token"]
            # Read existing config to preserve type
            try:
                with open("config.json", "r", encoding="utf-8") as f:
                    old_config = json.load(f)
                    account_type = old_config.get("type", "personal")
            except (FileNotFoundError, json.JSONDecodeError):
                account_type = "personal"
            
            with open("config.json", "w", encoding="utf-8") as f:
                json.dump({
                    "client_id": self.client_id,
                    "tenant": self.tenant,
                    "refresh_token": self.refresh_token,
                    "type": account_type,
                }, f, indent=2)

    def graph_get(self, path_or_url):
        url = path_or_url
        if not url.startswith("http"):
            url = "https://graph.microsoft.com/v1.0/" + url.lstrip("/")
        headers = {"Authorization": f"Bearer {self.access_token}"}
        resp = requests.get(url, headers=headers)
        if resp.status_code == 401:
            self.refresh_access_token()
            headers["Authorization"] = f"Bearer {self.access_token}"
            resp = requests.get(url, headers=headers)
        if resp.status_code != 200:
            raise Exception(f"Graph API error {resp.status_code}: {resp.text}")
        return resp.json()

    def graph_post(self, url, data=None):
        headers = {"Authorization": f"Bearer {self.access_token}"}
        resp = requests.post(url, headers=headers, json=data)
        if resp.status_code == 401:
            self.refresh_access_token()
            headers["Authorization"] = f"Bearer {self.access_token}"
            resp = requests.post(url, headers=headers, json=data)
        if resp.status_code not in (200, 201):
            raise Exception(f"Graph API error {resp.status_code}: {resp.text}")
        return resp.json()

class OneDriveCLI:
    def __init__(self, cache_ttl=30):
        self.current_path = ""
        self.config_missing = False
        self.client = None
        self.account_type = "personal"
        
        self.cache_ttl = cache_ttl
        self.children_cache = []
        self.cache_time = 0
        
        try:
            config = load_config()
            self.client = OneDriveClient(config)
            self.account_type = config.get("type", "personal")
        except FileNotFoundError:
            self.config_missing = True
            print("config.json not found, please run login command to complete authorization.")

    def cmd_login(self, args):
        print("Starting OneDrive login...")
        client_id = input("Client ID: ").strip()
        tenant = input("Tenant (leave blank for common): ").strip() or "common"
        
        print("\nSelect account type:")
        print("  1. Personal OneDrive (default)")
        print("  2. Business OneDrive / SharePoint")
        type_choice = input("Choice (1/2): ").strip() or "1"
        account_type = "business" if type_choice == "2" else "personal"

        token_data = device_code_login(client_id, tenant)

        config = {
            "client_id": client_id,
            "tenant": tenant,
            "refresh_token": token_data["refresh_token"],
            "type": account_type,
        }
        with open("config.json", "w", encoding="utf-8") as f:
            json.dump(config, f, indent=2, ensure_ascii=False)

        self.client = OneDriveClient(config)
        self.account_type = account_type
        self.config_missing = False
        print(f"Login successful, config.json saved. Account type: {account_type}")
        self.current_path = ""
        self.clear_cache()

    def clear_cache(self):
        self.children_cache = []
        self.cache_time = 0

    def get_children(self, force_refresh=False):
        now = time.time()
        
        if not force_refresh and self.children_cache and (now - self.cache_time) < self.cache_ttl:
            return self.children_cache
        
        if not self.current_path:
            url = "https://graph.microsoft.com/v1.0/me/drive/root/children"
        else:
            url = f"https://graph.microsoft.com/v1.0/me/drive/root:/{self.current_path}:/children"
        
        data = self.client.graph_get(url)
        self.children_cache = data.get("value", [])
        self.cache_time = now
        return self.children_cache

    def get_item(self, name_or_index):
        children = self.get_children()
        
        if name_or_index.isdigit():
            idx = int(name_or_index) - 1
            if idx < 0 or idx >= len(children):
                raise Exception(f"Index out of range. There are {len(children)} items.")
            return children[idx]
        else:
            for child in children:
                if child["name"] == name_or_index:
                    return child
            raise Exception("File not found: " + name_or_index)

    def resolve_item_full_path(self, item):
        if not self.current_path:
            return item["name"]
        return f"{self.current_path}/{item['name']}"

    def create_share_link(self, item):
        """
        Create an anonymous share link using the Graph API.
        Note: This only works for Business OneDrive / SharePoint accounts.
        Personal OneDrive accounts do not support createLink via API.
        """
        if self.account_type == "personal":
            raise Exception(
                "createLink is not supported for Personal OneDrive accounts. "
                "Please use the 'url' command to get the download URL directly."
            )
        
        url = f"https://graph.microsoft.com/v1.0/me/drive/items/{item['id']}/createLink"
        body = {"type": "view", "scope": "anonymous"}
        result = self.client.graph_post(url, data=body)
        return result["link"]["webUrl"]

    def iter_files(self, item, max_depth=None, current_depth=0):
        if "folder" not in item:
            yield item
            return

        if max_depth is not None and current_depth > max_depth:
            return

        children = self.client.graph_get(
            f"me/drive/items/{item['id']}/children"
        ).get("value", [])

        for child in children:
            yield from self.iter_files(child, max_depth, current_depth + 1)

    def collect_targets(self, args):
        use_json = False
        max_depth = None
        targets = []
        args_copy = args[:]

        if "--depth" in args_copy:
            idx = args_copy.index("--depth")
            try:
                max_depth = int(args_copy[idx + 1])
            except (IndexError, ValueError):
                print("--depth requires an integer")
                return None, None, None
            use_json = True
            args_copy = args_copy[:idx] + args_copy[idx+2:]

        if "--all" in args_copy:
            targets = self.get_children()
            use_json = True
            args_copy.remove("--all")
        elif "--scope" in args_copy:
            idx = args_copy.index("--scope")
            try:
                start = int(args_copy[idx + 1]) - 1
                end = int(args_copy[idx + 2])
            except (IndexError, ValueError):
                print("--scope requires two integers: start end")
                return None, None, None
            children = self.get_children()
            targets = children[start:end]
            use_json = True
            args_copy = args_copy[:idx] + args_copy[idx+3:]
        elif args_copy:
            item = self.get_item(args_copy[0])
            targets = [item]

        return targets, use_json, max_depth

    def print_item_info(self, item):
        print(f"Name: {item.get('name')}")
        print(f"Type: {item.get('file', {}).get('mimeType')}")
        print(f"Size: {item.get('size', 0)} bytes")
        print(f"Last Modified: {item.get('lastModifiedDateTime')}")
        print(f"ID: {item.get('id')}")
        web_url = item.get("webUrl")
        download_url = item.get("@microsoft.graph.downloadUrl")
        if web_url:
            print(f"Web URL: {web_url}")
        if download_url:
            print(f"Download URL: {download_url}")
        
        drive_id = item.get("parentReference", {}).get("driveId")
        if drive_id and item.get("id"):
            print(f"Persistent ID: drives/{drive_id}/items/{item['id']}")
        
        print()

    def cmd_ls(self, args):
        children = self.get_children(force_refresh=True)
        for i, child in enumerate(children, 1):
            if "folder" in child:
                print(f"{i}. [Folder] {child['name']}")
            else:
                print(f"{i}. {child['name']}")
        print(f"\n[Cache: {len(children)} items, updated {int(time.time() - self.cache_time)} seconds ago]")

    def cmd_cd(self, args):
        if not args:
            print("Usage: cd <folder name or index>")
            return
        item = self.get_item(args[0])
        if "folder" not in item:
            print("Not a folder")
            return
        self.current_path = self.resolve_item_full_path(item)
        self.clear_cache()

    def cmd_back(self, args):
        if not self.current_path:
            print("Already at root")
            return
        if "/" in self.current_path:
            self.current_path = "/".join(self.current_path.split("/")[:-1])
        else:
            self.current_path = ""
        self.clear_cache()

    def cmd_pwd(self, args):
        print("/" + self.current_path)

    def cmd_info(self, args):
        if not args:
            print("Usage: info <file name/index> | --all | --scope 2 4 [--depth N]")
            return

        targets, use_json, max_depth = self.collect_targets(args)
        if targets is None:
            return

        files = []
        for t in targets:
            files.extend(list(self.iter_files(t, max_depth)))

        if not files:
            print("No files found")
            return

        if use_json:
            result = []
            for f in files:
                item = {
                    "name": f.get("name"),
                    "path": self.resolve_item_full_path(f),
                    "size": f.get("size", 0),
                    "lastModifiedDateTime": f.get("lastModifiedDateTime"),
                    "id": f.get("id"),
                    "webUrl": f.get("webUrl"),
                    "downloadUrl": f.get("@microsoft.graph.downloadUrl"),
                }
                drive_id = f.get("parentReference", {}).get("driveId")
                if drive_id:
                    item["permanent"] = f"drives/{drive_id}/items/{f['id']}"
                result.append(item)

            with open("output.json", "w", encoding="utf-8") as fp:
                json.dump(result, fp, ensure_ascii=False, indent=2)

            print(f"Exported {len(result)} items to output.json")
            return

        for f in files:
            self.print_item_info(f)

    def cmd_url(self, args):
        """
        Get download URL and share link (Business only).
        Personal OneDrive: shows download URL only.
        Business OneDrive: shows both download URL and share link.
        """
        if not args:
            print("Usage: url <file name/index> | --all | --scope 2 4 [--depth N]")
            return

        targets, use_json, max_depth = self.collect_targets(args)
        if targets is None:
            return

        files = []
        for t in targets:
            files.extend(list(self.iter_files(t, max_depth)))

        if not files:
            print("No files found")
            return

        if use_json:
            result = []
            for f in files:
                download_url = f.get("@microsoft.graph.downloadUrl")
                share_url = None
                
                if self.account_type == "business":
                    try:
                        share_link = self.create_share_link(f)
                        if "?" in share_link:
                            share_url = share_link + "&download=1"
                        else:
                            share_url = share_link + "?download=1"
                    except Exception as e:
                        print(f"Warning: {f.get('name')} - {e}")
                
                result.append({
                    "name": self.resolve_item_full_path(f),
                    "download_url": download_url,
                    "share_url": share_url,
                })

            with open("output.json", "w", encoding="utf-8") as fp:
                json.dump(result, fp, ensure_ascii=False, indent=2)

            print(f"Exported {len(result)} entries to output.json")
            return

        # ===== Single file mode =====
        for f in files:
            download_url = f.get("@microsoft.graph.downloadUrl")
            share_url = None
            
            if self.account_type == "business":
                try:
                    share_link = self.create_share_link(f)
                    if "?e=" in share_link:
                        share_link = share_link.split("?e=")[0]
                    if "?" in share_link:
                        share_url = share_link + "&download=1"
                    else:
                        share_url = share_link + "?download=1"
                except Exception as e:
                    print(f"Warning: {f.get('name')} - {e}")

            print(f"\n{self.resolve_item_full_path(f)}:")
            print(f"  Download URL: {download_url}")
            if share_url:
                print(f"  Share Link:   {share_url}")

            if share_url and "--print" not in args:
                try:
                    import pyperclip
                    pyperclip.copy(share_url)
                    print("  Copied to clipboard")
                except ImportError:
                    pass

    def cmd_find(self, args):
        if not args:
            print("Usage: find <keyword>")
            return
        query = args[0]
        url = f"https://graph.microsoft.com/v1.0/me/drive/root/search(q='{query}')"
        data = self.client.graph_get(url)
        for item in data.get("value", []):
            print(item["name"])

    def cmd_tree(self, args):
        self._tree(self.current_path, "")

    def _tree(self, path, prefix):
        if not path:
            url = "https://graph.microsoft.com/v1.0/me/drive/root/children"
        else:
            url = f"https://graph.microsoft.com/v1.0/me/drive/root:/{path}:/children"
        children = self.client.graph_get(url).get("value", [])
        folders = [c for c in children if "folder" in c]
        for index, child in enumerate(folders):
            child_path = f"{path}/{child['name']}" if path else child["name"]
            branch = "├── " if index < len(folders) - 1 else "└── "
            print(prefix + branch + child["name"])
            self._tree(child_path, prefix + ("│   " if index < len(folders) - 1 else "    "))

    def cmd_refresh(self, args):
        self.clear_cache()
        self.get_children(force_refresh=True)
        print("Cache refreshed")

    def cmd_exit(self, args):
        print("Goodbye")
        exit(0)

    def run(self):
        if self.config_missing:
            self.cmd_login([])
            config = load_config()
            self.client = OneDriveClient(config)
            self.config_missing = False
        
        commands = {
            "ls": self.cmd_ls,
            "cd": self.cmd_cd,
            "back": self.cmd_back,
            "pwd": self.cmd_pwd,
            "info": self.cmd_info,
            "url": self.cmd_url,
            "find": self.cmd_find,
            "tree": self.cmd_tree,
            "refresh": self.cmd_refresh,
            "login": self.cmd_login,
            "exit": self.cmd_exit,
        }
        
        print(f"Account type: {self.account_type}")
        print(f"Cache TTL: {self.cache_ttl}s (use 'refresh' to manually refresh)")
        print("Commands: ls, cd <name/index>, back, pwd, info, url, find, tree, refresh, login, exit")
        print("  url/info --all          - Process all files in current directory")
        print("  url/info --scope 2 4    - Process files from index 2 to 4")
        print("  url/info --depth 3      - Limit recursion depth")
        print("\nAccount type behavior:")
        print("  Personal: shows download URL only")
        print("  Business: shows download URL + share link (auto-generated)")

        while True:
            try:
                line = input(f"\n/{self.current_path}> ").strip()
                if not line:
                    continue
                parts = line.split()
                cmd = parts[0].lower()
                args = parts[1:]
                if cmd in commands:
                    commands[cmd](args)
                else:
                    print("Unknown command. Supported: " + ", ".join(commands))
            except KeyboardInterrupt:
                print()
            except Exception as e:
                print("Error:", e)

if __name__ == "__main__":
    OneDriveCLI(cache_ttl=60).run()

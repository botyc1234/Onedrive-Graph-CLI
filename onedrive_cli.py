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
            return token_data  # Contains access_token and refresh_token
        if token_data.get("error") == "authorization_pending":
            continue  # User hasn't completed authorization, continue waiting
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

        # If a new refresh_token is returned, update the saved one immediately
        if "refresh_token" in data and data["refresh_token"] != self.refresh_token:
            self.refresh_token = data["refresh_token"]
            with open("config.json", "w", encoding="utf-8") as f:
                json.dump({
                    "client_id": self.client_id,
                    "tenant": self.tenant,
                    "refresh_token": self.refresh_token,
                }, f, indent=2)

    def graph_get(self, path_or_url):
        url = path_or_url
        if not url.startswith("http"):
            url = "https://graph.microsoft.com/v1.0/" + url.lstrip("/")
        headers = {"Authorization": f"Bearer {self.access_token}"}
        resp = requests.get(url, headers=headers)
        if resp.status_code == 401:  # Token expired, try refreshing once
            self.refresh_access_token()
            headers["Authorization"] = f"Bearer {self.access_token}"
            resp = requests.get(url, headers=headers)
        if resp.status_code != 200:
            raise Exception(f"Graph API error {resp.status_code}: {resp.text}")
        return resp.json()

    def graph_post(self, url, data=None):
        """Common POST request for Graph API"""
        headers = {"Authorization": f"Bearer {self.access_token}"}
        resp = requests.post(url, headers=headers, json=data)
        if resp.status_code == 401:  # Token expired, try refreshing once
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
        
        # Caching related
        self.cache_ttl = cache_ttl  # Cache validity period (seconds)
        self.children_cache = []
        self.cache_time = 0
        
        try:
            config = load_config()
            self.client = OneDriveClient(config)
        except FileNotFoundError:
            self.config_missing = True
            print("config.json not found, please run login command to complete authorization.")

    def cmd_login(self, args):
        print("Starting OneDrive login...")
        client_id = input("Client ID: ").strip()
        tenant = input("Tenant (leave blank for common): ").strip() or "common"

        token_data = device_code_login(client_id, tenant)

        config = {
            "client_id": client_id,
            "tenant": tenant,
            "refresh_token": token_data["refresh_token"],
        }
        with open("config.json", "w", encoding="utf-8") as f:
            json.dump(config, f, indent=2, ensure_ascii=False)

        # Directly create client to avoid repetition in run()
        self.client = OneDriveClient(config)
        self.config_missing = False
        print("Login successful, config.json saved.")
        self.current_path = ""
        self.clear_cache()

    def clear_cache(self):
        """Clear cache"""
        self.children_cache = []
        self.cache_time = 0

    def get_children(self, force_refresh=False):
        """Get the subitems of the current directory (with TTL caching)"""
        now = time.time()
        
        # If the cache is valid and not forced to refresh, return the cache directly
        if not force_refresh and self.children_cache and (now - self.cache_time) < self.cache_ttl:
            return self.children_cache
        
        # Cache expired, get from API
        if not self.current_path:
            url = "https://graph.microsoft.com/v1.0/me/drive/root/children"
        else:
            url = f"https://graph.microsoft.com/v1.0/me/drive/root:/{self.current_path}:/children"
        
        data = self.client.graph_get(url)
        self.children_cache = data.get("value", [])
        self.cache_time = now
        return self.children_cache

    def get_item(self, name_or_index):
        """Find an item by name or index"""
        children = self.get_children()
        
        if name_or_index.isdigit():
            idx = int(name_or_index) - 1
            if idx < 0 or idx >= len(children):
                raise Exception(f"Index out of range. There are {len(children)} items in the current directory.")
            return children[idx]
        else:
            # Find a file with the same name in the current directory
            for child in children:
                if child["name"] == name_or_index:
                    return child
            raise Exception("File not found: " + name_or_index)

    def resolve_item_full_path(self, item):
        """Concatenate the item's name to form the full path"""
        if not self.current_path:
            return item["name"]
        return f"{self.current_path}/{item['name']}"

    def create_share_link(self, item):
        """Create an anonymous share link using the Graph API"""
        url = (
            f"https://graph.microsoft.com/v1.0/"
            f"drives/{item['parentReference']['driveId']}/items/{item['id']}/createLink"
        )
        body = {
            "type": "view",       # view / edit / embed
            "scope": "anonymous"  # anonymous = anyone can access
        }
        result = self.client.graph_post(url, data=body)
        return result["link"]["webUrl"]

    # ============ New methods from 123.txt ============
    
    def iter_files(self, item, max_depth=None, current_depth=0):
        """Recursively iterate through all files under an item"""
        # File directly yields
        if "folder" not in item:
            yield item
            return

        # Stop if depth limit exceeded
        if max_depth is not None and current_depth > max_depth:
            return

        # Get children using item id (more reliable)
        children = self.client.graph_get(
            f"me/drive/items/{item['id']}/children"
        ).get("value", [])

        for child in children:
            yield from self.iter_files(child, max_depth, current_depth + 1)

    def collect_targets(self, args):
        """Parse batch parameters, return target list and whether to write JSON"""
        use_json = False
        max_depth = None
        targets = []
        args_copy = args[:]  # Create a copy to avoid modifying original

        # Parse --depth
        if "--depth" in args_copy:
            idx = args_copy.index("--depth")
            try:
                max_depth = int(args_copy[idx + 1])
            except (IndexError, ValueError):
                print("--depth requires an integer")
                return None, None, None
            use_json = True
            args_copy = args_copy[:idx] + args_copy[idx+2:]  # Remove --depth and its value

        # Parse --all
        if "--all" in args_copy:
            targets = self.get_children()
            use_json = True
            args_copy.remove("--all")
        # Parse --scope
        elif "--scope" in args_copy:
            idx = args_copy.index("--scope")
            try:
                start = int(args_copy[idx + 1]) - 1
                end = int(args_copy[idx + 2])      # end is exclusive, but user provides inclusive
            except (IndexError, ValueError):
                print("--scope requires two integers: start end")
                return None, None, None
            children = self.get_children()
            targets = children[start:end]
            use_json = True
            args_copy = args_copy[:idx] + args_copy[idx+3:]  # Remove --scope and its values
        # Parse single file/directory
        elif args_copy:
            item = self.get_item(args_copy[0])
            targets = [item]

        return targets, use_json, max_depth

    def print_item_info(self, item):
        """Print detailed information for a single item"""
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
        # Persistent identification: driveId + itemId
        drive_id = item.get("parentReference", {}).get("driveId")
        if drive_id and item.get("id"):
            print(f"Persistent Identification: drives/{drive_id}/items/{item['id']}")
        print()  # Blank line for readability

    # ============ Modified commands ============

    def cmd_ls(self, args):
        # ls command forces cache refresh
        children = self.get_children(force_refresh=True)
        for i, child in enumerate(children, 1):
            if "folder" in child:
                print(f"{i}. [Folder] {child['name']}")
            else:
                print(f"{i}. {child['name']}")
        # Display cache status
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
        self.clear_cache()  # Clear cache after changing directories

    def cmd_back(self, args):
        if not self.current_path:
            print("Already at the root directory")
            return
        if "/" in self.current_path:
            self.current_path = "/".join(self.current_path.split("/")[:-1])
        else:
            self.current_path = ""
        self.clear_cache()  # Clear cache after returning to the parent directory

    def cmd_pwd(self, args):
        print("/" + self.current_path)

    def cmd_info(self, args):
        if not args:
            print("Usage: info <file name/index> | --all | --scope 2 4 [--depth N]")
            return

        targets, use_json, max_depth = self.collect_targets(args)
        if targets is None:
            return

        # Expand all files
        files = []
        for t in targets:
            files.extend(list(self.iter_files(t, max_depth)))

        if not files:
            print("No files found")
            return

        # Batch mode: write to output.json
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

            print(f"✔ Exported {len(result)} items to output.json")
            return

        # Single file: original behavior
        for f in files:
            self.print_item_info(f)

    def cmd_url(self, args):
        if not args:
            print("Usage: url <file name/index> | --all | --scope 2 4 [--depth N]")
            return

        targets, use_json, max_depth = self.collect_targets(args)
        if targets is None:
            return

        # Expand all files
        files = []
        for t in targets:
            files.extend(list(self.iter_files(t, max_depth)))

        if not files:
            print("No files found")
            return

        # Batch mode: write to output.json
        if use_json:
            result = []
            for f in files:
                # 1. Temporary direct link (Graph dynamically generated)
                download_url = f.get("@microsoft.graph.downloadUrl")
                # 2. SharePoint share link
                try:
                    share_link = self.create_share_link(f)
                    if "?" in share_link:
                        share_link += "&download=1"
                    else:
                        share_link += "?download=1"
                except Exception:
                    share_link = None
                
                result.append({
                    "name": self.resolve_item_full_path(f),
                    "temporary_url": download_url,
                    "share_url": share_link
                })

            with open("output.json", "w", encoding="utf-8") as fp:
                json.dump(result, fp, ensure_ascii=False, indent=2)

            print(f"✔ Exported {len(result)} links to output.json")
            return

        # Single file: original behavior
        for f in files:
            # 1. Temporary direct link
            download_url = f.get("@microsoft.graph.downloadUrl")

            # 2. SharePoint share link (permanent, add download=1 to force download)
            share_link = self.create_share_link(f)
            if "?" in share_link:
                share_link += "&download=1"
            else:
                share_link += "?download=1"

            print(f"\n{self.resolve_item_full_path(f)}:")
            print("  Temporary download link:")
            print(f"    {download_url}")
            print("  Permanent share link:")
            print(f"    {share_link}")

            # Copy to clipboard (default to copy permanent link)
            if "--print" not in args:
                try:
                    import pyperclip
                    pyperclip.copy(share_link)
                    print("  ✔ Copied to clipboard (permanent link)")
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
        """Manually refresh cache"""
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
        
        print(f"Cache validity period: {self.cache_ttl} seconds (use 'refresh' command to manually refresh)")
        print("Commands: ls, cd <name/index>, back, pwd, info, url, find, tree, refresh, login, exit")
        print("  url/info --all           - Get all files in current directory")
        print("  url/info --scope 2 4     - Get files from index 2 to 4 (inclusive)")
        print("  url/info --depth 3       - Limit recursion depth (used with --all/--scope)")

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
                    print("Unknown command, supported: " + ", ".join(commands))
            except KeyboardInterrupt:
                print()
            except Exception as e:
                print("Error:", e)

if __name__ == "__main__":
    # Can customize the cache time, for example, 60 seconds
    OneDriveCLI(cache_ttl=60).run()
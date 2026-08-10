import json
import time
import requests
import os
import glob

ACCOUNT_FIELDS = ("name", "client_id", "tenant", "refresh_token", "type")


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


def is_account_dict(obj):
    return isinstance(obj, dict) and all(k in obj for k in ACCOUNT_FIELDS)


def list_accounts():
    """Scan current directory for all valid account JSON files."""
    accounts = []
    for path in sorted(glob.glob("*.json")):
        if os.path.basename(path).startswith("."):
            continue
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
        except (json.JSONDecodeError, OSError):
            continue

        if is_account_dict(data):
            accounts.append({
                "file": path,
                "name": data.get("name", ""),
                "data": data,
            })

    return accounts


def normalize_account_name(name):
    if not isinstance(name, str):
        raise ValueError("Account name must be a string")

    name = name.strip()

    if not name:
        raise ValueError("Account name cannot be empty.")
    if name in (".", ".."):
        raise ValueError("Account name cannot be '.' or '..'.")
    if any(ch in '\\/:*?"<>|' for ch in name):
        raise ValueError("Account name contains illegal characters: \\ / : * ? \" < > |")
    if any(ord(ch) < 32 for ch in name):
        raise ValueError("Account name cannot contain control characters.")
    if name != name.strip(" ."):
        raise ValueError("Account name cannot start or end with space or dot.")
    if name.lower().endswith(".json"):
        raise ValueError("Account name cannot end with .json.")

    return name


def account_name_exists(name):
    """Check if the account name already exists."""
    if any(acc["name"] == name for acc in list_accounts()):
        return True

    # Also avoid overwriting any existing `<name>.json` file.
    if os.path.exists(f"{name}.json"):
        return True

    return False


class OneDriveClient:
    def __init__(self, config, config_file="config.json"):
        self.config = config
        self.config_file = config_file
        self.client_id = config["client_id"]
        self.tenant = config["tenant"]
        self.refresh_token = config["refresh_token"]
        self.name = config.get("name", "")
        self.account_type = config.get("type", "personal")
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

            config = {
                "name": self.name,
                "client_id": self.client_id,
                "tenant": self.tenant,
                "refresh_token": self.refresh_token,
                "type": self.account_type,
            }

            try:
                with open(self.config_file, "w", encoding="utf-8") as f:
                    json.dump(config, f, indent=2, ensure_ascii=False)
            except OSError as e:
                print(f"Warning: could not update {self.config_file}: {e}")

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
        self.client = None
        self.account_type = "personal"
        self.config_file = None
        self.cache_ttl = cache_ttl
        self.children_cache = []
        self.cache_time = 0
        self._must_exit = False

    def clear_cache(self):
        self.children_cache = []
        self.cache_time = 0

    def cmd_login(self, args):
        print("Starting OneDrive login...")

        try:
            name = normalize_account_name(input("Account name: ").strip())
        except ValueError as e:
            print(e)
            return False

        if account_name_exists(name):
            print(f"Account name '{name}' already exists or '{name}.json' already exists.")
            return False

        client_id = input("Client ID: ").strip()
        if not client_id:
            print("Client ID cannot be empty.")
            return False

        tenant = input("Tenant (leave blank for common): ").strip() or "common"

        print("\nSelect account type:")
        print("  1. Personal OneDrive (default)")
        print("  2. Business OneDrive / SharePoint")
        type_choice = input("Choice (1/2): ").strip() or "1"
        account_type = "business" if type_choice == "2" else "personal"

        try:
            token_data = device_code_login(client_id, tenant)
        except Exception as e:
            print(f"Login failed: {e}")
            return False

        if "refresh_token" not in token_data:
            print("No refresh_token received. Make sure you consent to offline_access.")
            return False

        config = {
            "name": name,
            "client_id": client_id,
            "tenant": tenant,
            "refresh_token": token_data["refresh_token"],
            "type": account_type,
        }

        config_file = f"{name}.json"

        try:
            with open(config_file, "w", encoding="utf-8") as f:
                json.dump(config, f, indent=2, ensure_ascii=False)
        except OSError as e:
            print(f"Failed to save account file: {e}")
            return False

        self.client = OneDriveClient(config, config_file=config_file)
        self.account_type = account_type
        self.config_file = config_file
        self.current_path = ""
        self.clear_cache()
        self._must_exit = False

        print(f"Login successful, saved to {config_file}. Account type: {account_type}")
        return True

    def delete_current_account(self):
        if not self.config_file:
            print("No account config file to delete.")
            return

        path = self.config_file

        if os.path.exists(path):
            try:
                os.remove(path)
                print(f"Deleted account file: {path}")
            except OSError as e:
                print(f"Failed to delete {path}: {e}")
        else:
            print(f"Account file {path} not found.")

        self.config_file = None

    def cmd_logout(self, args):
        delete = "--delete" in args or "\u2014delete" in args

        if delete:
            self.delete_current_account()

        self.client = None
        self.current_path = ""
        self.clear_cache()
        self.account_type = "personal"
        self._must_exit = False

        print("Logged out.")

    def cmd_exit(self, args):
        delete = "--delete" in args or "\u2014delete" in args

        if delete:
            self.delete_current_account()

        self._must_exit = True
        print("Goodbye")

    def load_account(self, account):
        config = account["data"]
        self.config_file = account["file"]
        self.client = OneDriveClient(config, config_file=self.config_file)
        self.account_type = config.get("type", "personal")
        self.current_path = ""
        self.clear_cache()
        self._must_exit = False

        print(f"Logged in as {config.get('name')} ({self.account_type})")

    def select_account(self, accounts, selection):
        selection = selection.strip()

        if selection.isdigit():
            idx = int(selection) - 1
            if 0 <= idx < len(accounts):
                return accounts[idx]
            print("Invalid account number.")
            return None

        for acc in accounts:
            if acc["name"] == selection:
                return acc

        print(f"Account '{selection}' not found.")
        return None

    def account_menu(self):
        while True:
            print("\n===== OneDrive CLI Account Manager =====")
            print("1. Create new account")
            print("2. Select existing account")
            print("3. Exit")

            choice = input("Choose an option: ").strip()

            if choice == "1":
                try:
                    if self.cmd_login([]):
                        return True
                except Exception as e:
                    print("Error:", e)

            elif choice == "2":
                accounts = list_accounts()

                if not accounts:
                    print("No existing accounts found. Please create one first.")
                    continue

                print("\nExisting accounts:")
                for i, acc in enumerate(accounts, 1):
                    print(f"  {i}. {acc['name']} ({acc['file']})")

                selection = input("Enter account name or number: ").strip()
                if not selection:
                    continue

                account = self.select_account(accounts, selection)
                if account:
                    try:
                        self.load_account(account)
                        return True
                    except Exception as e:
                        print(f"Failed to load account: {e}")

            elif choice == "3":
                return False

            else:
                print("Invalid option. Please choose 1, 2, or 3.")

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

    # ===== 新增：--format 解析与匹配 =====
    @staticmethod
    def parse_format_arg(value):
        """解析 --format 参数，例如 '.txt,.md' 或 'txt,md'"""
        formats = []
        for ext in value.split(","):
            ext = ext.strip()
            if ext:
                if not ext.startswith("."):
                    ext = "." + ext
                formats.append(ext.lower())
        return formats

    @staticmethod
    def match_format(name, formats):
        """如果 formats 为空，则不过滤；否则按扩展名匹配（忽略大小写）"""
        if not formats:
            return True
        return os.path.splitext(name)[1].lower() in formats

    def _filter_files(self, targets, max_depth, format_filters):
        files = []
        for t in targets:
            files.extend(list(self.iter_files(t, max_depth)))

        if format_filters:
            files = [
                f for f in files
                if self.match_format(f.get("name", ""), format_filters)
            ]

        return files

    # ===== 修改：collect_targets 支持 --format =====
    def collect_targets(self, args):
        use_json = False
        max_depth = None
        format_filters = []
        targets = []
        args_copy = args[:]

        if "--depth" in args_copy:
            idx = args_copy.index("--depth")
            try:
                max_depth = int(args_copy[idx + 1])
            except (IndexError, ValueError):
                print("--depth requires an integer")
                return None, None, None, None
            use_json = True
            args_copy = args_copy[:idx] + args_copy[idx+2:]

        if "--format" in args_copy:
            idx = args_copy.index("--format")
            try:
                format_value = args_copy[idx + 1]
            except IndexError:
                print("--format requires a comma-separated list, e.g. .txt,.md")
                return None, None, None, None
            format_filters = self.parse_format_arg(format_value)
            if not format_filters:
                print("--format requires a comma-separated list, e.g. .txt,.md")
                return None, None, None, None
            args_copy = args_copy[:idx] + args_copy[idx+2:]

        # --format 不能单独使用，必须配合 --all / --scope / 文件名
        if format_filters and "--all" not in args_copy and "--scope" not in args_copy and not any(
            a and not a.startswith("--") for a in args_copy
        ):
            print("--format must be used with --all, --scope, or a file name")
            return None, None, None, None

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
                return None, None, None, None
            children = self.get_children()
            targets = children[start:end]
            use_json = True
            args_copy = args_copy[:idx] + args_copy[idx+3:]
        elif args_copy:
            item = self.get_item(args_copy[0])
            targets = [item]

        return targets, use_json, max_depth, format_filters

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
            print("Usage: info <file name/index> | --all | --scope 2 4 [--depth N] [--format .txt,.md]")
            return

        targets, use_json, max_depth, format_filters = self.collect_targets(args)
        if targets is None:
            return

        files = self._filter_files(targets, max_depth, format_filters)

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
            print("Usage: url <file name/index> | --all | --scope 2 4 [--depth N] [--format .txt,.md]")
            return

        targets, use_json, max_depth, format_filters = self.collect_targets(args)
        if targets is None:
            return

        files = self._filter_files(targets, max_depth, format_filters)

        if not files:
            print("No files found")
            return

        if use_json:
            result = []
            for f in files:
                download_url = f.get("@microsoft.graph.downloadUrl")
                share_url = None

                # Business: generate share link automatically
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

            # Business: generate share link automatically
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

    def command_loop(self):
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
            "logout": self.cmd_logout,
            "exit": self.cmd_exit,
        }

        print(f"Account type: {self.account_type}")
        print(f"Cache TTL: {self.cache_ttl}s (use 'refresh' to manually refresh)")
        print("Commands: ls, cd <name/index>, back, pwd, info, url, find, tree, refresh, login, logout, exit")
        print("  url/info --all  - Process all files in current directory")
        print("  url/info --scope 2 4 - Process files from index 2 to 4")
        print("  url/info --depth 3   - Limit recursion depth")
        print("  url/info --format .txt,.md - Filter by file extensions")
        print("  logout                - Logout and return to account selection")
        print("  logout --delete       - Delete current account config, then logout")
        print("  exit                  - Exit CLI")
        print("  exit --delete         - Delete current account config, then exit")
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

            if self._must_exit or self.client is None:
                break

    def run(self):
        while True:
            logged_in = self.account_menu()

            if not logged_in:
                break

            self.command_loop()

            if self._must_exit:
                break

        print("Goodbye")


if __name__ == "__main__":
    OneDriveCLI(cache_ttl=60).run()

import json
import time
import requests
import hashlib
import os
import glob


def is_supported_item(item):
    """
    Check if an item is supported (i.e., not a Personal Vault).
    Returns False for Personal Vault, True otherwise.
    """
    # Check specialFolder first
    special = item.get("specialFolder")
    if special and special.get("name") == "vault":
        return False

    # Compatibility for cases where specialFolder is not returned
    if item.get("name") in ("Personal Vault", "个人保管库", "個人保管庫", "Persönlicher Tresor", "Coffre-fort personnel", "Bóveda personal", "개인 중요 보관소"):
        return False

    return True


ACCOUNT_FIELDS = ("name", "client_id", "tenant", "refresh_token", "type")


def normalize_rel_path(path, is_windows=None):
    """Normalize relative path format for cross-platform comparison"""
    if is_windows is None:
        is_windows = (os.name == "nt")
    path = path.replace("\\", "/")
    if is_windows:
        path = path.lower()
    return path.strip("/")


def collect_local_tree(root):
    """Scan local directory, return file relative path -> size"""
    files = {}
    for dirpath, dirnames, filenames in os.walk(root):
        rel_dir = os.path.relpath(dirpath, root)
        if rel_dir == ".":
            rel_dir = ""
        for name in filenames:
            rel = os.path.join(rel_dir, name).replace("\\", "/")
            if rel:
                full = os.path.join(dirpath, name)
                try:
                    files[normalize_rel_path(rel)] = os.path.getsize(full)
                except OSError:
                    continue
    return files, set()


def collect_onedrive_tree(client, item=None, current_path=""):
    """
    Recursively traverse OneDrive, return file relative path -> size.
    Skips Personal Vault automatically.
    """
    files = {}
    folders = set()
    if item is None:
        children = client.graph_get("me/drive/root/children").get("value", [])
    else:
        children = client.graph_get(
            f"me/drive/items/{item['id']}/children"
        ).get("value", [])

    for child in children:
        # Skip Personal Vault
        if not is_supported_item(child):
            continue

        rel = f"{current_path}/{child['name']}" if current_path else child["name"]
        if "folder" in child:
            folders.add(normalize_rel_path(rel))
            sub_files, sub_folders = collect_onedrive_tree(client, child, rel)
            files.update(sub_files)
            folders.update(sub_folders)
        else:
            files[normalize_rel_path(rel)] = child.get("size", 0)

    return files, folders


def verify_local_binding(client, local_root):
    """
    Compare cloud and local files:
    Returns local_only (local extra), drive_only (cloud extra), size_mismatch (size mismatch)
    """
    local_files, _ = collect_local_tree(local_root)
    drive_files, _ = collect_onedrive_tree(client)

    local_only = []
    drive_only = []
    size_mismatch = []

    for rel in sorted(drive_files):
        if rel not in local_files:
            drive_only.append(rel)
        elif drive_files[rel] != local_files[rel]:
            size_mismatch.append(rel)

    for rel in sorted(local_files):
        if rel not in drive_files:
            local_only.append(rel)

    return local_only, drive_only, size_mismatch


def prompt_bind_local_folder(client, config_file):
    """Prompt to bind a local folder after login, return whether binding succeeded"""
    while True:
        choice = input("Bind local sync folder? (y/N): ").strip().lower()
        if choice not in ("y", "yes"):
            return False

        path = input("Enter local folder absolute path: ").strip().strip('"').strip("'")
        if not os.path.isdir(path):
            print(f"Error: Path does not exist or is not a folder: {path}")
            continue

        print("Comparing cloud and local content...")
        try:
            local_only, drive_only, size_mismatch = verify_local_binding(client, path)
        except Exception as e:
            print(f"Comparison failed: {e}")
            retry = input("Retry (r) / Skip (s)? Default skip: ").strip().lower()
            if retry == "r":
                continue
            return False

        if drive_only or size_mismatch:
            print("Binding failed, the following items do not match:")
            for rel in drive_only:
                print(f"  - Cloud exists but local missing: {rel}")
            for rel in size_mismatch:
                print(f"  - File size mismatch: {rel}")
            retry = input("Retry (r) / Skip (s)? Default skip: ").strip().lower()
            if retry == "r":
                continue
            return False

        if local_only:
            print("\nThe following items exist only locally, not in cloud:")
            for rel in local_only:
                print(f"  - {rel}")
            confirm = input("Are these files you don't want to sync? Confirm to continue binding (y/N): ").strip().lower()
            if confirm not in ("y", "yes"):
                retry = input("Retry (r) / Skip (s)? Default skip: ").strip().lower()
                if retry == "r":
                    continue
                return False

        abs_path = os.path.abspath(path)

        try:
            with open(config_file, "r", encoding="utf-8") as f:
                config = json.load(f)
        except (OSError, json.JSONDecodeError) as e:
            print(f"Failed to read account config: {e}")
            return False

        config["local_folder"] = abs_path
        config["local_folder_ignored"] = local_only

        try:
            with open(config_file, "w", encoding="utf-8") as f:
                json.dump(config, f, indent=2, ensure_ascii=False)
        except OSError as e:
            print(f"Failed to write account config: {e}")
            return False

        client.local_folder = abs_path
        client.local_folder_ignored = local_only
        print(f"Binding successful: {abs_path}")
        return True


def device_code_login(client_id, tenant="common"):
    """Device code flow login, returns refresh_token"""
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
        self.local_folder = config.get("local_folder")
        self.local_folder_ignored = config.get("local_folder_ignored", [])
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

            if self.local_folder is not None:
                config["local_folder"] = self.local_folder
                config["local_folder_ignored"] = self.local_folder_ignored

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

        if prompt_bind_local_folder(self.client, config_file):
            pass
        else:
            print("No local folder bound. Use 'local_folder --edit' to bind one.")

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
        # Filter out Personal Vault and other unsupported items
        self.children_cache = [c for c in data.get("value", []) if is_supported_item(c)]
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
        rel = item.get("_rel_path")
        if rel:
            return rel
        if not self.current_path:
            return item["name"]
        return f"{self.current_path}/{item['name']}"

    def create_share_link(self, item):
        if self.account_type == "personal":
            raise Exception(
                "createLink is not supported for Personal OneDrive accounts. "
                "Please use the 'url' command to get the download URL directly."
            )

        url = f"https://graph.microsoft.com/v1.0/me/drive/items/{item['id']}/createLink"
        body = {"type": "view", "scope": "anonymous"}
        result = self.client.graph_post(url, data=body)
        return result["link"]["webUrl"]

    def iter_files(self, item, max_depth=None, current_depth=0, parent_path=None):
        # If the item itself is Personal Vault, skip it entirely
        if not is_supported_item(item):
            return

        if parent_path is None:
            parent_path = self.current_path

        if "folder" not in item:
            rel = f"{parent_path}/{item['name']}" if parent_path else item["name"]
            item["_rel_path"] = rel
            yield item
            return

        if max_depth is not None and current_depth > max_depth:
            return

        children = self.client.graph_get(
            f"me/drive/items/{item['id']}/children"
        ).get("value", [])

        child_parent = f"{parent_path}/{item['name']}" if parent_path else item["name"]
        for child in children:
            # Filter unsupported items in recursive traversal
            if is_supported_item(child):
                yield from self.iter_files(child, max_depth, current_depth + 1, child_parent)

    @staticmethod
    def parse_format_arg(value):
        """Parse --format argument, e.g. '.txt,.md' or 'txt,md'"""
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
        """If formats is empty, no filtering; otherwise match by extension (case-insensitive)"""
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

    def _sha256_cache_path(self):
        return os.path.join("tmp", "sha256_cache.json")

    def _load_sha256_cache(self):
        try:
            with open(self._sha256_cache_path(), "r", encoding="utf-8") as f:
                return json.load(f)
        except (OSError, json.JSONDecodeError):
            return {}

    def _save_sha256_cache(self, cache):
        try:
            os.makedirs("tmp", exist_ok=True)
            with open(self._sha256_cache_path(), "w", encoding="utf-8") as f:
                json.dump(cache, f, ensure_ascii=False, indent=2)
        except OSError as e:
            print(f"Warning: Could not write sha256 cache: {e}")

    def _compute_sha256(self, file_rel_path, file_size):
        """Compute sha256 from local bound folder, with size + mtime disk cache"""
        if not self.client.local_folder:
            raise Exception("Current account has no local folder bound")

        local_abs = os.path.join(
            self.client.local_folder,
            file_rel_path.replace("/", os.sep)
        )

        if not os.path.isfile(local_abs):
            raise Exception(f"Local file does not exist: {local_abs}")

        actual_size = os.path.getsize(local_abs)
        if actual_size != file_size:
            raise Exception(f"File size mismatch: cloud={file_size}, local={actual_size}")

        mtime = os.path.getmtime(local_abs)

        cache = self._load_sha256_cache()
        folder_cache = cache.get(self.client.local_folder, {})

        cached = folder_cache.get(file_rel_path)
        if cached and cached.get("size") == actual_size and cached.get("mtime") == mtime:
            return cached["sha256"]

        sha256 = hashlib.sha256()
        with open(local_abs, "rb") as f:
            for chunk in iter(lambda: f.read(1024 * 1024), b""):
                sha256.update(chunk)

        digest = sha256.hexdigest()

        folder_cache[file_rel_path] = {
            "size": actual_size,
            "mtime": mtime,
            "sha256": digest,
        }
        cache[self.client.local_folder] = folder_cache
        self._save_sha256_cache(cache)

        return digest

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
            print("Usage: info <file name/index> | --all | --scope 2 4 [--depth N] [--format .txt,.md] [--sha256]")
            return

        use_sha256 = "--sha256" in args or "\u2014sha256" in args
        args = [a for a in args if a not in ("--sha256", "\u2014sha256")]

        if use_sha256 and not (self.client and self.client.local_folder):
            print("Error: Current account has no local folder bound. Cannot compute sha256.")
            print("Hint: Use 'local_folder --edit' to bind one first.")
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
                rel_path = self.resolve_item_full_path(f)
                item = {
                    "name": f.get("name"),
                    "path": rel_path,
                    "size": f.get("size", 0),
                    "lastModifiedDateTime": f.get("lastModifiedDateTime"),
                    "id": f.get("id"),
                    "webUrl": f.get("webUrl"),
                    "downloadUrl": f.get("@microsoft.graph.downloadUrl"),
                }
                drive_id = f.get("parentReference", {}).get("driveId")
                if drive_id:
                    item["permanent"] = f"drives/{drive_id}/items/{f['id']}"

                if use_sha256:
                    try:
                        item["sha256"] = self._compute_sha256(rel_path, f.get("size", 0))
                    except Exception as e:
                        print(f"Warning: {rel_path} - {e}")
                        item["sha256"] = None

                result.append(item)

            with open("output.json", "w", encoding="utf-8") as fp:
                json.dump(result, fp, ensure_ascii=False, indent=2)

            print(f"Exported {len(result)} items to output.json")
            return

        for f in files:
            rel_path = self.resolve_item_full_path(f)
            self.print_item_info(f)
            if use_sha256:
                try:
                    sha256 = self._compute_sha256(rel_path, f.get("size", 0))
                    print(f"SHA256: {sha256}")
                except Exception as e:
                    print(f"SHA256: null (error: {e})")
                print()

    def cmd_url(self, args):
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

        found = False
        for item in data.get("value", []):
            if is_supported_item(item):
                print(item["name"])
                found = True

        if not found:
            print("No matching files found")

    def cmd_tree(self, args):
        # Parse --depth argument if present
        max_depth = None
        args_copy = args[:]

        if "--depth" in args_copy:
            idx = args_copy.index("--depth")
            try:
                max_depth = int(args_copy[idx + 1])
            except (IndexError, ValueError):
                print("--depth requires an integer")
                return
            args_copy = args_copy[:idx] + args_copy[idx+2:]

        self._tree(self.current_path, "", max_depth)

    def _tree(self, path, prefix, max_depth=None, current_depth=0):
        if max_depth is not None and current_depth > max_depth:
            return

        if not path:
            url = "https://graph.microsoft.com/v1.0/me/drive/root/children"
        else:
            url = f"https://graph.microsoft.com/v1.0/me/drive/root:/{path}:/children"

        children = self.client.graph_get(url).get("value", [])
        # Filter out unsupported items (Personal Vault)
        folders = [c for c in children if "folder" in c and is_supported_item(c)]

        for index, child in enumerate(folders):
            child_path = f"{path}/{child['name']}" if path else child["name"]
            branch = "├── " if index < len(folders) - 1 else "└── "
            print(prefix + branch + child["name"])
            self._tree(child_path, prefix + ("│   " if index < len(folders) - 1 else "    "), max_depth, current_depth + 1)

    def cmd_refresh(self, args):
        self.clear_cache()
        self.get_children(force_refresh=True)
        print("Cache refreshed")

    def cmd_local_folder(self, args):
        if not self.config_file:
            print("Please login first")
            return

        if "--reset" in args or "\u2014reset" in args:
            if not self.client.local_folder:
                print("No local folder is currently bound")
                return

            try:
                with open(self.config_file, "r", encoding="utf-8") as f:
                    config = json.load(f)
                config.pop("local_folder", None)
                config.pop("local_folder_ignored", None)
                with open(self.config_file, "w", encoding="utf-8") as f:
                    json.dump(config, f, indent=2, ensure_ascii=False)
            except (OSError, json.JSONDecodeError) as e:
                print(f"Failed to update account config: {e}")
                return

            self.client.local_folder = None
            self.client.local_folder_ignored = []
            print("Local folder binding cleared")
            return

        if "--edit" in args or "\u2014edit" in args:
            old_binding = self.client.local_folder
            old_ignored = self.client.local_folder_ignored

            print("Starting local folder binding...")
            if prompt_bind_local_folder(self.client, self.config_file):
                print("Binding updated")
            else:
                self.client.local_folder = old_binding
                self.client.local_folder_ignored = old_ignored
                if old_binding:
                    print(f"Binding not completed, kept original binding: {old_binding}")
                else:
                    print("Binding not completed, no local folder bound")
            return

        if self.client.local_folder:
            print(f"Current bound local folder: {self.client.local_folder}")
            if self.client.local_folder_ignored:
                print(f"Ignored files ({len(self.client.local_folder_ignored)} items):")
                for rel in self.client.local_folder_ignored:
                    print(f"  - {rel}")
        else:
            print("No local folder bound. Use 'local_folder --edit' to bind one.")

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
            "local_folder": self.cmd_local_folder,
        }

        print(f"Account type: {self.account_type}")
        print(f"Cache TTL: {self.cache_ttl}s (use 'refresh' to manually refresh)")
        print("Commands: ls, cd <name/index>, back, pwd, info, url, find, tree, refresh, login, logout, exit, local_folder")
        print("  url/info --all  - Process all files in current directory")
        print("  url/info --scope 2 4 - Process files from index 2 to 4")
        print("  url/info --depth 3   - Limit recursion depth")
        print("  url/info --format .txt,.md - Filter by file extensions")
        print("  info --sha256         - Add SHA256 from local bound folder")
        print("  local_folder          - Show local folder binding")
        print("  local_folder --edit   - Bind/rebind local folder")
        print("  local_folder --reset  - Clear local folder binding")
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

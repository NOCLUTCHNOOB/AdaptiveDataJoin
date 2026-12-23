import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import msal
import requests

logger = logging.getLogger(__name__)

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
SIMPLE_UPLOAD_LIMIT_BYTES = 4 * 1024 * 1024  # 4 MB
CHUNK_SIZE_BYTES = 320 * 1024 * 10  # 3.2 MB (must be a multiple of 320 KiB)
DEFAULT_SCOPES = ["Files.ReadWrite", "Mail.Send"]


@dataclass(frozen=True)
class UploadResult:
    item_id: str
    remote_path: str
    web_url: str
    share_link: str


class GraphAuthClient:
    """Acquires and caches Microsoft Graph OAuth tokens using MSAL Device Code Flow."""

    def __init__(
        self,
        client_id: str,
        tenant_id: str = "common",
        scopes: Optional[list[str]] = None,
        token_cache_path: str | Path = ".msal_token_cache.bin",
    ) -> None:
        if not client_id:
            raise ValueError("AZURE_CLIENT_ID is required for Microsoft Graph auth.")

        self.client_id = client_id
        self.authority = f"https://login.microsoftonline.com/{tenant_id}"
        self.scopes = scopes or DEFAULT_SCOPES
        self.cache_path = Path(token_cache_path)

        self._cache = msal.SerializableTokenCache()
        if self.cache_path.exists():
            self._cache.deserialize(self.cache_path.read_text(encoding="utf-8"))

        self._app = msal.PublicClientApplication(
            client_id=self.client_id,
            authority=self.authority,
            token_cache=self._cache,
        )

    def _persist_cache(self) -> None:
        if self._cache.has_state_changed:
            self.cache_path.write_text(self._cache.serialize(), encoding="utf-8")

    def get_access_token(self) -> str:
        accounts = self._app.get_accounts()
        if accounts:
            result = self._app.acquire_token_silent(self.scopes, account=accounts[0])
            if result and "access_token" in result:
                self._persist_cache()
                return result["access_token"]

        flow = self._app.initiate_device_flow(scopes=self.scopes)
        if "user_code" not in flow:
            raise RuntimeError(f"Failed to initiate device flow: {flow}")

        logger.info("Microsoft Graph authentication required.")
        print(f"\n{flow['message']}\n")

        result = self._app.acquire_token_by_device_flow(flow)
        if "access_token" not in result:
            error_msg = result.get("error_description") or str(result)
            raise RuntimeError(f"Authentication failed: {error_msg}")

        self._persist_cache()
        return result["access_token"]


class OneDriveUploader:
    """Uploads consolidated workbooks to OneDrive and generates sharing links."""

    def __init__(self, access_token: str, timeout: int = 60) -> None:
        self._headers = {"Authorization": f"Bearer {access_token}"}
        self._timeout = timeout

    def upload_and_share(
        self,
        local_file: str | Path,
        remote_folder: str = "AdaptiveDataJoinReports",
        link_scope: str = "organization",
    ) -> UploadResult:
        path = Path(local_file)
        if not path.exists():
            raise FileNotFoundError(f"Cannot upload missing file: {path}")

        remote_path = f"{remote_folder.strip('/')}/{path.name}"
        file_size = path.stat().st_size

        if file_size <= SIMPLE_UPLOAD_LIMIT_BYTES:
            item_data = self._simple_upload(path, remote_path)
        else:
            item_data = self._chunked_upload(path, remote_path, file_size)

        item_id = item_data["id"]
        web_url = item_data.get("webUrl", "")
        share_link = self._create_sharing_link(item_id, link_scope)

        logger.info("Uploaded '%s' to OneDrive (item_id=%s).", path.name, item_id)
        return UploadResult(
            item_id=item_id,
            remote_path=remote_path,
            web_url=web_url,
            share_link=share_link,
        )

    def _simple_upload(self, path: Path, remote_path: str) -> dict:
        url = f"{GRAPH_BASE_URL}/me/drive/root:/{remote_path}:/content"
        headers = {
            **self._headers,
            "Content-Type": (
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
        }
        with path.open("rb") as fh:
            response = requests.put(
                url, headers=headers, data=fh, timeout=self._timeout
            )
        response.raise_for_status()
        return response.json()

    def _chunked_upload(self, path: Path, remote_path: str, file_size: int) -> dict:
        session_url = (
            f"{GRAPH_BASE_URL}/me/drive/root:/{remote_path}:/createUploadSession"
        )
        session_resp = requests.post(
            session_url,
            headers={**self._headers, "Content-Type": "application/json"},
            json={"item": {"@microsoft.graph.conflictBehavior": "replace"}},
            timeout=self._timeout,
        )
        session_resp.raise_for_status()
        upload_url = session_resp.json()["uploadUrl"]

        final_item: Optional[dict] = None
        with path.open("rb") as fh:
            offset = 0
            while offset < file_size:
                chunk = fh.read(CHUNK_SIZE_BYTES)
                end = offset + len(chunk) - 1
                chunk_headers = {
                    "Content-Length": str(len(chunk)),
                    "Content-Range": f"bytes {offset}-{end}/{file_size}",
                }
                resp = requests.put(
                    upload_url,
                    headers=chunk_headers,
                    data=chunk,
                    timeout=self._timeout,
                )
                resp.raise_for_status()
                if resp.status_code in (200, 201):
                    final_item = resp.json()
                offset += len(chunk)

        if not final_item:
            raise RuntimeError("Chunked upload finished without returning item metadata.")
        return final_item

    def _create_sharing_link(self, item_id: str, scope: str) -> str:
        url = f"{GRAPH_BASE_URL}/me/drive/items/{item_id}/createLink"
        payload = {"type": "view", "scope": scope}
        response = requests.post(
            url,
            headers={**self._headers, "Content-Type": "application/json"},
            json=payload,
            timeout=self._timeout,
        )
        response.raise_for_status()
        return response.json()["link"]["webUrl"]
import json
import logging
import requests

from uuid import uuid4

class ClientJupyterKernel:
    def __init__(self, url, mount_dir):
        base = url if url.startswith(('http://', 'https://')) else f'http://{url}'
        self.url = base.rstrip('/') + '/execute'
        
        self.mount_dir = mount_dir
        self.conv_id = uuid4().hex
        self._used = False
        self._closed = False

    def execute(self, code):
        if self._closed:
            raise RuntimeError("Executor session is closed")
        self._used = True
        payload = {"convid": self.conv_id, "mount_dir": self.mount_dir, "code": code}
        response = requests.post(self.url, json=payload, timeout=(10, 180))
        response.raise_for_status()
        response_data = response.json()
        return response_data["result"]

    def close(self):
        if self._closed:
            return True
        if not self._used:
            self._closed = True
            return True
        try:
            response = requests.post(
                self.url.rsplit('/', 1)[0] + '/close',
                json={"convid": self.conv_id}, timeout=(5, 75),
            )
            response.raise_for_status()
        except requests.RequestException:
            # Preserve the task result/exception and leave idle cleanup as a
            # fallback. A failed close remains retryable by this client.
            logging.exception("Failed to close executor session %s", self.conv_id)
            return False
        self._closed = True
        return True

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_value, traceback):
        self.close()

def extract_code(response):
    if response.find('```python') != -1:
        code = response[response.find('```python') + len('```python'):]
        code = code[:code.find('```')].lstrip('\n').rstrip('\n')
    else:
        code = response
    return code

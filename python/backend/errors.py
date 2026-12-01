from typing import Optional

SIDECAR_VERSION = "1.0.0"


class RpcError(Exception):

    def __init__(self, code: str, message: str, step: Optional[int] = None):
        super().__init__(message)
        self.code = code
        self.message = message
        self.step = step

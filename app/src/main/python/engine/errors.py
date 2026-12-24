class FormattingError(Exception):
    code = "FORMAT_ERROR"
    status = 422

    def __init__(self, message: str, *, code: str | None = None, status: int | None = None, detail: str | None = None):
        super().__init__(message)
        self.message = message
        if code:
            self.code = code
        if status:
            self.status = status
        self.detail = detail

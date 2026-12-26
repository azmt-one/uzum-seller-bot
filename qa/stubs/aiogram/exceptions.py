class TelegramBadRequest(Exception):
    pass


class TelegramForbiddenError(Exception):
    pass


class TelegramAPIError(Exception):
    pass


class TelegramRetryAfter(TelegramAPIError):
    def __init__(self, method, message, retry_after):
        super().__init__(message)
        self.retry_after = retry_after

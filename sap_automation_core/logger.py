import logging

class CustomLogger:
    def __init__(self, name):
        self.logger = logging.getLogger(name)
        self.logger.setLevel(logging.INFO)
        
        # Clear existing handlers to prevent duplicates
        if self.logger.hasHandlers():
            self.logger.handlers.clear()
            
        handler = logging.StreamHandler()
        formatter = logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s', datefmt='%Y-%m-%d %H:%M:%S')
        handler.setFormatter(formatter)
        self.logger.addHandler(handler)

    @property
    def logger_instance(self):
        return self.logger

    def info(self, msg):
        self.logger.info(msg)

    def warning(self, msg):
        self.logger.warning(msg)

    def error(self, msg):
        self.logger.error(msg)

# Match original code which references self.log.logger (for passing it to SapGui)
class LegacyLoggerWrapper:
    def __init__(self, name):
        self._wrapper = CustomLogger(name)
        # Exposure of .logger attribute for compatibility
        self.logger = self._wrapper.logger

    def info(self, msg):
        self._wrapper.info(msg)

    def warning(self, msg):
        self._wrapper.warning(msg)

    def error(self, msg):
        self._wrapper.error(msg)

def LOGGER(name):
    return LegacyLoggerWrapper(name)

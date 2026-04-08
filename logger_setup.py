# logger_setup.py
# Centralized logging configuration with timestamped log files

import os
import sys
import logging
import config


def setup_logging():
    """
    Set up logging with both console and file handlers.
    Creates a timestamped log file in the logs folder.
    Returns the root logger.
    """
    os.makedirs(config.LOG_DIR, exist_ok=True)

    log_filename = config.LOG_FILE_PATTERN.format(timestamp=config.RUN_TIMESTAMP)
    log_file_path = os.path.join(config.LOG_DIR, log_filename)

    root_logger = logging.getLogger()
    root_logger.setLevel(getattr(logging, config.LOG_LEVEL))

    root_logger.handlers = []

    formatter = logging.Formatter(
        config.LOG_FORMAT,
        datefmt=config.LOG_DATE_FORMAT
    )

    if config.LOG_TO_CONSOLE:
        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setLevel(getattr(logging, config.LOG_LEVEL))
        console_handler.setFormatter(formatter)
        root_logger.addHandler(console_handler)

    if config.LOG_TO_FILE:
        file_handler = logging.FileHandler(log_file_path, encoding='utf-8')
        file_handler.setLevel(getattr(logging, config.LOG_LEVEL))
        file_handler.setFormatter(formatter)
        root_logger.addHandler(file_handler)

    for noisy in (
        'selenium', 'selenium.webdriver', 'urllib3',
        'urllib3.connectionpool', 'undetected_chromedriver', 'websocket',
    ):
        logging.getLogger(noisy).setLevel(logging.WARNING)

    root_logger.info("=" * 60)
    root_logger.info("Logging initialized")
    root_logger.info(f"Log file      : {log_file_path}")
    root_logger.info(f"Log level     : {config.LOG_LEVEL}")
    root_logger.info(f"Run timestamp : {config.RUN_TIMESTAMP}")
    root_logger.info("=" * 60)

    return root_logger


if __name__ == '__main__':
    logger = setup_logging()
    logger.debug("debug message")
    logger.info("info message")
    logger.warning("warning message")
    logger.error("error message")

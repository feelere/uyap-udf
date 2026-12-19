"""Paket günlükçüsü (package logger)."""
import logging

logger = logging.getLogger("uyap_udf")
logger.addHandler(logging.NullHandler())

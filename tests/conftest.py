"""Set up before any test module imports the app: the tests log to a temporary folder of their own, never to the real
logs/warehouse.log (their thousands of runs on sample files filled the Logs page and buried the real ones)."""
import os
import tempfile

os.environ['WAREHOUSE_LOG_DIR'] = tempfile.mkdtemp(prefix='warehouse-test-logs-')

"""Set up before any test module imports the app: the tests log to a temporary folder of their own, never to the real
logs/warehouse.log (their thousands of runs on sample files filled the Logs page and buried the real ones)."""
import os
import tempfile

os.environ['WAREHOUSE_LOG_DIR'] = tempfile.mkdtemp(prefix='warehouse-test-logs-')
# The NZ region codes Update in bulk learns (engine/addresses/nz_regions.py): a copy of the tests' own
os.environ['WAREHOUSE_NZ_REGION_CODES'] = os.path.join(tempfile.mkdtemp(prefix='warehouse-test-data-'), 'nz_region_codes.json')

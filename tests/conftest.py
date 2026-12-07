import os

# Tests run against the sample configuration, never the private light/config_local.py
os.environ["LIGHT_IGNORE_LOCAL_CONFIG"] = "1"

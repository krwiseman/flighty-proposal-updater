import os

# Paths and options for Flighty proposal updater
WORD_DOC_PATH = "TOURCODE Air Overview United Origin to Destination Domestic.docx"

# None uses default local macOS Flighty DB path.
# Set to an absolute path if you want to override.
FLIGHTY_DB_PATH = os.path.expanduser(
    "~/Library/Containers/com.flightyapp.flighty/Data/Documents/MainFlightyDatabase.db"
)

# Polling configuration
POLL_TIMEOUT_SECONDS = 60
POLL_INTERVAL_SECONDS = 3

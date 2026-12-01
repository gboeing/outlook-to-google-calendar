# outlook
outlook_client_id = "your-client-id-here"
outlook_client_secret = "your-client-secret-here"
outlook_tenant_id = "your-tenant-id-here"
outlook_redirect_uri = "http://localhost:8400/"
outlook_scopes = ["calendar"]
outlook_token_path = "./src/credentials/"
outlook_token_filename = "outlook_token.txt"
previous_days = 40  # retrieve this many past days of events
future_days = 365  # retrieve this many future days of events

# google
google_token_path = "./src/credentials/google_token.pickle"
google_calendar_id = "your-calendar-id-here@group.calendar.google.com"

# misc
events_ts_json_path = "./src/events_ts.json"
pause = 0.1
force = False  # force full run even if no changes

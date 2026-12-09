Google OAuth 2.0 + Gmail API Example (VB6)
-------------------------------------------

No extra OCX files or paid ActiveX wrappers needed - just built-in Windows
WinHTTP 5.1 and standard Windows APIs.

Reference Docs:
https://www.emailarchitect.net/easendmail/ex/b/20.aspx
https://support.google.com/googleapi/answer/7037264?hl=en&ref_topic=7013279

Google Cloud Setup:
1. Open https://console.cloud.google.com/ and create or select a project.
2. Go to APIs & Services -> Library, search for "Gmail API", and click Enable.
3. Go to Google Auth platform (or APIs & Services -> OAuth consent screen):
   - Pick "External" (for personal Gmail accounts) and fill in the app name and support email.
   - Under Audience / Test users, add your own Gmail address. While the app stays in
     Testing mode, Google blocks any account not on this list with 403 access_denied.
4. Go to Clients (or Credentials -> Create Credentials -> OAuth client ID):
   - Desktop app (recommended): works out of the box with http://localhost:8888.
   - Web application: add http://localhost:8888 under Authorized redirect URIs
     (use http://, not https://).
5. Download the JSON file to this folder and rename it "env.json"
   (see env.example.json for the format). Do not commit or share your real env.json.

Running the App:
1. Start the app and check that your Client ID and Redirect URI loaded from env.json.
2. Click "Launch OAuth 2.0 Browser Request" and approve access in your browser.
   Once the browser shows success, close that tab and return to the app.
3. Click "Send Email" to send a plain text or HTML email with optional CC and attachments.

Swapping Credentials:
After the first run, the app caches your Client ID, Client Secret, and tokens in the
Windows Registry. If you replace env.json later (or see deleted_client), click
"Reload env.json" at the top of the main form to load the new config and clear old tokens.

What's Included:
- PKCE (S256) and state check on the local OAuth callback
- Windows DPAPI encryption for saved tokens and client secret in the registry
- Supports both Desktop ("installed") and Web ("web") env.json config files
- Auto-refresh before token expiry or on HTTP 401, plus Refresh and Revoke buttons
- UTF-8 headers/bodies, Base64URL encoding, local timezone Date header, HTML, and attachments

# VB6 Google OAuth 2.0 & Gmail API Example

A Visual Basic 6 example showing the desktop OAuth 2.0 loopback flow and sending email through the Gmail REST API. No extra OCX controls or paid ActiveX wrappers are required - it only uses built-in Windows WinHTTP 5.1 and standard Windows APIs.

## Features

- **OAuth 2.0 Loopback Flow with PKCE (`S256`) & State Check:** Launches your default browser, listens on `127.0.0.1` for the redirect callback, verifies the `state` value, and exchanges the authorization code with a PKCE `code_verifier`.
- **Encrypted Token Storage:** Client secret, access token, refresh token, and auth code are encrypted via Windows DPAPI before saving to the registry (with fallback support for older unencrypted registry values).
- **Desktop & Web Credential Config:** Parses both `"installed"` (Desktop app) and `"web"` (Web application) Google Cloud `env.json` files.
- **Token Lifecycle Controls:** Refreshes expired access tokens automatically before sending or on HTTP `401`, plus UI buttons for manual **Refresh Token**, **Revoke / Sign Out**, and **Reload env.json**.
- **Gmail Compose & MIME Support:** Sends plain text or HTML messages with optional CC, UTF-8 subjects/bodies, local timezone `Date` headers, Base64URL payloads, and multiple file attachments using the native Windows file picker.

## Project Files

| File | Purpose |
| :--- | :--- |
| `prjGoogleOAuth2.vbp` | VB6 project file |
| `frmGoogle.frm` | Main window for credentials, token status, OAuth launch, refresh/revoke, and debug log |
| `frmWebServer.frm` | Temp local HTTP listener on `127.0.0.1` that catches the OAuth redirect |
| `frmEmail.frm` | Compose dialog for recipient, CC, subject, plain/HTML body, and attachments |
| `modGoogle.bas` | OAuth URL builder, token exchange/refresh/revoke, MIME builder, and Gmail API calls |
| `modCrypto.bas` | Windows RNG, SHA-256, PKCE, state nonce, and DPAPI encrypt/decrypt helpers |
| `modHelper.bas` | Browser launcher, UTF-8/Base64/Base64URL/URL encoding, RFC 2822 dates, and file dialog |
| `cAsyncSocket.cls` | Async WinSock wrapper by wqweto (`VbAsyncSocket`, MIT license) |
| [`JSonFast.cls`](https://github.com/Lewis-Miller/vb6-json-fast) | Fast VB6 JSON parser |
| [`JSonWrite.cls`](https://github.com/Lewis-Miller/vb6-json-fast) | Fast VB6 JSON writer |
| `success.html` / `failure.html` | Callback pages shown in the browser after authorization |
| `env.example.json` | Sample OAuth config template (copy/rename your downloaded Google JSON to `env.json`) |

## Google Cloud Console Setup

1. Open [Google Cloud Console](https://console.cloud.google.com/) and create or select a project.
2. Go to **APIs & Services -> Library**, search for **Gmail API**, and click **Enable**.
3. Go to **Google Auth platform** (or **APIs & Services -> OAuth consent screen**):
   - Choose **External** (for personal Gmail accounts) and fill in the app name and support email.
   - Under **Audience / Test users**, add your own Gmail address. While the app is in Testing mode, Google blocks any account not listed here with `403 access_denied`.
4. Go to **Clients** (or **Credentials -> Create Credentials -> OAuth client ID**):
   - **Desktop app** (recommended): Works out of the box with `http://localhost:8888`.
   - **Web application**: Add `http://localhost:8888` under **Authorized redirect URIs** (use `http://`, not `https://`).
5. Download the credential JSON file into the project folder and rename it to `env.json` (see `env.example.json` for the expected format). Never commit or share your real `env.json`.

## Running & Swapping Credentials

1. Open `prjGoogleOAuth2.vbp` in VB6 (or compile it) and run the app. On first run it reads `env.json` automatically.
2. Click **Launch OAuth 2.0 Browser Request** and approve access in the browser. Once `success.html` appears, close that tab and return to the app.
3. Click **Send Email** to compose and send an email via Gmail.
4. After first run, config and tokens are cached in the Windows Registry. If you swap `env.json` later (or hit `deleted_client`), click **Reload env.json** at the top of the main form to load the new credentials and clear old tokens.

## Credits

- **VbAsyncSocket (`cAsyncSocket.cls`)** by [wqweto](https://github.com/wqweto/VbAsyncSocket) (MIT License)

# GenOffice Privacy

Last updated: December 21, 2026

GenOffice opens, edits, and saves documents locally. Document editing does not
upload files to GenOffice. AI features require a network connection and send
requests only when you use them.

## Search reranking (off by default)

File search runs on this device: the index is built from your local files, is
queried locally, and is never uploaded. If you turn on **Jev search
reranking** in Settings, a search with two or more hits whose judgement is not
already cached also sends one request to the decision-model endpoint you
selected. That request contains:

- the query text
- up to 20 excerpts (at most 1,200 characters each), with each excerpt's file
  name and the name of its parent folder

Excerpts are document content, so they leave the device whenever reranking is
enabled. The request is capped at 24 KB and the reply at 1 MB; judgements are
cached in memory for 30 minutes. If the endpoint fails or times out, the local
ranking is used unchanged.

Selecting a local endpoint — Kev, Rizzo Flow, or a custom URL on this machine —
keeps that request on the device. A custom URL pointing at a server you host
sends the excerpts to that server instead of a vendor. Turning **Jev search
reranking** off stops these requests entirely.

## Voice control (experimental, off by default)

Voice control is off until you turn it on under **Settings → General**. While
its window is listening, it sends data to the services it runs on: Genspark
when you are signed in, or the speech and model endpoints you set under
**Voice control models**.

- **Microphone audio** goes to the speech recognition service while voice
  control is listening. Telling speech from other sound is done on this device,
  and GenOffice keeps no recording.
- **Each command** goes to the model as text, together with what the command
  needs to be carried out: the open document's content, any file or screenshot
  you put with the command, and, when the command involves another application
  or the screen, the text and controls of that application's window and
  pictures of the screen. The clipboard's text is sent only when a command
  reads it.
- **Each spoken reply** is sent as text to the speech service that voices it.

Voice control acts on this computer with the permissions you grant it
(Accessibility and Screen Recording on macOS). What it reads off a web page, a
document or another application's window is content it works from, and such
content can try to steer it. Actions that send, delete, pay or overwrite a file
wait for your spoken yes, and Esc, the top-left screen corner, the Stop button
or saying stop ends a command; watch what it does in applications that hold
anything you would not want sent or changed.

A log of commands stays on this device, in `voice-log.jsonl` in the
application's data folder: what was heard, what was replied, and the steps
taken, without clipboard contents. It is kept to about 2 MB, is never uploaded,
and can be deleted at any time.

## Usage analytics

Usage analytics is enabled by default in packaged official builds, including
the initial app launch before the onboarding notice is shown. Onboarding
explains what is collected and where to turn it off.

You can disable reporting at any time under **Settings → General → Send
anonymous usage statistics**. An explicit opt-out is remembered and stops all
subsequent analytics events.

### Events and parameters

When enabled, the app sends these events:

- `install_first_launch` — marks the first analytics-enabled use of a newly
  assigned anonymous `client_id`; used for retention cohorts
- `app_launch` — no event-specific parameter
- `file_open` — `ext`, the file extension such as `docx` or `xlsx`
- `file_new` — `kind`, one of `docx`, `xlsx`, `pptx`, `md`, or `pdf`
- `voice_control_on` — sent at launch while the experimental voice control
  setting is on, and when it is turned on; no event-specific parameter
- `login_click` — no event-specific parameter
- `login_success` — no event-specific parameter

Every event includes:

- `app_version`
- `platform`
- `os_version`
- `ui_lang`
- a per-process `session_id` derived from the process start time
- `engagement_time_msec` with the fixed value `100`

When available, the payload also includes `country_id`, the two-letter country
code from the operating system's regional locale. This can differ from the
user's physical location.

The Google Analytics 4 payload also uses a random install UUID as `client_id`.
The country code is sent through GA4's country-only `user_location` field; the
app does not send a city or region. Neither identifier is a Genspark account or
email address.

## Network information

Events are sent to Google Analytics 4 using the Measurement Protocol over
HTTPS. As the HTTPS recipient, Google necessarily sees the connection's public
IP address and transport metadata, and may use them for coarse geolocation and
security or spam-abuse processing. GenOffice does not add an IP address to the
event payload.

## Data not collected by analytics

GenOffice analytics never sends:

- document content
- file names
- file paths
- Genspark account identity
- email addresses

The analytics metadata is injected only into packaged official builds and is
not part of this repository. Source builds and forks without that packaged
metadata install a no-op tracker and send no usage analytics; all features work
the same.

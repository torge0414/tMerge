# Privacy Policy

**tMerge** is an open-source, offline-first Windows desktop application for comparing and merging Excel files.

## Data Collection & Telemetry

- **No telemetry or analytics**: tMerge does not collect, track, store, or transmit any usage analytics, crash reports, or personal data to the author or any third party.
- **Local spreadsheet processing**: All Excel (`.xlsx`, `.xls`, `.csv`) files opened, compared, and exported by tMerge are processed strictly locally on your computer. Spreadsheet contents are never uploaded to any remote server.
- **Local preferences & cache**: tMerge stores lightweight local preferences (such as theme selection and last opened directory) under `%APPDATA%\tMerge` and temporary SVN revision cache data under `%LOCALAPPDATA%\tMerge\svn-cache`. These files remain strictly on your device.

## Network Communications

tMerge only initiates network requests in the following limited cases:

1. **Application update checks**: On startup and periodically while running, tMerge queries the public GitHub Releases API (`https://api.github.com/repos/torge0414/tMerge/releases/latest`) to check whether a newer release is available. Only when you explicitly click the update button does tMerge download the release binary from `github.com`.
2. **Local SVN integration (optional)**: When an opened spreadsheet resides inside a local Subversion (SVN) working copy and you hover over diff options to inspect commit history, tMerge invokes your locally installed `svn` command-line client. Any network access performed by `svn` communicates solely with your own configured SVN repository.

## Contact

If you have questions about this privacy policy, please open an issue at [https://github.com/torge0414/tMerge/issues](https://github.com/torge0414/tMerge/issues).

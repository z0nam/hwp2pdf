# hwp2pdf

Windows + Hancom Office COM 자동화를 사용하는 HWP/HWPX -> PDF/DOCX/HWPX GUI/CLI 변환기입니다.
macOS에서는 같은 앱이 한컴오피스가 설치된 Windows **변환 서버**에 붙어서 동작합니다.

This is a GUI/CLI converter that uses Hancom Office COM automation to convert HWP/HWPX files to
PDF, DOCX, or HWPX. On Windows it drives the locally installed Hancom Office; on macOS the same app talks
to a Windows **conversion server** over HTTP.

## 주요 기능 / Features

- HWP/HWPX 파일을 PDF 또는 DOCX로, HWP 파일을 HWPX로 단일 파일 또는 폴더 일괄 변환
- GUI와 명령줄 CLI 지원
- 출력 형식 PDF/DOCX/HWPX 복수 선택
- 기본 한국어 UI/로그와 영어 전환
- GitHub Releases 기반 하루 1회 자동 업데이트 확인과 새 버전 직접 다운로드 버튼
- 하위 폴더 포함/제외
- 기존 PDF 덮어쓰기 또는 건너뛰기
- 저장 전 한쪽 보기 강제 적용 옵션
- 한컴 확인/오류 대화상자 자동 확인 후 실패 파일은 로그에 기록
- 안전한 임시 폴더 변환 모드
- 변환 결과 CSV 로그 생성
- 한컴오피스 또는 변환 서버를 시작할 수 없을 때 rhwp로 PDF 비상 변환(선택 기능, 근사 품질)
- macOS 앱: Windows 변환 서버(Tailscale/LAN/VM)에 연결해 동일한 UI로 변환
- Windows 변환 서버 모드(`hwp2pdf-cli serve`)와 공유 폴더 경로 전달 지원

- Convert one HWP/HWPX file or batch convert a folder to PDF or DOCX, and HWP to HWPX
- GUI and command-line CLI support
- Select any combination of PDF, DOCX, and HWPX outputs
- Korean UI/logs by default with an English switch
- Automatic daily update check through GitHub Releases with a direct download button when a newer version exists
- Include or exclude subfolders
- Overwrite or skip existing output files
- Option to force one-page view before export
- Auto-confirm Hancom confirmation/error dialogs and log failed files
- Safe temporary local conversion mode
- CSV conversion log
- Optional approximate PDF fallback with rhwp when local Hancom Office or the conversion server cannot start
- macOS app that converts through a Windows conversion server over Tailscale, LAN or a local VM
- Windows conversion server mode (`hwp2pdf-cli serve`) with optional shared-folder passthrough

## 프로젝트 정보 / Project Info

- License: MIT
- Maintainer: Namun Cho
- Contributors: Namun Cho, OpenAI Codex. See [CONTRIBUTORS.md](CONTRIBUTORS.md).
- Issues: <https://github.com/z0nam/hwp2pdf/issues>
- Releases: <https://github.com/z0nam/hwp2pdf/releases>

- 라이선스: MIT
- 관리자: Namun Cho
- 기여자: Namun Cho, OpenAI Codex. [CONTRIBUTORS.md](CONTRIBUTORS.md)를 참고하세요.
- 이슈: <https://github.com/z0nam/hwp2pdf/issues>
- 릴리스: <https://github.com/z0nam/hwp2pdf/releases>

## 요구 사항 / Requirements

**Windows (로컬 변환)**

- Windows
- 한컴오피스 한글 설치
- 일반 사용자는 Python 설치가 필요 없습니다. 배포용 zip에 포함된 `hwp2pdf.exe`를 실행하면 됩니다.

**macOS (원격 변환)**

- macOS 11 이상
- 한컴오피스가 설치된 Windows 컴퓨터에서 `hwp2pdf-cli serve` 실행 중일 것
  (설정 방법: [docs/remote-server.md](docs/remote-server.md))
- mac에 설치된 한컴오피스(HwpMac2014 등)는 사용하지 않습니다 — AppleScript 사전도
  CLI 변환 진입점도 없어 자동화가 불가능합니다.

**Linux (원격 변환)**

- Ubuntu 22.04+ 또는 호환 배포판
- 한컴오피스가 설치된 Windows 컴퓨터에서 `hwp2pdf-cli serve` 실행 중일 것
  (또는 `--rhwp-fallback` 로컬 변환)

**Windows (local conversion)**

- Windows
- Hancom Office Hangul installed
- Normal users do not need to install Python. Run `hwp2pdf.exe` from the distributed zip package.

**macOS (remote conversion)**

- macOS 11 or newer
- A Windows machine with Hancom Office running `hwp2pdf-cli serve`
  (see [docs/remote-server.md](docs/remote-server.md))
- A locally installed Hancom Office for Mac is *not* used: it exposes neither an AppleScript
  dictionary nor a command-line conversion entry point, so it cannot be automated.

**Linux (remote conversion)**

- Ubuntu 22.04+ or compatible distribution
- A Windows machine with Hancom Office running `hwp2pdf-cli serve` (or use `--rhwp-fallback` for local fallback)

개발자 또는 소스 실행 사용자는 Python 3.10+가 필요합니다. Windows에서는 `pywin32`,
macOS에서는 Tk 8.6 이상을 갖춘 파이썬(python.org 빌드 또는 `brew install python-tk@3.13`)이 필요합니다.
Apple 기본 `/usr/bin/python3`는 Tk 8.5라 화면이 깨집니다.

Developers or source users need Python 3.10+. On Windows that means `pywin32`; on macOS it means a
Python with Tk 8.6 or newer (a python.org build, or `brew install python-tk@3.13`). Apple's
`/usr/bin/python3` ships Tk 8.5 and renders badly.

한컴 COM 등록이 깨진 경우 관리자 권한 셸에서 Hancom의 `Hwp.exe -regserver`를 한 번 실행하세요.

If COM registration fails, run Hancom's `Hwp.exe -regserver` once from an elevated shell.

## 테스트 환경 / Tested Environment

현재 배포 파일은 아래 환경에서 실행과 기본 GUI 동작을 확인했습니다.

- Windows 11
- Hancom Office Hangul / HWP 2022
- Python 3.12.10 build environment
- pywin32 311
- Hancom Office Hangul installed with `HWPFrame.HwpObject` COM automation available

macOS 클라이언트 / macOS client:

- macOS 26 (Apple Silicon), Tcl/Tk 9.0, tkinterdnd2 drag and drop working
- Conversion server reached over Tailscale

The current release was tested for launch and basic GUI behavior in the environment above.

If the app does not work in another Windows or Hancom Office environment, please report the Windows
version, Hancom Office version, app version shown in the window title, and the contents of
`hwp2pdf_log.csv` if it was created.

다른 Windows 또는 한컴오피스 환경에서 동작하지 않으면 Windows 버전, 한컴오피스 버전, 앱 창 제목에 표시된 버전,
그리고 생성된 경우 `hwp2pdf_log.csv` 내용을 함께 전달해 주세요.

## 일반 사용자 실행 / Use The Windows App

일반 사용자는 Python을 설치하지 말고 미리 빌드된 Windows 설치 파일 또는 zip 파일을 사용하세요.

For normal users, use the prebuilt Windows installer or zip instead of installing Python.

권장 방식:

1. 릴리스 페이지 또는 배포자로부터 `hwp2pdf-setup-YYYY.MM.DD.N.exe`를 다운로드합니다.
2. 설치 파일을 실행하고 안내에 따라 설치합니다.
3. Windows SmartScreen이 표시되면, 출처를 신뢰할 수 있을 때만 **추가 정보 / More info** -> **실행 / Run anyway**을 선택합니다.
4. 한컴오피스에서 자동화 또는 파일 접근 허용 여부를 물으면 **항상 허용** 또는 영구 허용 옵션을 선택합니다.

Recommended:

1. Download `hwp2pdf-setup-YYYY.MM.DD.N.exe` from the release page or from whoever distributes the app.
2. Run the installer and follow the setup wizard.
3. If Windows SmartScreen appears, choose **More info** and then **Run anyway** only if you trust the source.
4. If Hancom Office asks whether to allow automation or file access, choose the permanent allow option.

대체 방식:

1. `hwp2pdf-windows-YYYY.MM.DD.N.zip`을 다운로드합니다.
2. zip 파일을 우클릭하고 **압축 풀기** 또는 **Extract All...**을 선택합니다.
3. 압축을 푼 `hwp2pdf.exe`를 실행합니다.

Alternative:

1. Download `hwp2pdf-windows-YYYY.MM.DD.N.zip`.
2. Right-click the zip file and choose **Extract All...**.
3. Run the extracted `hwp2pdf.exe`.

### 자동 업데이트 / Automatic Updates

설치본은 하루에 한 번 새 GitHub Release를 확인하고 새 버전이 있으면 자동
업데이트 버튼을 표시합니다. `2026.07.30.1` 이하에서 업데이트 후 창만 사라지는
경우에는 최신 `hwp2pdf-setup-YYYY.MM.DD.N.exe`를 한 번 직접 실행하세요.
`2026.07.31.3`부터는 보조 프로세스가 앱 종료를 확인한 뒤 설치하고 새 버전을
다시 실행합니다. 문제 확인용 로그는 `%LOCALAPPDATA%\hwp2pdf\updates\`에
저장됩니다.

The installed build checks GitHub Releases once per day and shows an automatic
update button when a newer version is available. If version `2026.07.30.1` or
earlier closes without reopening after an update, run the latest
`hwp2pdf-setup-YYYY.MM.DD.N.exe` once manually. Starting with `2026.07.31.3`,
the update helper waits for the app to exit before installing and relaunching
the new version. Diagnostic logs are stored in
`%LOCALAPPDATA%\hwp2pdf\updates\`.

### 보안 경고 / Security Warning

현재 배포 파일은 코드 서명 인증서로 서명되지 않았습니다. 따라서 Windows SmartScreen 또는 브라우저 보안 경고가 표시될 수 있습니다. 이 경고는 설치 파일을 사용하더라도 코드 서명 전에는 완전히 사라지지 않습니다. 출처를 신뢰할 수 있을 때만 실행하세요.

The current release files are not signed with a code signing certificate. Windows SmartScreen or browser warnings may appear. Using an installer improves the installation experience, but it does not fully remove these warnings without code signing. Run the app only when you trust the source.

## macOS 앱 / macOS App

macOS에는 자동화 가능한 한컴 엔진이 없습니다. mac 앱은 **한컴오피스가 설치된 Windows
변환 서버**에 붙어 동작하며, 파일 목록·건너뛰기 판정·CSV 로그·진행률·중지는 전부 mac에
남고 서버는 문서 변환만 담당합니다. 결과 파일은 원본 옆(또는 지정한 위치)에 그대로 저장됩니다.

1. Windows에서 서버를 켭니다 — `hwp2pdf-cli.exe serve --bind tailscale --init`
2. 출력된 토큰을 복사합니다.
3. mac에서 `hwp2pdf.app`을 실행하고 `변환 서버` 칸에 주소와 토큰을 넣습니다.
4. `연결 테스트`로 서버 버전과 한글 설치 여부를 확인합니다.
5. 평소처럼 폴더를 고르고 `변환 시작`을 누릅니다.

Tailscale · LAN · mac 안의 Windows VM별 상세 설정과 문제 해결은
**[docs/remote-server.md](docs/remote-server.md)** 를 보세요.
프로토콜 명세는 [docs/protocol.md](docs/protocol.md)에 있습니다.

### 첫 실행 / First launch

배포되는 `.app`은 ad-hoc 서명만 되어 있고 Apple 공증(notarization)을 받지 않았습니다.
처음 열 때 Gatekeeper 경고가 뜨면 앱을 **우클릭 → 열기**로 실행하거나:

```bash
xattr -dr com.apple.quarantine /Applications/hwp2pdf.app
```

macOS has no automatable Hancom engine, so the mac app converts through a **Windows conversion
server**. File discovery, skip rules, the CSV log, progress and stop all stay on the Mac; only the
document conversion happens remotely, and outputs land exactly where they would locally.

1. On Windows: `hwp2pdf-cli.exe serve --bind tailscale --init`
2. Copy the token it prints.
3. On the Mac, open `hwp2pdf.app` and fill in the `Conversion server` panel.
4. Press *Test connection* to confirm the server version and that Hangul is present.
5. Pick a folder and start the conversion as usual.

See **[docs/remote-server.md](docs/remote-server.md)** for Tailscale, LAN and local-VM recipes plus
troubleshooting, and [docs/protocol.md](docs/protocol.md) for the wire contract.

The `.app` is ad-hoc signed and not notarized, so the first launch needs right-click -> Open, or
`xattr -dr com.apple.quarantine /Applications/hwp2pdf.app`.

## 변환 방법 / How To Convert

1. 폴더 전체를 변환하려면 **Browse folder...**로 변환 대상 폴더를 선택합니다. 파일 하나만 변환하려면 **Pick file...**로 `.hwp` 또는 `.hwpx` 파일을 선택합니다. Windows 탐색기에서 폴더나 HWP/HWPX 파일을 앱 창에 끌어다 놓아도 됩니다.
2. **Output**에서 **PDF**, **DOCX**, **HWPX**를 하나 이상 선택합니다. HWPX 출력은 `.hwp`
   입력에만 적용되며 이미 `.hwpx`인 파일은 원본 보호를 위해 자동 제외됩니다.
3. 폴더를 선택한 경우 하위 폴더 포함 여부를 선택합니다. 파일을 선택한 경우 **Include subfolders**는 비활성화되고 선택한 파일만 변환하며, 다시 폴더를 선택하면 이전 설정이 복원됩니다.
4. 기존 출력 파일 덮어쓰기 여부, **Force one-page view before export** 옵션을 선택합니다.
   변환이 대화상자 등으로 멈출 때 자동으로 한글을 종료하고 다음 파일로 넘어가야
   한다면 **변환이 오래 걸리면 한글을 강제 종료하고 다음 파일로 진행**을 켜세요.
   신규 설치 기본 시간은 10분이며, 큰 문서는 필요하면 더 길게 조정할 수 있습니다.
   기존에 저장된 시간 설정은 유지됩니다.
5. **Start conversion**을 누릅니다.

1. To convert a whole folder, click **Browse folder...** and select the target folder. To convert one file, click **Pick file...** and select an `.hwp` or `.hwpx` file. You can also drag a folder or HWP/HWPX file from File Explorer onto the app window.
2. Select one or more of **PDF**, **DOCX**, and **HWPX** under **Output**. HWPX output applies
   only to `.hwp` input; existing `.hwpx` files are excluded to protect the originals.
3. If a folder is selected, choose whether to include subfolders. If a file is selected, **Include subfolders** is disabled and only that file is converted; selecting a folder again restores the previous setting.
4. Choose whether to overwrite existing output files and force one-page view before export.
   If a conversion can get stuck behind a dialog, enable **Force-close Hangul and move on if
   a conversion takes too long**. New installations use a 10-minute default; increase it for
   unusually large documents as needed. Existing saved values are preserved.
5. Click **Start conversion**.

PDF, DOCX 또는 HWPX 파일은 원본 문서 옆에 생성됩니다. 선택한 루트 폴더에는 `hwp2pdf_log.csv` 변환 로그가 생성됩니다.

PDF, DOCX, or HWPX files are written beside the original documents. A conversion log named `hwp2pdf_log.csv` is written to the selected root folder.

## CLI 사용 / CLI Usage

소스에서 설치한 경우 `hwp2pdf` 명령으로 같은 변환 기능을 실행할 수 있습니다. 출력 형식을 지정하지 않으면 PDF만 생성합니다.

After installing from source, the same conversion engine is available through the `hwp2pdf` command. If no output format is selected, it exports PDF only.

```powershell
hwp2pdf "C:\docs\sample.hwp"
hwp2pdf "C:\docs\sample.hwp" --hwpx
hwp2pdf "C:\docs\sample.hwpx" --pdf --docx
hwp2pdf "C:\docs\folder" --pdf --recursive
hwp2pdf "C:\docs\folder" --docx --no-overwrite
```

Windows 배포 zip 또는 설치 파일에는 콘솔용 `hwp2pdf-cli.exe`도 포함됩니다.

The Windows zip and installer also include the console-friendly `hwp2pdf-cli.exe`.

```powershell
hwp2pdf-cli.exe "C:\docs\sample.hwp" --pdf
hwp2pdf-cli.exe "C:\docs\folder" --pdf --docx --recursive
```

주요 옵션:

Main options:

- `--pdf`: PDF 생성
- `--docx`: DOCX 생성
- `--hwpx`: HWP 입력을 HWPX로 저장
- `--resave-hwpx`: HWPX 입력도 한글로 다시 저장해 옆에 `<이름>.resaved.hwpx`로 둠(원본은 그대로,
  `--hwpx` 포함). 한글이 계산한 줄 배치(linesegarray)가 필요한 hwp-agent `fit tails`용. 로컬 변환 전용
- `-r`, `--recursive`: 폴더 변환 시 하위 폴더 포함
- `--no-overwrite`: 기존 출력 파일이 있으면 건너뛰기
- `--no-safe-temp`: 안전 임시 폴더 복사 모드 끄기
- `--no-force-one-page`: PDF 저장 전 한쪽 보기/모아찍기 해제 강제 적용 끄기
- `--kill-hwp`: 실행 중인 아래한글 프로세스를 강제 종료하고 진행
- `--allow-running-hwp`: 아래한글이 이미 실행 중이어도 그대로 진행
- `--server`: Windows 변환 서버 주소 (예: `http://host:17650`). macOS에서는 필수
- `--token`: 변환 서버 토큰
- `--local`: 저장된 서버 설정이나 `HWP2PDF_SERVER_URL`이 있어도 이 PC의 한컴오피스로 변환
  (환경변수 `HWP2PDF_LOCAL=1`도 같음). hwp-agent처럼 이 CLI를 로컬 엔진으로 부르는 도구용
- `--transport`: `auto` / `upload` / `share`
- `--rhwp-fallback`: 로컬 한컴오피스 또는 변환 서버를 시작할 수 없으면
  [rhwp](https://github.com/edwardkim/rhwp)로 PDF 생성(근사 품질, PDF만).
  배포판에는 rhwp가 포함되며, 소스 실행 환경에서는 `scripts/fetch_rhwp.sh` 또는
  `scripts/fetch_rhwp.ps1`로 설치할 수 있습니다 — GitHub 계정 불필요
- `--rhwp-path`: rhwp 실행 파일 경로

원격 변환(macOS 또는 한컴이 없는 Windows):

Remote conversion (macOS, or a Windows box without Hancom Office):

```bash
hwp2pdf ~/Documents/reports --pdf --docx \
    --server http://office-pc.<tailnet>.ts.net:17650 --token <token>

# 환경변수로도 지정할 수 있습니다 / environment variables also work
export HWP2PDF_SERVER_URL=http://office-pc.<tailnet>.ts.net:17650
export HWP2PDF_TOKEN=<token>
hwp2pdf ~/Documents/reports --pdf
```

### MCP 서버 / MCP Server

`hwp2pdf-cli mcp`는 표준 입출력(stdio) MCP 서버입니다. Claude Desktop의 Cowork처럼 셸이 이 PC 밖에서 도는 환경에서도 플러그인 `.mcp.json`으로 변환을 쓸 수 있게 합니다. 도구는 `hwp2pdf_check`(설치·실행 중인 한글 점검), `hwp2pdf_list_files`(변환 대상 미리보기), `hwp2pdf_convert`(로컬 변환) 세 개이고, 변환은 늘 `--local`, 기존 결과는 보존(`overwrite`를 줄 때만 덮어씀), 실행 중인 한글은 닫지 않습니다.

`hwp2pdf-cli mcp` runs a stdio MCP server for hosts whose shell cannot reach this PC (e.g. Claude Desktop Cowork). Tools: `hwp2pdf_check`, `hwp2pdf_list_files`, `hwp2pdf_convert` (always local, keeps existing outputs unless `overwrite`, never closes a running Hangul).

### 변환 서버 실행 / Running The Conversion Server

한컴오피스가 설치된 Windows에서:

On a Windows machine with Hancom Office installed:

```powershell
hwp2pdf-cli.exe serve --init                    # 토큰 생성 후 127.0.0.1:17650
hwp2pdf-cli.exe serve --bind tailscale --init   # 테일넷에만 노출 (권장)
hwp2pdf-cli.exe serve --bind 0.0.0.0 --init     # LAN (방화벽 규칙 필요)
hwp2pdf-cli.exe serve --help
```

⚠️ Windows 서비스로 등록하지 마세요. 한글 자동화는 로그인된 대화형 세션이 필요합니다.
자동 시작은 `scripts/install_serve_task.ps1`(작업 스케줄러)을 사용하세요.
자세한 내용은 [docs/remote-server.md](docs/remote-server.md).

Do not register it as a Windows Service: Hangul automation needs an interactive desktop session.
Use `scripts/install_serve_task.ps1` for logon autostart. Details in
[docs/remote-server.md](docs/remote-server.md).

## 소스에서 실행 / Run From Source

Windows 설치 프로그램에서는 `명령줄에서 hwp2pdf-cli 사용(PATH에 추가)`이 기본으로
선택됩니다. 설치 후 **새 터미널**을 열면 `hwp2pdf-cli --version`처럼 전체 경로 없이
실행할 수 있습니다. 기존에 열려 있던 터미널은 환경변수 변경을 반영하지 않습니다.

The Windows installer selects `Use hwp2pdf-cli from the command line (add to PATH)` by default.
Open a **new terminal** after installation to run commands such as `hwp2pdf-cli --version`
without the full path. Terminals that were already open do not inherit the updated environment.

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -e .
.\.venv\Scripts\python -m hwp2pdf
.\.venv\Scripts\hwp2pdf --help
```

패키지를 설치하지 않고 로컬 개발용으로 실행하려면:

For local development without installing the package:

```powershell
$env:PYTHONPATH = "src"
python -m hwp2pdf
```

## 빌드 / Build App

생성된 `.exe` / `.app` 파일은 저장소에 직접 커밋하지 않습니다. Windows PC 또는 CI에서 빌드한 뒤 `release/` 폴더의 zip 파일을 GitHub Releases 등으로 배포하세요.

The repository should not commit generated `.exe` or `.app` files. Build them locally or in CI and attach the generated zip from `release/` to a GitHub Release or other download channel.

### macOS

```bash
./scripts/check_macos.sh          # 파이썬 / Tk / 의존성 점검
./scripts/build_macos.sh          # dist/hwp2pdf.app + release/hwp2pdf-macos-<arch>-<ver>.zip
./scripts/build_macos.sh 2026.08.28.3   # 버전을 고정 (Windows/Linux 빌드와 맞출 때)
```

### Linux

```bash
./scripts/check_linux.sh          # 파이썬 / Tk / 의존성 점검
./scripts/build_linux.sh          # dist/hwp2pdf + dist/hwp2pdf-cli + release/hwp2pdf-linux-<arch>-<ver>.tar.gz
./scripts/build_linux.sh 2026.08.28.3   # 버전을 고정
```

버전 번호는 세 플랫폼이 `scripts/set_version.py` 하나를 공유합니다. 같은 릴리스를 여러 플랫폼에서
빌드할 때는 한쪽에서 정해진 버전을 다른 쪽에 인자로 넘기세요
(`.\scripts\build_windows.ps1 -Version 2026.08.28.3`, `./scripts/build_linux.sh 2026.08.28.3`).

`.app`은 ad-hoc 서명만 하고 공증하지 않으므로 `spctl`은 `rejected`를 보고합니다. 정상입니다.

All platforms share `scripts/set_version.py` for the `yyyy.MM.dd.N` build number. When building the
same release across platforms, pin the version on subsequent builds. The `.app` is ad-hoc signed and not
notarized, so `spctl` reports `rejected` by design.

Windows PC에서 빌드하기 전에 환경 체크를 실행합니다:

Before building on a Windows PC, run:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\check_windows.ps1
```

빌드:

Build:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\build_windows.ps1
```

빌드 결과:

Build outputs:

- `dist/hwp2pdf-YYYY.MM.DD.N.exe`
- `dist/hwp2pdf-cli-YYYY.MM.DD.N.exe`
- `release/hwp2pdf-windows-YYYY.MM.DD.N.zip`

설치 파일을 만들려면 Inno Setup 6을 설치한 뒤 아래 명령을 실행합니다:

To build the installer, install Inno Setup 6 and run:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\build_installer.ps1
```

설치 파일 결과:

Installer output:

- `release/hwp2pdf-setup-YYYY.MM.DD.N.exe`

버전 번호는 빌드 날짜와 당일 빌드 순번을 사용합니다. 예: `hwp2pdf-2026.04.25.1.exe`, `hwp2pdf-windows-2026.04.25.1.zip`.
앱 창 제목에도 같은 버전이 표시됩니다.

The version number uses the build date and the build sequence for that day. Example: `hwp2pdf-2026.04.25.1.exe`, `hwp2pdf-windows-2026.04.25.1.zip`.
The same version is shown in the app window title.

## 버전 히스토리 / Version History

### 2026.05.09.4

- `hwp2pdf` 명령줄 CLI와 배포용 `hwp2pdf-cli.exe`를 추가했습니다. 파일/폴더 대상, PDF/DOCX 선택, 하위 폴더 포함, 덮어쓰기 제어, 안전 임시 폴더 모드, 한쪽 보기 강제 적용 옵션을 지원합니다.
- `python -m hwp2pdf`는 인자가 없으면 GUI를 실행하고, 인자가 있으면 CLI로 동작합니다.
- Added the `hwp2pdf` command-line CLI and distributable `hwp2pdf-cli.exe` with file/folder targets, PDF/DOCX selection, recursive folder conversion, overwrite control, safe temp mode, and force one-page options.
- `python -m hwp2pdf` opens the GUI with no arguments and runs the CLI when arguments are provided.

### 2026.05.09.3

- 수동 **업데이트 확인** 버튼을 제거하고, 앱 시작 시 하루 1회만 GitHub Releases를 조용히 확인하도록 변경했습니다.
- 새 버전이 있으면 현재 버전과 최신 버전을 함께 표시하고 **업그레이드** 버튼을 보여줍니다. 최신 버전이면 상태 문구로만 안내합니다.
- Removed the manual **Check updates** button and changed update checks to run quietly once per day on app startup.
- When a newer version exists, the app shows the current/latest versions and an **Upgrade** button. If the app is current, it shows a mild status message only.

### 2026.05.09.2

- Inno Setup 기반 설치 파일 스크립트와 빌드 스크립트를 추가했습니다.
- Windows SmartScreen 등 보안 경고가 코드 서명 전에는 표시될 수 있음을 README에 명시했습니다.
- 앱에서 GitHub Releases 최신 버전을 확인하고 다운로드 페이지를 열 수 있는 **업데이트 확인** 버튼을 추가했습니다. 아직 릴리스가 없으면 별도 안내를 표시합니다.
- Added Inno Setup installer script and installer build script.
- Documented that Windows SmartScreen and similar warnings may appear before code signing.
- Added a **Check updates** button that checks the latest GitHub Release and opens the download page. If no release exists yet, the app shows a clear notice.

### 2026.05.07.2

- 한쪽 보기 강제 적용 옵션을 보강했습니다. `ViewZoom` 실행 시 `ZoomCustomDlg=1`, `ZoomCntX=1`, `ZoomCntY=1`, `ZoomType=1`을 함께 지정해 2쪽 보기 상태를 더 확실히 1쪽 보기로 되돌립니다.
- Strengthened the force one-page view option by setting `ZoomCustomDlg=1`, `ZoomCntX=1`, `ZoomCntY=1`, and `ZoomType=1` together when executing `ViewZoom`.
- PDF 저장 전 `PrintToPDFEx`의 `PrintMethod=0`을 적용해 문서에 저장된 모아찍기/2쪽씩 인쇄 옵션을 자동 인쇄로 초기화합니다.
- Before PDF export, applies `PrintMethod=0` through `PrintToPDFEx` to reset saved N-up / two-pages-per-sheet print settings to automatic print.
- 한쪽 보기 강제 적용이 실제 파일 저장 전에 실행되면 로그에 표시합니다.
- Logs when the one-page view / N-up reset is actually applied before exporting a file.
- 한쪽 보기 강제 적용이 켜진 PDF 변환은 `SaveAs(PDF)` 대신 `PrintToPDFEx`에 저장 경로를 지정해 직접 PDF를 생성합니다.
- When force one-page view is enabled for PDF, the app now creates the PDF directly through `PrintToPDFEx` with the target filename instead of `SaveAs(PDF)`.
- 모아찍기 인쇄 방식이 감지된 파일에만 기존 인쇄 방식과 자동 인쇄 강제 적용 내용을 로그에 표시합니다.
- Logs the original print method and automatic-print reset only when an N-up print method is detected.

### 2026.05.07.1

- 실패 로그를 빨간색으로, 건너뜀/중단 로그를 경고색으로 표시합니다.
- **Yes**로 실행 중인 HWP를 종료하기 전에 프로세스를 다시 확인하여 사용자가 이미 닫은 경우 그대로 변환을 진행합니다.
- 폴더 또는 파일 선택 시 입력창 아래에 변환 예상 HWP/HWPX 파일 수를 표시합니다.
- 한컴 자동화 보안 허용 팝업은 공식 보안 승인 모듈 등록이 필요하므로, 앱은 기존 `RegisterModule` 호출을 유지하고 자동 클릭 방식의 우회는 하지 않습니다.
- Failure logs are shown in red, while skipped/stopped logs use a warning color.
- Before force-closing HWP after **Yes**, the app checks the process list again and continues if the user already closed it manually.
- Shows the estimated number of HWP/HWPX files below the target path when a folder or file is selected.
- Hancom automation security prompts require the official security approval module registration, so the app keeps using `RegisterModule` and does not bypass prompts by auto-clicking dialogs.

### 2026.05.06.4

- 앱 기본 언어를 한국어로 변경하고, 우측 상단에서 **한국어 / English**를 전환할 수 있도록 했습니다. UI, 팝업, 로그, CSV 메시지가 선택 언어를 따릅니다.
- Changed the default app language to Korean and added a **한국어 / English** switch in the top-right. UI, dialogs, logs, and CSV messages follow the selected language.

### 2026.05.06.3

- HWP `FileHeader`의 배포용 문서 플래그를 읽어 PDF 변환이 제한될 가능성이 있는 파일은 한컴을 열기 전에 실패 처리하고 사유를 로그에 남깁니다.
- Reads the HWP `FileHeader` distribution-document flag and fails PDF conversion before opening Hancom when PDF export is likely restricted, with the reason written to the log.

### 2026.05.06.2

- PDF 저장이 실패하고 출력 파일이 생성되지 않는 경우, 한컴 문서 보안 또는 배포용 문서의 인쇄/PDF 제한 가능성을 실패 사유에 표시합니다.
- When PDF export fails without creating an output file, the failure reason now mentions possible Hancom document security or distribution-document print/PDF restrictions.

### 2026.05.06.1

- **Pick file...**을 단일 파일 변환 모드로 변경했습니다. 파일 선택 시 **Include subfolders**를 비활성화하고 선택한 파일 하나만 변환/로그 기록합니다.
- Changed **Pick file...** to single-file conversion mode. When a file is selected, **Include subfolders** is disabled and only that file is converted and logged.

### 2026.04.30.3

- DOCX 저장 동작 중에만 한컴의 호환 문서 확인창을 자동 확인하도록 `SetMessageBoxMode(0x10)`을 적용했습니다.
- Applied `SetMessageBoxMode(0x10)` only during DOCX save operations to auto-confirm Hancom compatibility warning dialogs.

### 2026.04.30.2

- PDF/DOCX 저장 전 한쪽 보기 `1x1`을 강제로 적용하는 옵션을 추가했습니다. 기본값은 켜짐입니다.
- Added an option to force one-page `1x1` view before PDF/DOCX export. It is enabled by default.

### 2026.04.30.1

- 폴더를 직접 선택하는 **Browse folder...**와 파일 목록을 보며 폴더를 지정하는 **Pick file...**을 분리했습니다.
- Split folder selection into **Browse folder...** for direct folder selection and **Pick file...** for selecting a folder via a visible file list.

### 2026.04.25.8

- 기본 Windows 파일 선택창을 사용하도록 변경했습니다. 파일 목록에서 `.hwp`, `.hwpx`, `.pdf`, `.docx`를 확인하고 아무 파일이나 선택하면 해당 폴더를 변환 대상으로 사용합니다.
- Switched back to the standard Windows file picker. Select any visible `.hwp`, `.hwpx`, `.pdf`, or `.docx` file and the app uses its folder as the conversion root.

### 2026.04.25.7

- 폴더 선택 창을 커스텀 UI로 변경했습니다. 폴더를 선택하면서 `.hwp`, `.hwpx`, `.pdf`, `.docx` 파일을 미리보기로 확인할 수 있습니다.
- Replaced the folder picker with a custom UI that previews `.hwp`, `.hwpx`, `.pdf`, and `.docx` files while selecting a folder.

### 2026.04.25.6

- DOCX 저장 안정성을 보강했습니다. `OOXML`, `DOCX`, `MSWORD` 저장 포맷을 순서대로 시도하고, 필요하면 한컴 `FileSaveAs_S` 액션 방식으로 재시도합니다.
- Improved DOCX export reliability by trying `OOXML`, `DOCX`, and `MSWORD`, then falling back to Hancom's `FileSaveAs_S` action.

### 2026.04.25.5

- 모든 변환이 성공하면 `hwp2pdf_log.csv`를 삭제하고, 성공 메시지를 간단히 표시합니다. 실패, 스킵, 중단이 있으면 로그를 남깁니다.
- Deletes `hwp2pdf_log.csv` when every conversion succeeds and shows a simple success message. Logs are kept when failures, skips, or stops occur.

### 2026.04.25.4

- 앱 창 제목에 빌드 버전을 표시합니다.
- Shows the build version in the app window title.

### 2026.04.25.3

- 출력 형식을 라디오 버튼에서 체크박스로 변경했습니다. PDF와 DOCX를 동시에 선택하면 두 형식을 모두 생성합니다.
- Changed output selection from radio buttons to checkboxes. Selecting both PDF and DOCX generates both outputs.

### 2026.04.25.2

- 단일 exe 배포 방식으로 변경했습니다. `_internal` 폴더 없이 `hwp2pdf.exe` 하나로 실행할 수 있습니다.
- 빌드 산출물에 `YYYY.MM.DD.N` 버전 번호를 붙이도록 변경했습니다.
- Switched to one-file exe distribution, so the app can run without an `_internal` folder.
- Added `YYYY.MM.DD.N` versioned build filenames.

### 2026.04.25.1

- HWP/HWPX 입력을 PDF 또는 DOCX 출력으로 변환하는 흐름으로 정리했습니다.
- DOCX 입력 변환 옵션을 제거하고, 출력 형식 선택 방식으로 변경했습니다.
- Clarified the app flow as HWP/HWPX input to PDF or DOCX output.
- Removed DOCX input conversion and replaced it with output format selection.

## 프로젝트 구조 / Project Layout

```text
.github/                issue and pull request templates
assets/                 icon and static resources
docs/                   project notes
installer/              Inno Setup installer script
scripts/                build and maintenance scripts
src/hwp2pdf/            application package
  app.py                  tkinter GUI
  cli.py                  command line entry point (also dispatches `serve`)
  jobs.py                 batch orchestration shared by every front end
  backends/               conversion engines (local COM, remote HTTP)
  server/                 Windows conversion server
  i18n.py constants.py paths.py config.py updater.py
tests/                  pytest suite (runs without Hancom Office)
src/hwp_pdf_converter_app_safe.py
                        compatibility entrypoint for older local usage
CODE_OF_CONDUCT.md      community behavior expectations
CONTRIBUTING.md         contribution guide
CONTRIBUTORS.md         contributor list
hwp2pdf.spec            PyInstaller recipe (Windows)
hwp2pdf-macos.spec      PyInstaller recipe (macOS .app)
hwp2pdf-linux.spec      PyInstaller recipe (Linux binaries)
LICENSE                 MIT license
pyproject.toml          Python package metadata
SECURITY.md             security reporting guide
```

## 기여 / Contributing

버그 리포트나 기능 제안은 GitHub Issues를 사용하세요. 변환 문제를 보고할 때는 Windows 버전, 한컴오피스 버전,
앱 버전, GUI/CLI 사용 여부, 출력 형식, `hwp2pdf_log.csv` 내용을 함께 적어주면 재현에 도움이 됩니다.

Use GitHub Issues for bug reports and feature requests. For conversion bugs, include the Windows
version, Hancom Office version, app version, GUI/CLI usage, selected output format, and
`hwp2pdf_log.csv` content if available.

자세한 내용은 [CONTRIBUTING.md](CONTRIBUTING.md)를 참고하세요.

See [CONTRIBUTING.md](CONTRIBUTING.md) for details.

## 라이선스 / License

이 프로젝트는 MIT License로 배포됩니다. 자세한 내용은 [LICENSE](LICENSE)를 참고하세요.

This project is released under the MIT License. See [LICENSE](LICENSE) for details.

## 변환 참고 사항 / Conversion Notes

- 안전한 임시 변환 모드는 원본 파일을 `C:\temp\hwp_convert_safe`로 복사한 뒤 변환합니다.
- PDF 또는 DOCX 파일은 원본 파일 옆에 저장됩니다.
- `hwp2pdf_log.csv`는 선택한 루트 폴더에 저장됩니다.
- DOCX 출력 품질은 한컴오피스의 DOCX 내보내기 품질에 따라 달라집니다.
- 앱은 가능한 경우 한컴 파일 경로 보안 모듈을 등록합니다. 그래도 한컴에서 자동화 접근 허용 여부를 물으면 영구 허용을 선택하세요. 그렇지 않으면 COM 변환이 대기 상태로 멈출 수 있습니다.
- `복합 파일을 현재 구현하기에 너무 큽니다.` 같은 한컴 내부 한계 오류는 해당 파일 실패로 기록하고 다음 파일을 계속 처리합니다.

- Safe temp mode copies each source file to `C:\temp\hwp_convert_safe` before conversion.
- PDF or DOCX files are written beside the original files.
- `hwp2pdf_log.csv` is written to the selected root folder.
- DOCX output fidelity depends on Hancom Office's DOCX export support.
- The app registers Hancom's file path security module when available. If Hancom still asks whether to allow automation access, allow it permanently; otherwise COM conversion can wait indefinitely.
- Hancom internal limitation errors such as `복합 파일을 현재 구현하기에 너무 큽니다.` are logged as file-level failures, then the batch continues.

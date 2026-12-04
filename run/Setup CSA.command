#!/bin/zsh
set -e
SCRIPT_DIRECTORY="$(cd "$(dirname "$0")" && pwd -P)"
cd "$SCRIPT_DIRECTORY/.."

if command -v python3 >/dev/null 2>&1; then
    PYTHON=python3
else
    echo "Python 3 was not found."
    if command -v brew >/dev/null 2>&1; then
        echo "Installing Python 3 with Homebrew..."
        brew install python
        PYTHON=python3
    else
        echo "Homebrew is not installed, so Python cannot be installed automatically."
        echo "Install Python 3 from https://www.python.org/downloads/"
        echo "Then run this setup file again."
        read -r "REPLY?Press Return to close..."
        exit 1
    fi
fi

echo "Using: $($PYTHON --version)"
if [ ! -x ".venv/bin/python" ]; then
    echo "Creating the CSA virtual environment..."
    "$PYTHON" -m venv .venv
fi

echo "Installing CSA requirements..."
.venv/bin/python -m pip install --upgrade pip
.venv/bin/python -m pip install -r requirements.txt

PROJECT_DIRECTORY="$(pwd -P)"
STAGING_DIRECTORY="$(mktemp -d)"
trap 'rm -rf "$STAGING_DIRECTORY"' EXIT
APP_BUNDLE="$STAGING_DIRECTORY/CSA Awards.app"
CONTENTS_DIRECTORY="$APP_BUNDLE/Contents"
ICONSET_DIRECTORY="$STAGING_DIRECTORY/CSA Awards.iconset"
ICON_PATH="$STAGING_DIRECTORY/CSA Awards.icns"
mkdir -p "$ICONSET_DIRECTORY" "$HOME/Applications"

for size in 16 32 128 256 512; do
    sips -s format png -z "$size" "$size" "$PROJECT_DIRECTORY/data/logo.jpg" \
        --out "$ICONSET_DIRECTORY/icon_${size}x${size}.png" >/dev/null
done
for size in 16 32 128 256 512; do
    double_size=$((size * 2))
    sips -s format png -z "$double_size" "$double_size" "$PROJECT_DIRECTORY/data/logo.jpg" \
        --out "$ICONSET_DIRECTORY/icon_${size}x${size}@2x.png" >/dev/null
done
iconutil -c icns "$ICONSET_DIRECTORY" -o "$ICON_PATH"

cat > "$STAGING_DIRECTORY/launcher.applescript" <<'APPLESCRIPT'
on run
    set bundlePath to POSIX path of (path to me)
    set projectPathFile to bundlePath & "Contents/Resources/project_path.txt"
    try
        set projectRoot to do shell script "cat " & quoted form of projectPathFile
        set pythonPath to projectRoot & "/.venv/bin/python"
        set appPath to projectRoot & "/app.py"
        set logPath to projectRoot & "/csa-launch.log"
        do shell script "test -x " & quoted form of pythonPath & " && test -f " & quoted form of appPath
        set launchCommand to "cd " & quoted form of projectRoot & " && " & quoted form of pythonPath & " " & quoted form of appPath & " >> " & quoted form of logPath & " 2>&1"
        do shell script launchCommand & " >/dev/null 2>&1 &"
    on error errorMessage
        display alert "CSA Awards could not launch" message "The project folder or virtual environment could not be found. Run Setup CSA.command again from the project folder. " & errorMessage
    end try
end run
APPLESCRIPT

osacompile -o "$APP_BUNDLE" "$STAGING_DIRECTORY/launcher.applescript"
mkdir -p "$CONTENTS_DIRECTORY/Resources"
printf '%s\n' "$PROJECT_DIRECTORY" > "$CONTENTS_DIRECTORY/Resources/project_path.txt"
defaults write "$CONTENTS_DIRECTORY/Info.plist" CFBundleName "CSA Awards"
defaults write "$CONTENTS_DIRECTORY/Info.plist" CFBundleDisplayName "CSA Awards"
defaults write "$CONTENTS_DIRECTORY/Info.plist" CFBundleIdentifier "org.montclair.csa-awards"
defaults write "$CONTENTS_DIRECTORY/Info.plist" CFBundleIconFile "CSA Awards.icns"
defaults delete "$CONTENTS_DIRECTORY/Info.plist" LSMinimumSystemVersion >/dev/null 2>&1 || true
cp "$ICON_PATH" "$CONTENTS_DIRECTORY/Resources/CSA Awards.icns"

ditto "$APP_BUNDLE" "$HOME/Applications/CSA Awards.app"
xattr -cr "$HOME/Applications/CSA Awards.app" 2>/dev/null || true
codesign --force --deep --sign - "$HOME/Applications/CSA Awards.app"

if command -v mdimport >/dev/null 2>&1; then
    mdimport "$HOME/Applications/CSA Awards.app" >/dev/null 2>&1 || true
fi

echo "CSA setup is complete."
echo "CSA Awards is available in ~/Applications and Spotlight."
echo "You can also double-click: run/Launch CSA.command"
read -r "REPLY?Press Return to close..."
#!/usr/bin/env bash
# Stops every running copy of the printing plugin and waits for the port to be
# free again.
#
# The macOS .app is a PyInstaller "onefile" build: the process that the shell
# starts only unpacks the real binary and then supervises a child process, so
# killing that PID leaves the server alive on port 8000 and the next check in CI
# would talk to the previous instance.
set -u

PORT="${EZY_PLUGIN_PORT:-8000}"

pkill -f 'ezy_plugin_macos' 2>/dev/null || true

for _ in $(seq 1 20); do
  if ! curl -sf "http://127.0.0.1:${PORT}/version" > /dev/null 2>&1; then
    exit 0
  fi
  sleep 1
done

echo "El puerto ${PORT} sigue ocupado después de cerrar el plugin." >&2
exit 1

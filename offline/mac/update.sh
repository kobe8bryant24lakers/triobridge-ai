#!/bin/bash
# Installs this package over the TrioBridge that downloaded it (scripts/update-installer.mjs).
#   $1  where Update was clicked, "window" or "pane": the part that has to work
#   $2  the folder this was unpacked into, removed at the end
# The versions that are out there call it like this, so later packages have to keep it.

install_window() { /bin/bash ./Install.command --update; }
install_pane() { /bin/bash ./Enable-Embedded-Taskpane.command --update; }

# In one piece: bash has then read all of it before anything is replaced or removed.
main() {
  cd "$(dirname "$0")" || exit 1
  local result=0
  if [ "$1" = window ]; then
    install_window || result=$?
    if [ "$result" = 0 ] &&
      [ -f "$HOME/Library/Application Support/TrioBridge AI/local-app/installation.json" ]; then
      install_pane || echo 'The pane stays as it is.'
    fi
  else
    install_pane || result=$?
    # An open window has a conversation to lose. It offers the update by itself.
    if [ "$result" = 0 ] && [ -d "$HOME/Applications/TrioBridge AI.app" ] &&
      ! /usr/bin/pgrep -x 'TrioBridge AI' >/dev/null; then
      install_window || echo 'The window stays as it is.'
    fi
  fi
  cd / && /bin/rm -rf "$2"
  exit "$result"
}
main "$@"

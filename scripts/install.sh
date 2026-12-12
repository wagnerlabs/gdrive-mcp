#!/usr/bin/env bash
# First-time setup walkthrough for gdrive-mcp.
# Usage: bash scripts/install.sh [--dry-run]

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
source "$SCRIPT_DIR/lib.sh"

parse_flags "$@"

main() {
  printf "\n${BOLD}Google Drive MCP Server -- Setup${RESET}\n"
  printf "================================\n"

  # -----------------------------------------------------------------------
  # 1. Read manifest and check prerequisites
  # -----------------------------------------------------------------------
  read_manifest
  check_prerequisites

  # -----------------------------------------------------------------------
  # 2. npm install && npm run build
  # -----------------------------------------------------------------------
  step "Installing dependencies and building"
  run_or_dry npm install --prefix "$REPO_ROOT"
  run_or_dry npm run --prefix "$REPO_ROOT" build

  # -----------------------------------------------------------------------
  # 3. Resolve credential paths
  # -----------------------------------------------------------------------
  resolve_credential_paths
  ensure_google_access
  write_sidecar "$MANIFEST_SETUP_VERSION" "true" "false"
  print_mcp_config
  printf "\n"
  success "Setup complete! Add the MCP server config above to your preferred client."
}

ensure_google_access() {
  if [[ -f "$CREDENTIALS_FILE" ]]; then
    if [[ "$DRY_RUN" == true ]]; then
      info "[dry-run] Would check the saved sign-in and skip the following steps if it has all required permissions."
    elif node "$REPO_ROOT/dist/index.js" auth --check; then
      success "Your saved Google sign-in has the required permissions. No further sign-in is needed."
      return
    else
      warn "Could not verify all required permissions for the saved sign-in. Continuing with setup."
    fi
  fi

  if [[ -f "$OAUTH_KEYFILE" ]]; then
    success "OAuth keyfile found at $OAUTH_KEYFILE -- skipping Cloud Console walkthrough."
  else
    cloud_console_walkthrough
  fi

  step "Authenticating with Google"
  info "This server requests access to view and change files in Drive, Sheets and Docs."
  info "Google may show only some permissions. Setup checks all three after sign-in."
  if [[ "$DRY_RUN" == true ]]; then
    info "[dry-run] Would run: node \"$REPO_ROOT/dist/index.js\" auth"
  elif ! node "$REPO_ROOT/dist/index.js" auth; then
    error "Authentication failed."
    info "You can retry later with: node \"$REPO_ROOT/dist/index.js\" auth"
    exit 1
  fi
}

import_oauth_client() {
  _node "$SCRIPT_DIR/import-client.mjs" "$1" "$OAUTH_KEYFILE" "$GCP_PROJECT_ID"
}

cloud_console_walkthrough() {
  local url input
  step "Step 1: Choose your Google Cloud project"
  ask_gcp_project install
  if [[ -f "$OAUTH_KEYFILE" ]]; then return; fi

  step "Step 2: Enable required APIs"
  info "Click Enable on each API page that offers it. If you see Manage, the API is already enabled."
  printf "\n"
  while IFS=$'\t' read -r api_id api_name; do
    local api_url
    api_url=$(build_console_url "api_library" "$api_id")
    info "  $api_name"
    info "  $api_url"
    open_url "$api_url"
    printf "\n"
  done < <(_node -e "
    const m = JSON.parse(process.argv[1]);
    m.required_apis.forEach(a => console.log(a.id + '\t' + a.name));
  " "$MANIFEST_JSON")
  wait_for_enter "Press Enter after enabling all APIs..."

  step "Step 3: Check Google Auth Platform"
  url=$(build_console_url "oauth_consent")
  info "Link: $url"
  open_url "$url"
  info "If OAuth Overview shows metrics, your app is already configured. Press Enter to continue to Data Access."
  if prompt_yes_no "Does Google show a 'Get started' button?" n; then
    info "1. Click 'Get started' and enter gdrive-mcp as the app name."
    info "2. Choose a support email."
    info "3. Choose Internal for use within your Workspace organization, or External for other accounts."
    info "4. Enter a contact email, review the terms and finish creating the app."
    info "5. For an External app in Testing, add your sign-in account under Audience > Test users."
    wait_for_enter "Press Enter after configuring the app..."
  fi

  step "Step 4: Check required scopes"
  info "Open Data Access in the left sidebar. Check for these scopes across all sections."
  printf "\n"
  while read -r scope; do
    info "  $scope"
  done < <(_node -e "
    const m = JSON.parse(process.argv[1]);
    m.required_scopes.forEach(s => console.log(s));
  " "$MANIFEST_JSON")
  printf "\n"
  info "If any are missing, use 'Add or remove scopes' to add them, then update and save."
  wait_for_enter "Press Enter when the scopes are present..."

  step "Step 5: Choose a Desktop OAuth client"
  url=$(build_console_url "oauth_clients")
  info "Link: $url"
  open_url "$url"
  info "If you have a Desktop client's original JSON, use that file in Step 6."
  info "If the JSON is unavailable or you want a separate client for this computer, leave existing clients alone."
  info "To create a new client, choose Create client > Desktop app and give it a name such as gdrive-mcp Studio."
  info "  Select 'Use this client for an AI-powered agent' if offered, then click Create."
  info "  Click Download JSON before closing the creation dialog. You may only get one chance."

  step "Step 6: Save the Desktop client JSON"
  info "Paste the path to the downloaded JSON to copy it here, or press Enter if you already saved it here."
  info "  $OAUTH_KEYFILE"
  if [[ "$DRY_RUN" == true ]]; then
    info "[dry-run] Would check the Desktop client JSON before signing in."
    return
  fi
  while true; do
    printf "  JSON file path > "
    read_prompt input || return 1
    if import_oauth_client "${input:-$OAUTH_KEYFILE}"; then return; fi
  done
}

if [[ "${BASH_SOURCE[0]}" == "$0" ]]; then
  main
fi

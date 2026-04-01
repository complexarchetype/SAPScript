#!/bin/bash

# Daily PR Status Monitor
# Runs at 5 AM via cron to check PR and CI status
# Usage: ./scripts/monitor-prs-daily.sh

set -e

PROJECT_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
LOG_FILE="${PROJECT_ROOT}/.claude/pr-monitor.log"
TIMESTAMP=$(date '+%Y-%m-%d %H:%M:%S')

# Create logs directory if it doesn't exist
mkdir -p "$(dirname "$LOG_FILE")"

{
    echo "[$TIMESTAMP] Starting daily PR status check..."

    # Check if gh CLI is installed
    if ! command -v gh &> /dev/null; then
        echo "[$TIMESTAMP] ERROR: GitHub CLI (gh) not installed. Cannot check PR status."
        exit 1
    fi

    # Get PR status for this repository
    echo "[$TIMESTAMP] Checking open pull requests..."

    # List open PRs with their status
    gh pr list --state open --json number,title,author,status,reviewDecision \
        --template '{{range .}}{{.number}} | {{.title}} | {{.status}} | Review: {{.reviewDecision}}{{"\n"}}{{end}}' \
        || echo "[$TIMESTAMP] Could not retrieve PR list"

    # Check CI status for open PRs
    echo "[$TIMESTAMP] Checking CI status for open PRs..."
    gh pr list --state open --json number,statusCheckRollup \
        --template '{{range .}}PR #{{.number}}: {{range .statusCheckRollup}}{{.status}} {{.context}} | {{end}}{{"\n"}}{{end}}' \
        || echo "[$TIMESTAMP] Could not retrieve CI status"

    echo "[$TIMESTAMP] Daily PR status check completed successfully."
} >> "$LOG_FILE" 2>&1

exit 0

# Daily PR Monitoring Setup (5 AM)

This project is configured to monitor pull request status daily at 5 AM.

## How It Works

- **Script**: `scripts/monitor-prs-daily.sh` - Checks open PRs and CI status
- **Schedule**: Daily at 5:00 AM (via cron)
- **Log**: `.claude/pr-monitor.log` - View past monitoring runs

## Setup Instructions

### 1. Prerequisites

Make sure you have the GitHub CLI installed:

```bash
# macOS (Homebrew)
brew install gh

# Ubuntu/Debian
sudo apt-get install gh

# Fedora/RHEL
sudo dnf install gh

# Windows (WinGet)
winget install GitHub.cli
```

Authenticate with GitHub:
```bash
gh auth login
```

### 2. Add Cron Job

Edit your crontab:

```bash
crontab -e
```

Add this line to run at 5:00 AM every day:

```cron
0 5 * * * /home/user/SAPScript/scripts/monitor-prs-daily.sh
```

**Note**: Replace `/home/user/SAPScript` with your actual project path if different.

### 3. Verify Installation

List your cron jobs:
```bash
crontab -l
```

You should see the PR monitoring entry.

### 4. Check Logs

View the monitoring log:
```bash
cat /home/user/SAPScript/.claude/pr-monitor.log
```

## What Gets Monitored

The script checks:
- **Open PRs**: Lists all open pull requests with status and review decisions
- **CI Status**: Checks the status of all CI checks for open PRs
- **Logs**: Records all activity with timestamps in `.claude/pr-monitor.log`

## Customization

### Change the Time

Edit the cron expression. Examples:

- `0 6 * * *` - 6 AM daily
- `0 9 * * 1` - 9 AM every Monday
- `*/30 * * * *` - Every 30 minutes

### Change Monitoring Behavior

Edit `scripts/monitor-prs-daily.sh` to:
- Add additional checks
- Send notifications (email, Slack, etc.)
- Filter by repository or labels
- Change output format

## Troubleshooting

### Cron job not running?

1. Check crontab is installed: `which cron` or `crontab -l`
2. Verify the script path is correct (absolute path)
3. Check permissions: `ls -la scripts/monitor-prs-daily.sh` (should be executable)
4. View system logs: `log stream --predicate 'process == "cron"'` (macOS) or `grep CRON /var/log/syslog` (Linux)

### Script errors?

1. Run it manually: `/home/user/SAPScript/scripts/monitor-prs-daily.sh`
2. Check for `gh` authentication: `gh auth status`
3. Check the log file: `cat .claude/pr-monitor.log`

## Integration with Claude Code

When Claude Code starts, it will display a reminder that PR monitoring is configured. The monitoring log is also tracked in `.claude/pr-monitor.log` for easy reference.

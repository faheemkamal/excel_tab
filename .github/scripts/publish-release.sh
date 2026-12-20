#!/usr/bin/env bash
# Publishes the version named in package.sh as a GitHub release, unless that release exists
# already: tag v<version> on the current commit, release/WorkbookTabs-<version>.zip attached, and
# the section "## <version>" of CHANGELOG.md as "What's new". Run by .github/workflows/release.yml
# (GitHub Actions provides GH_TOKEN, GITHUB_SHA, GITHUB_REPOSITORY and GITHUB_SERVER_URL).
set -euo pipefail
cd "$(dirname "$0")/../.."

version=$(sed -n 's/^VERSION=\([0-9][0-9.]*\)[[:space:]]*$/\1/p' package.sh | head -n 1)
if [ -z "$version" ]; then
    echo "::error::package.sh has no VERSION=x.y.z line"
    exit 1
fi
tag="v$version"
zip="release/WorkbookTabs-$version.zip"
repo_url="${GITHUB_SERVER_URL:-https://github.com}/${GITHUB_REPOSITORY:?GITHUB_REPOSITORY is not set}"

if gh release view "$tag" >/dev/null 2>&1; then
    echo "Release $tag exists already: nothing to publish."
    exit 0
fi
if [ ! -f "$zip" ]; then
    echo "::error::$zip is missing: build it with ./package.sh and commit it"
    exit 1
fi

# The lines under "## <version> ..." up to the next "## " heading, without blank lines around
# them. Release notes keep line breaks, so a list item's wrapped lines are joined into one.
changes=$(awk -v v="$version" '
    /^## / { if (found) exit; if ($2 == v) found = 1; next }
    !found { next }
    /^[[:space:]]+[^[:space:]]/ && n > 0 && line[n] != "" && $0 !~ /^[[:space:]]*([-*+]|[0-9]+\.)[[:space:]]/ {
        sub(/^[[:space:]]+/, ""); line[n] = line[n] " " $0; next
    }
    { line[++n] = $0 }
    END {
        first = 1; while (first <= n && line[first] ~ /^[[:space:]]*$/) first++
        last = n; while (last >= first && line[last] ~ /^[[:space:]]*$/) last--
        for (i = first; i <= last; i++) print line[i]
    }' CHANGELOG.md)
if [ -z "$changes" ]; then
    echo "::error::CHANGELOG.md has no section \"## $version\""
    exit 1
fi

notes=$(mktemp)
{
    cat <<'TEXT'
Tabs for your open workbooks in Excel for Windows (Excel 2013 – Microsoft 365, 64-bit or 32-bit): one tab per workbook right above the grid, and one Excel window instead of a separate window per workbook. Click a tab to switch, middle-click to close, drag to reorder, **Ctrl+Alt+Left / Right** to switch from the keyboard. Right-click a tab to move it into a window of its own, add it to another window, or merge all windows back into one.

## Install

TEXT
    printf '1. Download **WorkbookTabs-%s.zip** below and extract it.\n' "$version"
    cat <<'TEXT'
2. Close Excel.
3. Double-click `Install.cmd` (no administrator rights needed), then start Excel.

To update from an earlier version, do the same. To remove the add-in, close Excel and double-click `Uninstall.cmd`.

TEXT
    printf "## What's new in %s\n\n%s\n\n" "$version" "$changes"
    cat <<'TEXT'
## Notes

- If a window's ribbon is ever missing, right-click a tab → **Restore Ribbon in This Window**, and please open an issue with the log file `%LOCALAPPDATA%\WorkbookTabs\WorkbookTabs.log`.
TEXT
    printf -- '- All versions: [CHANGELOG.md](%s/blob/%s/CHANGELOG.md)\n' "$repo_url" "$tag"
} >"$notes"

gh release create "$tag" "$zip" --target "${GITHUB_SHA:?GITHUB_SHA is not set}" \
    --title "Workbook Tabs for Excel $version" --notes-file "$notes" --latest
echo "Published $tag with $zip."

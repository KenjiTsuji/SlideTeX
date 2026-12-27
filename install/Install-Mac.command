#!/bin/sh
set -eu
id='dd4ac5bd-087b-4bc5-a491-e930106bc6b9'
source_path="$(cd "$(dirname "$0")" && pwd)/SlideTeX.xml"
target_dir="${HOME:?}/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
target="$target_dir/SlideTeX.xml"

if ! grep -Fq "$id" "$source_path"; then
  echo 'Extract the ZIP, then run this file from the folder containing SlideTeX.xml.' >&2
  exit 1
fi
if [ -L "$target" ] || { [ -e "$target" ] && ! grep -Fq "$id" "$target"; }; then
  echo 'Another file exists at this path. No changes were made.' >&2
  exit 1
fi

echo 'Quit PowerPoint. This will register SlideTeX for the current user.'
echo "Destination $target"
echo 'Hosted at @PANE_URL@'
echo 'The add-in can read and write the open presentation. Updates replace the existing SlideTeX manifest.'
printf 'Register SlideTeX? [y/N] '
read -r answer
case "$answer" in [yY]) ;; *) exit 1 ;; esac
mkdir -p "$target_dir"
cp "$source_path" "$target"
echo 'Registered. Start PowerPoint and choose SlideTeX under Home - Add-ins.'

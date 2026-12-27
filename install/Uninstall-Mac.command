#!/bin/sh
set -eu
id='dd4ac5bd-087b-4bc5-a491-e930106bc6b9'
target="${HOME:?}/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/SlideTeX.xml"
if [ -L "$target" ] || [ ! -f "$target" ] || ! grep -Fq "$id" "$target"; then
  echo 'Matching SlideTeX.xml not found. No changes were made.' >&2
  exit 1
fi
echo 'Quit PowerPoint. This removes only the SlideTeX manifest.'
echo "$target"
printf 'Unregister SlideTeX? [y/N] '
read -r answer
case "$answer" in [yY]) ;; *) exit 1 ;; esac
rm "$target"
echo 'Unregistered. Your presentations and equations are unchanged.'

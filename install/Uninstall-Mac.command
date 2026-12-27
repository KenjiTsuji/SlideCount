#!/bin/sh
set -eu
id='909e9c7f-d872-4751-bd47-c797fad16de0'
target="${HOME:?}/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/SlideCount.xml"
if [ -L "$target" ] || [ ! -f "$target" ] || ! grep -Fq "$id" "$target"; then
  echo 'Matching SlideCount.xml not found. No changes were made.' >&2
  exit 1
fi
echo 'Quit PowerPoint. This removes only the SlideCount manifest.'
echo "$target"
printf 'Unregister SlideCount? [y/N] '
read -r answer
case "$answer" in [yY]) ;; *) exit 1 ;; esac
rm "$target"
echo 'Unregistered. Your presentations and page numbers are unchanged.'

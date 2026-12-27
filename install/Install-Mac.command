#!/bin/sh
set -eu
id='909e9c7f-d872-4751-bd47-c797fad16de0'
source_path="$(cd "$(dirname "$0")" && pwd)/SlideCount.xml"
target_dir="${HOME:?}/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
target="$target_dir/SlideCount.xml"

if ! grep -Fq "$id" "$source_path"; then
  echo 'Extract the ZIP, then run this file from the folder containing SlideCount.xml.' >&2
  exit 1
fi
if [ -L "$target" ] || { [ -e "$target" ] && ! grep -Fq "$id" "$target"; }; then
  echo 'Another file exists at this path. No changes were made.' >&2
  exit 1
fi

echo 'Quit PowerPoint. This will register SlideCount for the current user.'
echo "Destination $target"
echo 'Hosted at @PANE_URL@'
echo 'The add-in can read and write the open presentation. Updates replace the existing SlideCount manifest.'
printf 'Register SlideCount? [y/N] '
read -r answer
case "$answer" in [yY]) ;; *) exit 1 ;; esac
mkdir -p "$target_dir"
cp "$source_path" "$target"
echo 'Registered. Start PowerPoint and choose SlideCount under Home - Add-ins.'

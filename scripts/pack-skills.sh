#!/bin/sh
# Builds one zip per skill for upload to claude.ai (Customize, Skills, Upload a skill).
# Each zip holds the skill folder with SKILL.md inside it.
set -e
cd "$(dirname "$0")/../plugins/postie-skills/skills"
out=../../../skills-zips
mkdir -p "$out"
for d in */; do
  name="${d%/}"
  rm -f "$out/$name.zip"
  zip -qrX "$out/$name.zip" "$name"
  echo "$out/$name.zip"
done

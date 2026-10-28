set -e
cd /tmp/claude-0/-home-claude/4b58ea71-eac9-545b-ae99-8b07d2297c19/scratchpad/docx
export NODE_PATH=/usr/local/lib/node_modules_global
node build.js /home/claude/draft/metodichka.md out0.docx $1
python3 post.py out0.docx out1.docx
python /mnt/skills/public/docx/scripts/office/soffice.py --headless --convert-to pdf out1.docx >/dev/null 2>&1
pdfinfo out1.pdf | grep Pages

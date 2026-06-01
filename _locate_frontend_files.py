from pathlib import Path

root = Path.cwd()
for path in sorted(root.rglob('*')):
    if not path.is_file():
        continue
    if path.name in {
        'package.json',
        'package-lock.json',
        'tailwind.css',
        'tailwind.config.js',
        'postcss.config.js',
    } or path.suffix == '.css':
        print(path)

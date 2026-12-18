# Rebuild index.html from index.src.html (inlines the logo + icon), then the 2.0 preview at v2/index.html
# (same code + the v2src/ layer: new shell, navigation, Home).
import os
s = open('index.src.html').read()
s = s.replace('/*LOGO*/', open('.logo.css').read().strip()).replace('<!--ICON-->', open('.icon.html').read().strip())
open('index.html', 'w').write(s)

tail = "\nloadSession();\nif(S.token) start(); else renderLogin();"
assert s.count(tail) == 1, 'startup line moved'
font = '<link rel="preconnect" href="https://cdn.jsdelivr.net"><link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@fontsource-variable/inter@5/index.css">'
v2 = s.replace('<title>Cash Recon Desk</title>', '<title>Cash Recon 2.0</title>' + font) \
      .replace('</head>', '<style>\n' + open('v2src/v2.css').read() + '\n</style>\n</head>', 1) \
      .replace(tail, '\n' + open('v2src/v2.js').read() + tail)
os.makedirs('v2', exist_ok=True)
open('v2/index.html', 'w').write(v2)

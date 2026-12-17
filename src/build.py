import base64
s=open('src/index.template.html').read()
L='data:image/webp;base64,'+base64.b64encode(open('src/logo.webp','rb').read()).decode()
I='data:image/png;base64,'+base64.b64encode(open('src/icon.png','rb').read()).decode()
s=s.replace('__LOGO__',L).replace('__ICON__',I)
open('index.html','w').write(s);print(len(s))

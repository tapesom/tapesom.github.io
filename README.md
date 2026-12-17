# Briefing de eventos · Tape Som

App web para o cliente preencher o briefing do evento (cerimônia, momentos especiais, recepção, festa, telão/LED) e enviar pelo WhatsApp. O link enviado abre uma visão organizada para o DJ.

- `index.html`: o app publicado (arquivo único, sem servidor).
- Contatos e valores ficam no bloco `TAPE` no início do script.
- Para editar: altere `src/index.template.html` e rode `python3 src/build.py` na raiz do repositório para gerar o `index.html` com a logo embutida.

Os dados do briefing não ficam guardados em servidor: vão dentro do link (`#b=...`).

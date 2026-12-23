# Responsividade no celular

Feita em 23/12/2026 e testada só em celular **simulado** (Chromium com toque, em 360, 390 e 768 px, mais o celular deitado). Falta conferir em aparelhos de verdade.

## O que foi feito

1. [x] **Modo compacto** por largura do componente (`ResizeObserver`, não `@media`: o U2 pode estar numa coluna estreita de outra página).
2. [x] **Faixa compacta:** uma linha com os comandos mais usados e o resto num painel que sobe de baixo; botões de 44 px.
3. [x] **Campos com letra de 16 px** ou mais no modo compacto (sem o zoom do iOS).
4. [x] **Teclado virtual:** seguir `visualViewport` e manter a célula em edição visível.
5. [x] **Alças de seleção** grandes nos dois cantos do intervalo, para ajustar com o dedo.
6. [x] **Barra de ações** ao selecionar (copiar, colar, limpar, mais): hoje o menu depende do botão direito.
7. [x] **Filtro, divisas de coluna e quadradinhos de grupo** com área de toque maior.
8. [x] **Diálogos** em tela cheia quando estreito, com os botões sempre visíveis; conferir todos.
9. [x] **Abas:** rolar com o dedo; o menu da aba por toque longo (também nos cabeçalhos e nos gráficos, imagens e formas).
10. [x] **Recortes da tela** (`safe-area-inset`) e modo paisagem.
11. [x] **Testes:** e2e em 360, 390 e 768 px (seções "Celular" e "Toque").
12. [ ] **Conferir num Android e num iPhone de verdade.**

## O que conferir no aparelho

O simulador não tem teclado virtual, recorte de tela nem a permissão de área de transferência do celular. Então, no aparelho:

- [ ] Tocar duas vezes numa célula do fim da tela: o teclado abre e a célula continua à vista.
- [ ] Focar um campo no iPhone não dá zoom na página.
- [ ] Copiar no U2 e colar noutro aplicativo, e o contrário.
- [ ] Com o celular deitado, nada fica atrás do recorte da câmera nem da barra de gestos.
- [ ] Segurar o dedo na grade não abre o menu do próprio navegador.
- [ ] Arrastar as alças da seleção e rolar uma planilha grande sem engasgar.

/**
 * Modo compacto (tela estreita ou celular deitado): as regras valem pelo tamanho do componente, não da página, porque o
 * U2 pode estar numa coluna de outra tela. O resto do U2 usa estilo no próprio elemento, por isso o `!important` aqui.
 */

/** O componente está apertado? `dedo` = a tela é de toque (um painel baixo no computador continua com a faixa normal). */
export const ehCompacto = (largura: number, altura: number, dedo: boolean): boolean => largura > 0 && (largura <= 640 || (dedo && altura <= 480 && largura <= 1000));

/** Px do componente cobertos pelo teclado virtual (0 = sem teclado, ou a página está ampliada com os dedos). */
export function cobertoPeloTeclado(fundo: number, alturaPagina: number, vv: { height: number; offsetTop: number; scale: number }): number {
  if (vv.scale > 1.05 || alturaPagina - vv.height < 100) return 0;
  return Math.max(0, Math.round(fundo - vv.offsetTop - vv.height));
}

const C = "[data-u2-compacto]";
/** Painel que sobe de baixo: menus, listas e o filtro. */
const FOLHAS = `${C}>[role=menu],${C}>[role=listbox],${C}>[role=dialog],${C} [data-u2-popup]`;

export const ESTILOS_COMPACTOS = `
${C}{-webkit-text-size-adjust:100%;--u2-esq:0px;--u2-dir:0px;--u2-baixo:0px}
${C}[data-u2-beirada]{--u2-esq:env(safe-area-inset-left,0px);--u2-dir:env(safe-area-inset-right,0px);--u2-baixo:env(safe-area-inset-bottom,0px)}
${C} button{touch-action:manipulation}
${C} input:not([data-editor]):not([type=checkbox]):not([type=radio]):not([type=color]),${C} select,${C} textarea:not([data-livre]){font-size:16px!important;min-height:40px;height:auto!important;box-sizing:border-box}
${C} input[type=checkbox],${C} input[type=radio]{width:22px;height:22px;flex:none}
${C} input[type=color]{min-width:44px;height:40px!important}

${C}>[data-u2-faixa]{padding:0!important}
${C} [data-u2-linha]{display:flex;align-items:center;padding:2px calc(4px + var(--u2-dir)) 2px calc(4px + var(--u2-esq))}
${C} [data-u2-atalhos]{display:flex;flex:1;min-width:0;overflow-x:auto;scrollbar-width:none}
${C} [data-u2-linha] button{min-width:46px!important;height:44px!important;flex:none}
${C} [data-u2-linha] svg,${C} [data-u2-cartao] svg{width:22px;height:22px}
${C} [data-u2-linha] [data-rotulo]{display:none}
${C}>[data-u2-folha]{flex:none;display:flex;flex-direction:column;max-height:44%;padding:0 var(--u2-dir) 0 var(--u2-esq)}
${C}>[data-u2-folha][hidden]{display:none}
${C} [data-u2-guias]{overflow-x:auto;padding:0!important;flex:none;scrollbar-width:none}
${C} [data-u2-guias] button{min-height:44px;padding:0 14px!important;font-size:15px!important;flex:none}
${C} [data-u2-cartao]{flex-wrap:wrap;gap:0;overflow:hidden auto!important;border-width:1px 0 0!important;border-radius:0!important;padding:0 8px!important;min-height:0!important;align-content:flex-start}
${C} [data-u2-cartao]>div{flex-wrap:wrap;width:100%;border-right:none!important;border-bottom:1px solid var(--pl-borda);padding:4px 0!important}
${C} [data-u2-cartao]>div div{flex-direction:row!important;justify-content:flex-start!important;flex-wrap:wrap}
${C} [data-u2-cartao] button{min-width:44px!important;min-height:44px;font-size:14px!important}
${C} [data-u2-cartao] button [data-rotulo]{font-size:13px!important}

${C}>[data-u2-barra]{gap:4px!important;padding:2px calc(6px + var(--u2-dir)) 2px calc(6px + var(--u2-esq))!important}
${C}>[data-u2-barra] span{min-width:40px;line-height:40px;text-align:center;padding:0!important;font-size:18px}
${C}>[data-u2-barra] span[data-u2-fx]{display:none}
${C}>[data-u2-area]{margin:0 var(--u2-dir) 0 var(--u2-esq)}
${C}>[data-u2-abas]{padding:0 calc(6px + var(--u2-dir)) var(--u2-baixo) calc(6px + var(--u2-esq))!important;scrollbar-width:none;flex:none}
${C}>[data-u2-abas] button{min-height:44px;min-width:44px;font-size:15px!important;flex:none}
${C}[data-u2-digitando]>[data-u2-faixa],${C}[data-u2-digitando]>[data-u2-folha],${C}[data-u2-digitando]>[data-u2-abas]{display:none!important}

${FOLHAS}{position:absolute!important;left:0!important;right:0!important;top:auto!important;bottom:var(--u2-teclado,0px)!important;width:auto!important;max-height:min(70%,480px)!important;overflow:auto!important;box-sizing:border-box!important;border-radius:14px 14px 0 0!important;padding:8px calc(8px + var(--u2-dir)) calc(8px + var(--u2-baixo)) calc(8px + var(--u2-esq))!important;box-shadow:0 -4px 24px rgba(0,0,0,.3)!important;overscroll-behavior:contain}
${C} [role=menuitem],${C} [role=option],${C} [data-u2-item]{min-height:44px;font-size:16px!important;padding:10px 12px!important;box-sizing:border-box}
${C} [data-u2-cores]{grid-template-columns:repeat(8,1fr)!important;gap:6px!important}
${C} [data-u2-cores] button{width:100%!important;height:38px!important}

${C}>div:has(>[role=dialog]),${C}>div:has(>[role=alertdialog]){position:absolute!important;bottom:var(--u2-teclado,0px)!important}
${C}>div:has(>[role=dialog]){align-items:flex-start!important}
${C}>div>[role=dialog]{width:100%!important;max-width:none!important;max-height:100%!important;overflow:auto!important;box-sizing:border-box!important;border-radius:0 0 14px 14px!important;padding:16px calc(16px + var(--u2-dir)) 0 calc(16px + var(--u2-esq))!important;overscroll-behavior:contain}
${C}>div>[role=dialog]>:last-child{position:sticky;bottom:0;z-index:1;background:var(--pl-faixaBg);padding:10px 0 calc(10px + var(--u2-baixo))}
${C}>div>[role=dialog] div{flex-wrap:wrap;max-width:100%}
${C}>div>[role=dialog] :is(input:not([type=checkbox]):not([type=radio]):not([type=color]),select,textarea){min-width:0;max-width:100%}
${C} [role=dialog] button,${C} [role=alertdialog] button{min-height:44px;min-width:44px;font-size:15px!important}
${C} [role=dialog] label{min-height:40px}
${C}>div>[role=dialog]>*{flex-shrink:0}
${C} [data-u2-ficha]{grid-template-columns:minmax(0,1fr) auto auto!important;border-bottom:1px solid var(--pl-borda);padding-bottom:8px}
${C} [data-u2-ficha]>input:not([type=color]){grid-column:1/-1}
${C} [data-u2-titulos]{display:none!important}
${C} [role=search]{left:6px!important;right:6px!important;width:auto!important;max-width:none!important}
${C} [role=search] button{min-width:44px;min-height:40px}
`;

## 2.3.15
- Logística: busca progressiva de vias em 5, 20 e 50 km; cálculo do ponto mais próximo sobre a geometria real da estrada; fallback de roteamento OSRM/FOSSGIS; validação do snap; preservação da distância até a via quando a rota falha; distinção entre ausência de resultados e indisponibilidade na busca de hospedagem.

## 2.3.15
- Logística: busca progressiva de vias em 5, 20 e 50 km; cálculo do ponto mais próximo sobre a geometria real da estrada; fallback de roteamento OSRM/FOSSGIS; validação do snap; preservação da distância até a via quando a rota falha; distinção entre ausência de resultados e indisponibilidade na busca de hospedagem.

# Changelog

## 2.3.14 — memorial, gráficos e revisão editorial
- Geração do memorial com arquivo temporário, finalização explícita do QPrinter, validação da assinatura PDF e substituição atômica do destino.
- Diagnóstico registra tamanho e caminho do memorial validado; falhas passam a indicar arquivo ausente/incompleto ou assinatura inválida.
- Painel financeiro ampliado: rosca, legenda, barras, rótulos, valores e espaçamento maiores, com altura dinâmica para evitar corte das etapas.
- Removidas integralmente do relatório as seções de enquadramento normativo e premissas/limitações/fontes; sumário e conclusão renumerados.
- Corrigida a mensagem de indisponibilidade do OpenStreetMap para não truncar a frase.


## 2.3.10 — QFont compatibility fix
- Corrected fractional font sizes in the QGIS layout using `QFont.setPointSizeF()`, avoiding the PyQt overload error when creating the A4 map.


## 2.3.10 — publication preparation

- Updated plugin documentation and English short description.
- Synchronized core version diagnostics with package version.
- Replaced obsolete 2.3.4 release tests with version-neutral 2.3.10 checks.
- Separated the installable plugin package from the development source package.
- Documented dependencies, data limitations, privacy and release validation.

## 2.3.8

- Revised technical report pagination and memorial layout.
- A4 landscape topographic map and explicit `Planta_Topografica_mapa_qgis` output names.

## 2.3.7

- Individual-page layout for technical sections 1–8.

## 2.3.6

- Report and memorial pagination refinements.

## 2.3.5

- Removed authenticated SIGEF GEO/SNCR login flows; local spatial intersections retained.

## 2.3.11
- Memorial: quadro de identificação separado em página própria; quadro de coordenadas começa na página seguinte.
- Memorial: paginação dos vértices em blocos equilibrados para evitar páginas quase vazias.
- Relatório: removido título órfão dos gráficos; painel financeiro mais compacto.

## 2.3.12
- Cadastral audit now reports both polygon areas, intersection, overlap, symmetric difference and the area-comparison CRS.
- Climate table now displays every forecast day returned and explicitly identifies the summary period.
- Unavailable road routing is no longer presented as a confirmed zero-kilometre trip in the report or budget indicators.
- Memorial identification table now includes a concise geometry validation status.
- Version and diagnostic metadata synchronized.
\n## 2.3.13\n- Memorial: removed forced page break between property identification and coordinate/alignment tables; retained deliberate double spacing and automatic continuation for larger geometries.\n- Technical report: each main numbered chapter now starts on a new page while allowing long chapters to continue naturally.\n- Financial dashboard: increased chart canvas and labels, improved spacing and bar legibility, and dynamically sizes the chart to avoid clipping stage rows.\n
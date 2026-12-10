# GEOORÇAMENTO 2.3.15

[Repositório público](https://github.com/souayou/GEOORCAMENTO) · [Relatar problema](https://github.com/souayou/GEOORCAMENTO/issues)

**Análise preliminar e orçamento rápido de serviços de georreferenciamento rural no QGIS.**

## Apresentação

O **GEOORÇAMENTO** é uma versão inicial de uma ferramenta desenvolvida para auxiliar profissionais da agrimensura, cartografia, geoprocessamento e áreas relacionadas na elaboração rápida de orçamentos preliminares de serviços de georreferenciamento rural.

A ferramenta busca reunir, em um único fluxo de trabalho no QGIS, informações espaciais e técnicas que podem apoiar a avaliação inicial de um imóvel rural e a estimativa dos custos envolvidos.

A partir de uma feição poligonal selecionada, o plugin pode analisar:

- geometria, área, perímetro e vértices;
- referências geodésicas e elementos dos alinhamentos;
- acessibilidade e informações de logística mapeada;
- relevo, altimetria, solos e condições climáticas, conforme disponibilidade das fontes;
- interseções espaciais com camadas do INCRA/SIGEF/SNCI já carregadas no projeto QGIS.

## Produtos gerados

- **Relatório técnico** em PDF;
- **Memorial descritivo** com coordenadas e elementos dos alinhamentos em PDF;
- **Mapa topográfico** em formato A4, PDF e PNG;
- **Planilha de orçamento** detalhada em XLSX.

## Versão inicial e limitações

Esta é uma **versão inicial**, disponibilizada para apoiar a rotina dos profissionais e agilizar a elaboração de estimativas preliminares. Os resultados devem ser revisados pelo profissional responsável antes de qualquer utilização técnica ou comercial.

As análises dependem da qualidade da geometria selecionada, do sistema de referência, das camadas disponíveis no projeto e da disponibilidade e qualidade dos serviços públicos consultados. Uma via identificada em mapa não comprova, por si só, condições reais de acesso. Dados remotos de relevo e clima não substituem observações de campo.

Os valores apresentados são estimativas para planejamento e não substituem levantamento de campo, avaliação técnica detalhada, análise jurídica, responsabilidade profissional, ART ou certificação pelo SIGEF.

O plugin não realiza autenticação no SIGEF GEO ou SNCR e não solicita nem armazena login, senha, chave de API ou token.

## Requisitos

- QGIS 3.28 ou superior na série QGIS 3.x.
- Pacotes Python no ambiente utilizado pelo QGIS:
  - **Obrigatório:** `openpyxl` para geração da planilha XLSX;
  - **Utilizado nas consultas on-line:** `requests`;
  - **Opcionais:** `matplotlib`, `PyMuPDF` (`fitz`), `pypdf` e `PyPDF2`, para recursos complementares.

O plugin não instala automaticamente pacotes Python. As dependências devem estar disponíveis no ambiente Python associado à instalação do QGIS.

## Instalação

1. No QGIS, acesse **Complementos → Gerenciar e Instalar Complementos**.
2. Após a publicação no repositório oficial, pesquise por **GEOORÇAMENTO**.
3. Selecione o complemento e instale.
4. Ative uma camada poligonal e selecione a feição que deseja analisar.
5. Acesse **Vetor → GEOORÇAMENTO** ou utilize o botão correspondente na barra de ferramentas.

Para versões de desenvolvimento, utilize a opção **Instalar a partir de ZIP**.

## Fluxo básico de utilização

1. Carregue a camada do imóvel e, quando disponíveis, as camadas locais de interesse (INCRA/SIGEF/SNCI, solos ou elevação).
2. Configure um SRC adequado ao projeto e selecione uma feição poligonal.
3. Execute o GEOORÇAMENTO e confira os parâmetros solicitados.
4. Escolha a pasta de saída.
5. Revise a planilha XLSX, o relatório técnico, o memorial descritivo e o mapa.
6. Consulte o arquivo de diagnóstico e verifique eventuais fontes de dados indisponíveis antes de utilizar os resultados.

## Contato e contribuições

- **Instagram:** [@Geoayoubi](https://www.instagram.com/Geoayoubi/)
- **LinkedIn:** [Souhayl Ayoubi](https://www.linkedin.com/in/souhayl-ayoubi-04a4971a5/)

Sugestões, relatos de problemas e contribuições são bem-vindos para o aperfeiçoamento das próximas versões.

## Licença

GNU General Public License, versão 2. Consulte o arquivo `LICENSE`.


### Logística e acessibilidade — versão 2.3.15

A consulta viária passou a usar busca progressiva em raios de 5 km, 20 km e 50 km, com cálculo do ponto mais próximo diretamente sobre os segmentos da geometria viária do OpenStreetMap. O roteamento rodoviário utiliza fallback entre OSRM Demo e FOSSGIS OSRM Car. A distância imóvel–via é apresentada separadamente da distância rodoviária; falha de roteamento não apaga a identificação da via próxima. A consulta de hospedagens diferencia ausência de registros de falha do serviço.

As APIs públicas são serviços de melhor esforço, podem impor limites, mudar ou ficar indisponíveis. O relatório não certifica acesso físico, servidão, trafegabilidade, entrada ou autorização de passagem. Resultados devem ser conferidos em campo.

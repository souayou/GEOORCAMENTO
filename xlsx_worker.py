# -*- coding: utf-8 -*-
"""Worker XLSX isolado; não importa Qt, GDAL ou módulos QGIS."""
import sys, os, pickle, traceback, json, math
sys.modules['lxml'] = None
class _PortableCrs:
    def __init__(self, authid): self._authid = str(authid or '')
    def authid(self): return self._authid
C = {
    'matricula': 215.67, 'ccir_cib_itr': 86.27, 'compatibilidade': 129.40,
    'planejamento_lote': 3882.04,
    'combustivel_km': 0.95, 'consumo_km_l': 9.0, 'preco_combustivel_l': None, 'veiculo_dia': 300.00, 'desgaste_km': 0.65,
    'hospedagem_pessoa_dia': 185.00, 'hospedagem_pessoas': 3,
    'coordenador_dia': 380.00, 'tecnico_dia': 230.00,
    'auxiliar_dia': 155.00, 'apoio_dia': 0.00,
    'cadista_dia': 210.00, 'encargos': 0.32,
    'gnss_conjunto_dia': 300.00, 'gnss_conjuntos': 1,
    'acessorios_dia': 80.00, 'software_servico': 120.00,
    'materiais_dia': 90.00, 'processamento_lote': 5607.39,
    'ajustamento_lote': 3019.36, 'qualidade_lote': 5607.39,
    'planta': 474.47, 'memorial': 388.20, 'sigef': 474.47,
    'acompanhamento_sigef': 258.80, 'gestao_lote': 5607.39,
    'despesas_gerais': 0.05, 'bdi': 0.15, 'tributos': 0.14,
    'produtividade_km_dia': 5.0, 'min_dias': 1,
    'km_locais_dia': 35.0, 'raio_osm_m': 5000,
    'origem': ''
}

def excel_safe_value(value):
    """Converte valores complexos do QGIS para tipos aceitos pelo openpyxl."""
    if value is None:
        return None
    if isinstance(value, (str, int, float, bool)):
        if isinstance(value, float) and not math.isfinite(value):
            return None
        return value
    if isinstance(value, dict):
        try:
            return json.dumps(value, ensure_ascii=False, default=str, sort_keys=True)
        except Exception:
            return str(value)
    if isinstance(value, (list, tuple, set)):
        try:
            return json.dumps(list(value), ensure_ascii=False, default=str)
        except Exception:
            return '; '.join(str(x) for x in value)
    try:
        if hasattr(value, 'isNull') and value.isNull():
            return None
    except Exception:
        pass
    try:
        return str(value)
    except Exception:
        return repr(value)

def incra_portaria_12_reference():
    """Tabela integral de preços médios da Portaria INCRA 12/2025.

    Não converte o score heurístico do analisador em pontuação oficial:
    a Portaria exige avaliação própria de seis critérios (art. 3º).
    """
    raw = [
        (6, 15, 5.00, 747.52, 49.83, 617.79),
        (16, 25, 4.25, 897.03, 59.80, 741.34),
        (26, 35, 3.50, 1571.64, 104.78, 1298.88),
        (36, 45, 2.15, 2023.23, 134.88, 1672.09),
        (46, 55, 1.25, 2474.20, 164.95, 2044.80),
        (56, 60, 0.80, 3043.12, 202.87, 2514.97),
    ]
    return [
        {"min": lo, "max": hi, "productivity": prod,
         "km": km, "ha": ha, "lot": lot,
         "km_low": km * .90, "km_high": km * 1.10,
         "ha_low": ha * .90, "ha_high": ha * 1.10,
         "lot_low": lot * .90, "lot_high": lot * 1.10}
        for lo, hi, prod, km, ha, lot in raw
    ]

def _make_xlsx_impl(path, info, m, route, osm, terrain, weather, score, level, reasons, budget, origin, location, api_notes, basemap_status, bdg=None, incra_hits=None, soil=None, vtn=None):
    from openpyxl import Workbook
    from openpyxl.cell.cell import MergedCell
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.chart import BarChart, PieChart, Reference
    from openpyxl.utils import get_column_letter
    wb=Workbook()
    try:
        wb.properties.creator = 'GEOORÇAMENTO — QGIS'
        wb.properties.title = 'Analise tecnica e orcamento preliminar'
        wb.properties.subject = 'Relatorio auxiliar de analise territorial'
    except Exception:
        pass
    ws=wb.active; ws.title='Resumo'
    navy='17365D'; blue='D9EAF7'; pale='F3F6F9'; orange='FCE4D6'; white='FFFFFF'
    ws.merge_cells('A1:D1'); ws['A1']='ANALISE TECNICA E ORCAMENTO PRELIMINAR'; ws['A1'].font=Font(size=16,bold=True,color=white); ws['A1'].fill=PatternFill('solid',fgColor=navy)
    summary=[('Imovel',info['name']),('Camada QGIS',info['layer']),('FID',info['fid']),('Localidade aproximada',location),('Via mapeada mais proxima',route.get('access_name','Nao identificada') if route else 'Nao identificada'),('Distancia imovel-via mapeada (km)',route.get('access_distance_km','Indisponivel') if route else 'Indisponivel'),('Area (ha)',m['area_ha']),('Perimetro (km)',m['perim_km']),('Vertices externos',m['outer_vertices']),('Vertices internos',m['inner_vertices']),('Total de vertices',m['vertices_total']),('Lado medio externo (m)',m['mean_seg_m']),('Menor lado externo (m)',m['min_seg_m']),('Maior lado externo (m)',m['max_seg_m']),('Indice P/perimetro do circulo equivalente',m['compactness']),('CRS de calculo',m['utm'].authid()),('Complexidade indicativa',level+' | score '+str(score)),('Dias de campo informados/adotados',budget['days']),('Dias de campo sugeridos pela produtividade',budget.get('suggested_days','Nao calculado')),('Produtividade de referencia (km de perimetro/dia)',C.get('produtividade_km_dia','Nao informada')),('Dias de transito estimados',budget.get('transit_days',0)),('Dias totais fora da base',budget.get('total_away_days',budget['days'])),('Equipe considerada (profissionais)',budget.get('team_size',3)),('Hospedagem/alimentacao (pessoa-dia)',budget.get('lodging_person_days',0)),('Origem logistica (capital mais proxima ou origem manual)',origin),('Rota rodoviaria de ida (km)',route['dist_km'] if route else 'Nao calculada'),('Tempo estimado de ida (h)',route['dur_h'] if route else 'Nao calculado'),('Vias OSM no raio (un.)',osm['vias_total'] if osm else 'Nao consultado'),('Mapa-base',basemap_status),('Preco global preliminar (R$)',budget['total']),('Preco estimado (R$/ha)',budget['price_ha']),('Preco estimado (R$/km perimetro)',budget['price_perim_km']),('Altitude media estimada (m)',terrain['elev_mean_m'] if terrain else 'Indisponivel'),('Amplitude altimetrica (m)',terrain['relief_m'] if terrain else 'Indisponivel'),('Declividade media amostral (%)',terrain['slope_mean_pct'] if terrain else 'Indisponivel'),('Precipitacao historica recente (mm)',weather['history_precip_total_mm'] if weather else 'Indisponivel'),
      ('Classe pedologica dominante',soil.get('legend') or soil.get('class_symbol') if soil else 'Indisponivel'),
      ('Pontos amostrais de solo',soil.get('sample_count') if soil else 'Indisponivel'),
      ('VTN municipios comparados',len(vtn.get('matched_rows',[])) if vtn else 0),
      ('Perfil climatico recente considerado',(weather.get('climate_start','')+' a '+weather.get('climate_end','')) if weather else 'Indisponivel')]
    for i,(a,b) in enumerate(summary,3): ws.cell(i,1,a); ws.cell(i,2,b)
    for row in ws.iter_rows(min_row=3,max_row=2+len(summary),min_col=1,max_col=2):
        row[0].font=Font(bold=True,color=navy); row[0].fill=PatternFill('solid',fgColor=blue); row[1].fill=PatternFill('solid',fgColor=pale)
    ws.column_dimensions['A'].width=43; ws.column_dimensions['B'].width=65
    for r in range(3,3+len(summary)):
        if isinstance(ws.cell(r,2).value,(int,float)): ws.cell(r,2).number_format='#,##0.00'
    row=3+len(summary)+1; ws.cell(row,1,'RESSALVA'); ws.cell(row,1).font=Font(bold=True,color='9C0006')
    ws.merge_cells(start_row=row+1,start_column=1,end_row=row+3,end_column=4)
    ws.cell(row+1,1,'Estimativa paramétrica. API e dados OSM nao comprovam acesso autorizado, trafegabilidade, relevo, vegetacao, condicao de marcos ou disponibilidade de confrontantes. Confirmar em vistoria e validar os custos e tributos antes da proposta.')
    ws.cell(row+1,1).alignment=Alignment(wrap_text=True,vertical='top')

    wv=wb.create_sheet('Vertices e azimutes'); wv.append(['Vertice','Parte','Anel','E inicial (m)','N inicial (m)','Latitude (DMS)','Longitude (DMS)','Latitude (decimal)','Longitude (decimal)','Vertice seguinte','Distancia (m)','Azimute (graus)','Azimute (DMS)','Rumo quadrantal'])
    for v in m['vertex_rows']: wv.append([v['vertice'],v['parte'],v['anel'],v['x'],v['y'],v.get('lat_dms'),v.get('lon_dms'),v.get('lat'),v.get('lon'),v['proximo'],v['dist_m'],v['az_graus'],v['az_dms'],v['rumo']])
    wc=wb.create_sheet('Composicao de custos'); wc.append(['Etapa','Atividade / componente','Quantidade','Unidade','Preco unitario (R$)','Subtotal (R$)'])
    for x in budget['detail']: wc.append([x['etapa'],x['descricao'],x['quantidade'],x['unidade'],x['unitario'],x['subtotal']])
    start=wc.max_row+2
    for label,val in [('Custo direto (sem reserva)',budget['direct_before_reserve']),('Reserva operacional estimativa ({:.0f}%)'.format(budget.get('reserve_rate',0.05)*100),budget['reserve']),('Base após reserva técnica',budget['direct']),('Despesas gerais ({:.0f}%)'.format(C['despesas_gerais']*100),budget['overhead']),('BDI ({:.0f}%)'.format(C['bdi']*100),budget['bdi']),('Provisao fiscal estimativa ({:.0f}%)'.format(budget.get('tax_rate',C['tributos'])*100),budget['tax']),('PRECO GLOBAL PRELIMINAR',budget['total'])]:
        wc.cell(start,1,label); wc.cell(start,5,val); start+=1
    chart=BarChart(); chart.type='bar'; chart.style=10; chart.title='Composicao por etapa'; chart.y_axis.title='Etapa'; chart.x_axis.title='R$'
    # agrega etapas para o grafico
    agg={}
    for x in budget['detail']: agg[x['etapa']]=agg.get(x['etapa'],0)+x['subtotal']
    data_row=wc.max_row+2; wc.cell(data_row,1,'Etapa'); wc.cell(data_row,2,'Valor (R$)')
    for j,(k,v) in enumerate(agg.items(),data_row+1): wc.cell(j,1,k); wc.cell(j,2,v)
    chart.add_data(Reference(wc,min_col=2,min_row=data_row,max_row=data_row+len(agg)),titles_from_data=True); chart.set_categories(Reference(wc,min_col=1,min_row=data_row+1,max_row=data_row+len(agg))); chart.height=9; chart.width=18; wc.add_chart(chart,'G2')
    pie=PieChart(); pie.title='Participacao dos custos por etapa'; pie.add_data(Reference(wc,min_col=2,min_row=data_row,max_row=data_row+len(agg)),titles_from_data=True); pie.set_categories(Reference(wc,min_col=1,min_row=data_row+1,max_row=data_row+len(agg))); pie.height=9; pie.width=14; wc.add_chart(pie,'G20')

    # Aba de referências monetárias: tabela integral INCRA e referências históricas AETESP.
    wr=wb.create_sheet('Referencias monetarias')
    wr.append(['REFERÊNCIAS MONETÁRIAS — COMPARAÇÃO, NÃO TARIFA AUTOMÁTICA'])
    wr.append(['Fonte','Data-base','Pontuação oficial','Rendimento (km/dia)','Unidade','Preço unitário (R$)','Limite -10%','Limite +10%','Observação'])
    for rr in incra_portaria_12_reference():
        for unit,price,low,high in [
            ('km linear',rr['km'],rr['km_low'],rr['km_high']),
            ('hectare',rr['ha'],rr['ha_low'],rr['ha_high']),
            ('lote',rr['lot'],rr['lot_low'],rr['lot_high'])
        ]:
            wr.append(['Portaria INCRA nº 12/2025','23/04/2025',
                       '{}–{}'.format(rr['min'],rr['max']),rr['productivity'],
                       unit,price,low,high,
                       'Referência para o escopo institucional da Portaria; variação de ±10% na nota [1].'])
    for row in [
        ['AETESP/APEAESP','jan/2015','—','—','km - poligonal classe I-P',1417.00,'','','Valor nominal histórico; não atualizado monetariamente.'],
        ['AETESP/APEAESP','jan/2015','—','—','km - poligonal classe V-P',715.00,'','','Valor nominal histórico; não atualizado monetariamente.'],
        ['AETESP/APEAESP','jan/2015','—','—','ha - planialtimétrico classe III-PA',1303.00,'','','Topografia; escopo distinto de georreferenciamento SIGEF.'],
        ['AETESP/APEAESP','jan/2015','—','—','ha - planialtimétrico classe IV-PA',1628.00,'','','Topografia; escopo distinto de georreferenciamento SIGEF.'],
        ['AETESP/APEAESP','jan/2015','—','—','ha - cadastral classe I-PAC',3195.00,'','','Topografia cadastral; escopo distinto de georreferenciamento SIGEF.'],
        ['AETESP/APEAESP','jan/2015','—','—','ha - cadastral classe II-PAC',5592.00,'','','Topografia cadastral; escopo distinto de georreferenciamento SIGEF.'],
        ['APEAESP','jan/2009','—','—','Referência metodológica histórica','','','','Não utilizada na formação do preço atual.'],
        ['Orçamento deste imóvel','data da execução','score interno','—','Preço global',budget['total'],'','','Composição paramétrica do imóvel; não confundir com VTN.'],
        ['Orçamento deste imóvel','data da execução','score interno','—','Preço por hectare',budget['price_ha'],'','','Indicador de serviço, não valor da terra.'],
        ['Orçamento deste imóvel','data da execução','score interno','—','Preço por km de perímetro',budget['price_perim_km'],'','','Indicador de serviço, não valor da terra.'],
        ['Ressalva','—','—','—','Classificação oficial','','','','Score heurístico não substitui os seis critérios do art. 3º da Portaria.']
    ]:
        wr.append(row)
    wr.column_dimensions['A'].width=30; wr.column_dimensions['B'].width=16
    wr.column_dimensions['C'].width=20; wr.column_dimensions['D'].width=20
    wr.column_dimensions['E'].width=38; wr.column_dimensions['F'].width=22
    wr.column_dimensions['G'].width=20; wr.column_dimensions['H'].width=20
    wr.column_dimensions['I'].width=75
    wl=wb.create_sheet('Logistica e APIs')
    logs=[('Parametro','Resultado'),('Origem logistica (capital mais proxima ou origem manual)',origin),('Destino aproximado',location),('Destino logistico (via mapeada)',route.get('access_name','Centroide do imovel') if route else 'Nao calculado'),('Tipo de via',route.get('access_highway','') if route else ''),('Superficie mapeada',route.get('access_surface','') if route else ''),('Distancia em linha reta imovel-via (km)',route.get('access_distance_km','') if route else ''),('Acesso mapeado',route.get('access_status','') if route else 'Nao identificado'),('Distancia rodoviaria de ida (km)',route['dist_km'] if route else 'Indisponivel'),('Tempo rodoviario de ida (h)',route['dur_h'] if route else 'Indisponivel'),('Distancia ida e volta (km)',budget['route_roundtrip_km']),('Deslocamento local estimado (km)',budget['local_km']),('Vias OSM no raio',osm['vias_total'] if osm else 'Indisponivel'),('Tipos de vias',json.dumps(osm.get('vias_por_tipo',{}),ensure_ascii=False) if osm else 'Indisponivel'),('Roteamento','OSRM publico / OpenStreetMap'),('Geocodificacao','Nominatim / OpenStreetMap'),('Contexto viario','Overpass API / OpenStreetMap'),('Modelo de elevacao','Open-Meteo Elevation / Copernicus GLO-90'),('Previsao meteorologica','Open-Meteo Forecast API'),('Reanalise historica','Open-Meteo Historical Weather API / ERA5-Land'),('Pedologia','IBGE / PronaSolos, mapa 1:250.000'),('VTN municipal','Receita Federal, tabela VTN 2026; municipios proximos via OSM'),('Mapa-base',basemap_status),('Atribuicao','Imagem Esri World Imagery: Esri, Maxar, Earthstar Geographics e colaboradores; © OpenStreetMap contributors (se usado fallback); Copernicus DEM; Open-Meteo'),('Licenca API Open-Meteo','Verificar plano/termos para uso comercial')]
    for r in logs: wl.append(r)
    if api_notes:
        wl.append(['Avisos',''])
        for note in api_notes: wl.append([note,''])
    wt=wb.create_sheet('Relevo e declividade')
    wt.append(['Indicador','Resultado','Unidade / observacao'])
    if terrain:
        terrain_rows=[
            ('Fonte',terrain['provider'],'Copernicus DEM GLO-90'),
            ('Resolucao nominal',terrain['resolution_m'],'m'),
            ('Amostras validas',terrain['sample_count'],'pontos'),
            ('Altitude minima',terrain['elev_min_m'],'m'),
            ('Altitude P10',terrain.get('elev_p10_m'),'m'),
            ('Altitude mediana',terrain.get('elev_median_m'),'m'),
            ('Altitude media',terrain['elev_mean_m'],'m'),
            ('Altitude P90',terrain.get('elev_p90_m'),'m'),
            ('Altitude maxima',terrain['elev_max_m'],'m'),
            ('Desvio-padrao altimetrico',terrain.get('elev_std_m'),'m'),
            ('Amplitude altimetrica',terrain['relief_m'],'m'),
            ('Declividade media estimada',terrain['slope_mean_pct'],'%'),
            ('Declividade mediana',terrain.get('slope_median_pct'),'%'),
            ('Declividade P90',terrain.get('slope_p90_pct'),'%'),
            ('Declividade media estimada',terrain['slope_mean_deg'],'graus'),
            ('Declividade maxima amostral',terrain['slope_max_pct'],'%'),
            ('Pares de amostras usados',terrain['slope_count'],'pares'),
            ('Espacamento da grade X',terrain['grid_spacing_x_m'],'m'),
            ('Espacamento da grade Y',terrain['grid_spacing_y_m'],'m'),
            ('Metodo',terrain['method_note'],'limitacao metodologica')]
        for row in terrain_rows: wt.append(list(row))
        wt.append(['Classe de declividade','Contagem de pares','Participacao nos pares (%)'])
        for k,v in terrain['slope_classes'].items(): wt.append([k,v,terrain.get('slope_class_pct',{}).get(k,0)])
        wt.append(['Ponto de cota minima E (m)',terrain.get('min_sample',{}).get('x'),''])
        wt.append(['Ponto de cota minima N (m)',terrain.get('min_sample',{}).get('y'),''])
        wt.append(['Ponto de cota maxima E (m)',terrain.get('max_sample',{}).get('x'),''])
        wt.append(['Ponto de cota maxima N (m)',terrain.get('max_sample',{}).get('y'),''])
        wt.append(['E (m)','N (m)','Cota (m)'])
        for s in terrain['samples']: wt.append([s['x'],s['y'],s['elevation_m']])
    else:
        wt.append(['Consulta','Indisponivel','Sem dados de elevação; não inferir relevo plano.'])

    wweather=wb.create_sheet('Clima e campo')
    wweather.append(['Indicador / data','Resultado','Unidade'])
    if weather:
        wweather.append(['Fonte',weather['provider'],''])
        wweather.append(['Precipitacao acumulada historica',weather['history_precip_total_mm'],'mm'])
        wweather.append(['Horas com precipitacao historica',weather['history_precip_hours'],'h'])
        wweather.append(['Temperatura media historica',weather['history_temp_mean_c'],'°C'])
        wweather.append(['Umidade relativa media historica',weather.get('history_humidity_mean_pct'),'%' ])
        wweather.append(['Periodo historico',weather['history_start']+' a '+weather['history_end'],''])
        wweather.append(['Previsao diaria','',''])
        wweather.append(['Data','Precipitacao (mm)','Prob. precipitacao (%)','T min (C)','T max (C)','UR media (%)','Vento max (km/h)','Rajada max (km/h)','ET0 (mm)','Radiacao (MJ/m2)','Temp. aparente max (C)','Ponto de orvalho medio (C)','Umidade solo 0-7cm (m3/m3)','Umidade solo 7-28cm (m3/m3)'])
        for d in weather['forecast']:
            wweather.append([d['date'],d['precip_mm'],d['precip_prob_pct'],d['tmin_c'],d['tmax_c'],d.get('humidity_mean_pct'),d['wind_max_kmh'],d.get('gust_max_kmh'),d.get('et0_mm'),d.get('radiation_mj'),d.get('apparent_tmax_c'),d.get('dewpoint_mean_c'),d.get('soil_moisture_0_7'),d.get('soil_moisture_7_28')])
        wweather.append(['Historico 5 anos',weather.get('climate_start','')+' a '+weather.get('climate_end',''),''])
        wweather.append(['Mes','Precipitacao mensal media (mm)','T media (C)','T max media (C)','T min media (C)','UR media (%)','Vento max medio (km/h)','ET0 media (mm/dia)','Umidade solo 0-7cm','Umidade solo 7-28cm','Dias amostrados'])
        for cm in weather.get('monthly_climatology',[]):
            wweather.append([cm['month'],cm.get('rain_mean_mm'),cm.get('tmean_c'),cm.get('tmax_c'),cm.get('tmin_c'),cm.get('humidity_pct'),cm.get('wind_max_kmh'),cm.get('et0_mm_day'),cm.get('soil_moisture_0_7'),cm.get('soil_moisture_7_28'),cm.get('days_sampled')])
        wweather.append(['Ano','Precipitacao anual acumulada (mm)',''])
        for annual in weather.get('annual_precipitation',[]):
            wweather.append([annual.get('year'),annual.get('precip_mm'),''])
        wweather.append(['Percentual de dias secos (<1 mm)',weather.get('dry_day_fraction_pct'),'%'])
        wweather.append(['Nota',weather['note'],''])
    else:
        wweather.append(['Consulta','Indisponivel','Sem dados meteorologicos; validar previsao local.'])


    wsoil=wb.create_sheet('Solos e pedologia')
    wsoil.append(['Atributo pedologico','Resultado','Fonte / observacao'])
    if soil:
        soil_rows=[
            ('Fonte',soil.get('provider'),'IBGE / PronaSolos'),
            ('Escala cartografica',soil.get('scale'),'Mapa nacional 1:250.000'),
            ('Simbolo/classe',soil.get('class_symbol'),'Conforme atributo retornado'),
            ('Legenda',soil.get('legend'),'Unidade cartografica'),
            ('Ordem SiBCS',soil.get('order'),'1o nivel categorico'),
            ('Subordem SiBCS',soil.get('suborder'),'2o nivel categorico'),
            ('Grande grupo',soil.get('great_group'),'3o nivel categorico'),
            ('Subgrupo',soil.get('subgroup'),'4o nivel categorico'),
            ('Textura',soil.get('texture'),'Atributo da unidade mapeada'),
            ('Drenagem',soil.get('drainage'),'Somente se informado na base'),
            ('Relevo',soil.get('relief'),'Somente se informado na base'),
            ('Fase de erosao',soil.get('erosion'),'Somente se informado na base'),
            ('Pedregosidade',soil.get('stoniness'),'Somente se informado na base'),
            ('Rochosidade',soil.get('rockiness'),'Somente se informado na base'),
            ('Saturacao por aluminio',soil.get('aluminium_saturation'),'Somente se informado na base'),
            ('Limitacao metodologica',soil.get('method_note'),'Nao substitui analise de solo')
        ]
        for r in soil_rows: wsoil.append(list(r))
        wsoil.append(['Unidade mapeada','Pontos amostrais','Frequencia da amostra (%)','Ordem','Subordem','Grande grupo','Textura'])
        for cls in soil.get('classes',[]):
            wsoil.append([cls.get('mapping_unit'),cls.get('sample_count'),cls.get('sample_fraction_pct'),
                          cls.get('order'),cls.get('suborder'),cls.get('great_group'),cls.get('texture')])
        wsoil.append(['Atributo bruto','Valor'])
        for k,v in (soil.get('attributes') or {}).items():
            wsoil.append([k,excel_safe_value(v)])
    else:
        wsoil.append(['Consulta','Indisponivel','Sem resultado pedologico para a coordenada.'])

    wvtn=wb.create_sheet('VTN municipios')
    wvtn.append(['Municipio','Distancia aprox. (km)','UF','Lavoura boa (R$/ha)','Lavoura regular (R$/ha)','Lavoura restrita (R$/ha)','Pastagem plantada (R$/ha)','Silvicultura/pastagem natural (R$/ha)','Preservacao (R$/ha)','Exercicio','Fonte'])
    if vtn and vtn.get('matched_rows'):
        for row in vtn['matched_rows']:
            vals=row.get('values') or [None]*6
            near=next((x for x in (vtn.get('nearby') or {}).get('nearby_municipalities',[])
                       if x['municipality'].casefold()==row['municipality'].casefold()),{})
            wvtn.append([row['municipality'],near.get('distance_km'),row['uf']]+vals+[vtn.get('year'),row.get('source')])
    else:
        wvtn.append(['Sem dados','', '', '', '', '', '', '', '',vtn.get('year') if vtn else 2026,
                     (vtn.get('note') if vtn else 'Tabela oficial VTN nao consultada')])
    if vtn and vtn.get('nearby') and vtn['nearby'].get('nearby_municipalities'):
        wvtn.append([])
        wvtn.append(['Municipios identificados no entorno','Distancia aprox. (km)','Nivel administrativo'])
        for nrow in vtn['nearby']['nearby_municipalities']:
            wvtn.append([nrow['municipality'],nrow['distance_km'],nrow.get('admin_level')])

    wp=wb.create_sheet('Premissas e limitacoes'); notes=[
      'Fonte dos custos: parâmetros operacionais de referência do plugin, revisados para GNSS alugado e equipe de três profissionais. Locação, acessórios, software, materiais e deslocamentos devem ser confirmados por cotação regional. ART calculada pela Tabela A Confea 2026.',
      'Os custos variáveis de locação GNSS, acessórios, software por serviço e materiais/EPI são calculados por diária ou por serviço. Itens administrativos históricos ainda podem usar rateio de estrutura mensal; conferir a base efetiva de contratos e despesas antes de contratar.',
      'A equipe de campo segue as quantidades da composicao detalhada: 2 coordenadores/agrimensores, 2 tecnicos, 2 auxiliares e 1 apoio por dia. A hospedagem/alimentacao da planilha considera 4 pessoas. Essa divergencia deve ser validada.',
      'Produtividade padrao: 8 km de perimetro/dia, ajustavel. Dias calculados por perimetro/produtividade, acrescidos do fator heuristico de complexidade.',
      'A complexidade combina geometria, vias mapeadas e declividade amostral quando a API de elevação responde. Não mede diretamente vegetação, alagamento, condição real de estradas, cercas, marcos, confrontantes ou segurança.',
      'A declividade é estimada por diferenças de cotas entre pontos de uma grade amostral sobre o polígono, usando Copernicus DEM GLO-90 (90 m). Não é mapa de declividade contínuo nem substitui MDE local de maior resolução.',
      'A previsão Open-Meteo representa modelo meteorológico para coordenada representativa do imóvel; a reanálise histórica é estimativa em grade, não medição de pluviômetro instalado na fazenda.',
      'Pedologia consultada em mapa IBGE/PronaSolos na escala 1:250.000; frequências representam pontos amostrais e não percentuais de área. Não substitui levantamento de campo nem análise laboratorial.',
      'VTN: tabela oficial Receita Federal 2026, quando o PDF puder ser baixado e interpretado. Valores fiscais declarados por município e classe; não equivalem a preço de mercado ou avaliação individual.',
      'Municípios vizinhos são identificados por relações administrativas mapeadas no OpenStreetMap; distância ao ponto representativo é aproximada e deve ser validada na Malha Municipal oficial do IBGE.',
      'OSRM calcula rota sobre a rede viaria disponivel. A rota ate o ponto representativo/centroide e aproximacao; nao comprova acesso fisico ou autorizado ao imovel.',
      'Overpass conta objetos rodoviarios OSM no raio do ponto representativo, nao necessariamente conectados ao imovel.',
      'A provisao fiscal de 14% e hipotese de simulacao, nao aliquota legal presumida; deve ser substituida pelo calculo tributario efetivo conforme regime, CNAE, municipio, retencoes e contrato.',
      'Azimutes sao de quadrícula UTM no CRS indicado. Para documento oficial, validar metodologia, referencial, convergencia meridiana e requisitos normativos aplicaveis.',
      'Nao incluidos: emolumentos, certidoes extraordinarias, implantacao/substituicao de marcos, abertura de picadas, supressao vegetal, licencas, indenizacoes, litigios e retificacoes complexas.',
      'APIs e tiles publicos podem ter limites, indisponibilidade e politicas de uso. Open-Meteo disponibiliza acesso sem chave para uso nao comercial; uso comercial deve observar plano e termos vigentes. A ausencia de resultado nao significa inexistencia de estrada ou acesso.'
    ]
    wp.append(['PREMISSAS E LIMITACOES'])
    for n in notes: wp.append([n])
    for sh in wb.worksheets:
        sh.freeze_panes='A2'; sh.sheet_view.showGridLines=False
        for cell in sh[1]: cell.font=Font(bold=True,color=white); cell.fill=PatternFill('solid',fgColor=navy)
        for col in sh.columns:
            letter=get_column_letter(col[0].column)
            if sh.title=='Vertices e azimutes': width=19
            elif sh.title=='Premissas e limitacoes': width=115
            elif sh.title=='Composicao de custos': width=[22,62,16,28,22,22][col[0].column-1] if col[0].column<=6 else 16
            else: width=max(18,min(65,max(len(str(c.value or '')) for c in col)+2))
            sh.column_dimensions[letter].width=width
        for row in sh.iter_rows():
            for cell in row: cell.alignment=Alignment(vertical='top',wrap_text=sh.title in ('Premissas e limitacoes','Logistica e APIs','Composicao de custos'))
        sh.auto_filter.ref=sh.dimensions
    for sh in (wv,wc):
        for row in sh.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value,(int,float)): cell.number_format='#,##0.000'
    # Informações geodésicas IBGE e cruzamento local INCRA/SIGEF/SNCI.
    wbdg = wb.create_sheet('IBGE_BDG_RBMC_RN')
    wbdg.append(['Estações geodésicas próximas — IBGE/BDG'])
    wbdg.append(['Código','Tipo','Nome','Distância (km)','Município','UF'])
    for st in (bdg or {}).get('stations', []):
        # Campos de município/UF podem vir como dict aninhado da API/BDG.
        # Converter cada valor ANTES do append: a sanitização posterior da planilha
        # não consegue corrigir um valor que já fez o openpyxl lançar exceção.
        wbdg.append([
            excel_safe_value(st.get('code')),
            excel_safe_value(st.get('type')),
            excel_safe_value(st.get('name')),
            excel_safe_value(st.get('distance_km')),
            excel_safe_value(st.get('municipality') if not isinstance(st.get('municipality'), dict) else
                             (st['municipality'].get('nomeMunicipio') or st['municipality'].get('nome') or '—')),
            excel_safe_value(st.get('uf') if not isinstance(st.get('uf'), dict) else
                             (st['uf'].get('sigla') or st['uf'].get('nomeUF') or '—'))
        ])
    winc = wb.create_sheet('INCRA_SIGEF_SNCI')
    winc.append(['Interseções com camadas INCRA/SIGEF/SNCI carregadas no QGIS'])
    winc.append(['Camada','FID','Área de interseção (ha)','Atributos encontrados'])
    for hit in (incra_hits or []):
        attrs = hit.get('attributes') or {}
        attrs_text = '; '.join(
            '{}={}'.format(excel_safe_value(k), excel_safe_value(v))
            for k, v in attrs.items()
        )
        winc.append([
            excel_safe_value(hit.get('layer')),
            excel_safe_value(hit.get('fid')),
            excel_safe_value(hit.get('intersection_ha')),
            excel_safe_value(attrs_text)
        ])
    for sh in (wbdg, winc):
        sh.freeze_panes = 'A3'
        for col in sh.columns:
            width = min(48, max(12, max(len(str(c.value or '')) for c in col)+2))
            sh.column_dimensions[col[0].column_letter].width = width
    # Barreira final contra QVariantMap, dict, listas e tipos especiais do QGIS.
    # Células secundárias de intervalos mesclados são MergedCell e são somente leitura.
    # A conversão deve atuar apenas nas células reais (âncoras e células não mescladas).
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell, MergedCell):
                    continue
                safe_value = excel_safe_value(cell.value)
                if safe_value is not cell.value:
                    cell.value = safe_value
    # Salvar em arquivo temporário e substituir o destino apenas após gravação íntegra.
    temp_path = path + '.tmp.xlsx'
    try:
        wb.save(temp_path)
        if not os.path.isfile(temp_path) or os.path.getsize(temp_path) == 0:
            raise RuntimeError('A planilha temporária XLSX não foi gerada corretamente.')
        os.replace(temp_path, path)
    except Exception:
        try:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        except Exception:
            pass
        raise

def main(payload_path, output_path):
    with open(payload_path, 'rb') as f: args = pickle.load(f)
    args[1]['utm'] = _PortableCrs(args[1].get('utm', ''))
    _make_xlsx_impl(output_path, *args)
    if not os.path.isfile(output_path) or os.path.getsize(output_path) < 2000:
        raise RuntimeError('XLSX não foi produzido ou está incompleto.')
if __name__ == '__main__':
    try: main(sys.argv[1], sys.argv[2])
    except Exception: traceback.print_exc(); sys.exit(2)

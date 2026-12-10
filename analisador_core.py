# -*- coding: utf-8 -*-
"""GEOORÇAMENTO — plataforma QGIS para análise territorial e orçamento rural. Núcleo V10.3

Execucao no Console Python do QGIS:
    exec(open(r'C:/caminho/GEOORCAMENTO_2_0_0.py', encoding='utf-8').read())

O script analisa uma feicao poligonal selecionada ou localizada pelo FID quando nao ha selecao ativa, gerando XLSX, relatório e memorial PDF, além da Planta Topográfica A4 em PDF/PNG.
O mapa utiliza imagem Esri World Imagery quando disponível, sem mapa-base substituto, e enquadramento
automatico da feicao. O orcamento e parametrico e deriva dos itens da planilha-base.

IMPORTANTE: API publica nao garante disponibilidade. Confirmar custos, acessos,
condicoes de campo, documentos, confrontantes e tributacao antes de proposta.
"""
import os, sys, math, json, html, traceback, re, unicodedata, logging, time, hashlib
from datetime import datetime, timedelta, date
from pathlib import Path

# V10.3 — Relatório executivo, orçamento priorizado e diagnóstico de instalação.
# V10.0 — Matplotlib opcional para gráficos estatísticos; validações preservam compatibilidade QGIS.
# QGIS Python Console may expose sys.stderr=None while running scripts from editor.
# Keep third-party network retry logs from trying to write to that stream.
for _log_name in ('urllib3', 'urllib3.connectionpool', 'requests'):
    _net_logger = logging.getLogger(_log_name)
    _net_logger.propagate = False
    if not _net_logger.handlers:
        _net_logger.addHandler(logging.NullHandler())

from qgis.PyQt.QtCore import Qt, QVariant, QUrl, QSize, QPointF, QEventLoop
from qgis.PyQt.QtGui import QColor, QFont, QImage, QPainter, QPen, QBrush, QPolygonF
from qgis.PyQt.QtWidgets import (QApplication, QFileDialog, QMessageBox, QInputDialog,
    QLineEdit, QDialog, QFormLayout, QDoubleSpinBox, QSpinBox, QDialogButtonBox,
    QVBoxLayout, QLabel, QCheckBox, QProgressDialog, QComboBox)
from qgis.core import (
    Qgis, QgsMessageLog, QgsProject, QgsWkbTypes, QgsCoordinateReferenceSystem, QgsCoordinateTransform, QgsFeatureRequest,
    QgsGeometry, QgsPointXY, QgsDistanceArea, QgsPrintLayout, QgsLayoutItemMap,
    QgsLayoutItemLabel, QgsLayoutExporter, QgsLayoutSize, QgsLayoutPoint,
    QgsRectangle, QgsVectorLayer, QgsFeature, QgsField, QgsFields,
    QgsFillSymbol, QgsLineSymbol, QgsMarkerSymbol, QgsSingleSymbolRenderer,
    QgsPalLayerSettings, QgsTextFormat, QgsTextBufferSettings, QgsVectorLayerSimpleLabeling,
    QgsLayoutItemPage, QgsLayoutItemScaleBar, QgsLayoutItemShape, QgsLayoutItemMapGrid,
    QgsLayoutItemLegend, QgsRasterLayer, QgsRaster, QgsUnitTypes, QgsLayoutItemPicture,
    QgsLayoutItemPolygon, QgsLayoutItemPolyline, QgsLayoutMeasurement
)


# Versão lida do arquivo distribuído com o plugin. O diagnóstico registra também
# o caminho real do módulo, permitindo identificar cópias antigas ainda carregadas pelo QGIS.
try:
    PLUGIN_VERSION = (Path(__file__).resolve().parent / 'VERSION.txt').read_text(encoding='utf-8').strip()
except Exception:
    # Permite executar o arquivo avulso fora da pasta do complemento.
    PLUGIN_VERSION = '2.3.15'

# --------------------------- DIAGNOSTICO ROBUSTO V1.0.3 ------------------------
_DIAG_LOG_PATH = None

def _diag_log(message, level=Qgis.Info):
    """Registra etapas em arquivo e no painel QGIS; nunca interrompe a análise."""
    global _DIAG_LOG_PATH
    try:
        stamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        line = '[{}] {}'.format(stamp, str(message))
        if _DIAG_LOG_PATH:
            with open(_DIAG_LOG_PATH, 'a', encoding='utf-8') as stream:
                stream.write(line + '\\n')
        QgsMessageLog.logMessage(str(message), 'GEOORÇAMENTO', level)
    except Exception:
        pass

def _safe_process_events():
    """Processa eventos sem permitir reentrada por cliques/teclas durante operação crítica."""
    try:
        QApplication.processEvents(QEventLoop.ExcludeUserInputEvents)
    except Exception:
        try:
            QApplication.processEvents()
        except Exception:
            pass


# --------------------------- DEPENDENCIAS OPCIONAIS / DIAGNOSTICO -------------
# Matplotlib e opcional: quando ausente ou incompatível, o relatório usa os
# gráficos vetoriais QPainter já existentes. Não instalar pacotes automaticamente
# dentro do Python do QGIS, pois isso pode quebrar dependências binárias do QGIS.
def optional_dependency_status():
    status = {}
    checks = {
        'openpyxl': 'Planilha XLSX (necessária)',
        'matplotlib': 'Gráficos estatísticos aprimorados (opcional)',
        'pypdf': 'Junção e paginação de PDFs (opcional)',
        'PyPDF2': 'Alternativa para junção e paginação de PDFs (opcional)',
        'requests': 'Consultas HTTP (quando disponível)',
    }
    try:
        from importlib.util import find_spec
        for module, purpose in checks.items():
            try:
                status[module] = {'available': find_spec(module) is not None, 'purpose': purpose}
            except Exception:
                status[module] = {'available': False, 'purpose': purpose}
    except Exception:
        for module, purpose in checks.items():
            status[module] = {'available': None, 'purpose': purpose}
    return status


def qgis_api_diagnostics():
    """Verifica APIs essenciais do QGIS antes da análise e retorna avisos legíveis."""
    required = {
        'QgsLayoutMeasurement': QgsLayoutMeasurement,
        'QPointF': QPointF,
        'QgsLayoutExporter': QgsLayoutExporter,
        'QgsPrintLayout': QgsPrintLayout,
        'QgsLayoutItemMap': QgsLayoutItemMap,
    }
    missing = [name for name, obj in required.items() if obj is None]
    return missing


def _safe_float_list(values):
    """Filtra valores numéricos finitos sem interromper a geração do relatório."""
    out = []
    for value in values or []:
        try:
            number = float(value)
            if math.isfinite(number):
                out.append(number)
        except Exception:
            continue
    return out

# --------------------------- PARAMETROS DA PLANILHA-BASE --------------------
# Parametros operacionais revisados para prestacao com GNSS alugado e equipe de 3.
# Custos variaveis de campo deixam de ser rateados automaticamente por 31 servicos.
# Custos fixos administrativos historicos permanecem identificados como rateio mensal.
BASE_IMOVEIS = 31
ART_TABELA_A_2026 = {'limite': 15000.00, 'ate_limite': 108.39, 'acima_limite': 285.59}
ORCAMENTO_DATA_BASE = '2026'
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
# Camada prioritária: imagem orbital/satélite Esri World Imagery.
# OSM permanece como alternativa automática caso o serviço de imagens falhe.
SATELLITE_TILE_URL = 'type=xyz&url=https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}&zmin=0&zmax=19'
OSM_TILE_URL = 'type=xyz&url=https://tile.openstreetmap.org/{z}/{x}/{y}.png&zmin=0&zmax=19'
OSRM_URL = 'https://router.project-osrm.org'
ROUTING_ENDPOINTS = [
    ('https://router.project-osrm.org', 'OSRM Demo'),
    ('https://routing.openstreetmap.de/routed-car', 'FOSSGIS OSRM Car')
]
NOMINATIM_URL = 'https://nominatim.openstreetmap.org'
OVERPASS_URL = 'https://overpass-api.de/api/interpreter'
OVERPASS_ENDPOINTS = [
    'https://overpass-api.de/api/interpreter',
    'https://overpass.kumi.systems/api/interpreter',
    'https://overpass.nchc.org.tw/api/interpreter',
    'https://overpass.private.coffee/api/interpreter'
]
USER_AGENT = 'GEOORCAMENTO/2.3.15 (QGIS rural surveying plugin; contato: geoayoubi@gmail.com)'



# Coordenadas aproximadas das capitais estaduais e do Distrito Federal (WGS 84).
# A capital escolhida e a mais proxima em distancia geodesica ao ponto representativo
# do poligono; o percurso rodoviario e calculado separadamente pelo OSRM.
BRAZIL_CAPITALS = {
    'Rio Branco, Acre, Brasil': (-9.9754, -67.8249),
    'Maceio, Alagoas, Brasil': (-9.6498, -35.7089),
    'Macapa, Amapa, Brasil': (0.0349, -51.0694),
    'Manaus, Amazonas, Brasil': (-3.2190, -60.0217),
    'Salvador, Bahia, Brasil': (-12.9777, -38.5016),
    'Fortaleza, Ceara, Brasil': (-3.7319, -38.5267),
    'Brasilia, Distrito Federal, Brasil': (-15.7939, -47.8828),
    'Vitoria, Espirito Santo, Brasil': (-20.3155, -40.3128),
    'Goiania, Goias, Brasil': (-16.6869, -49.2648),
    'Sao Luis, Maranhao, Brasil': (-2.5307, -44.3068),
    'Cuiaba, Mato Grosso, Brasil': (-15.6014, -56.0979),
    'Campo Grande, Mato Grosso do Sul, Brasil': (-20.4697, -54.6201),
    'Belo Horizonte, Minas Gerais, Brasil': (-19.9167, -43.9345),
    'Belem, Para, Brasil': (-1.4558, -48.4902),
    'Joao Pessoa, Paraiba, Brasil': (-7.1195, -34.8450),
    'Curitiba, Parana, Brasil': (-25.4284, -49.2733),
    'Recife, Pernambuco, Brasil': (-8.0476, -34.8770),
    'Teresina, Piaui, Brasil': (-5.0919, -42.8034),
    'Rio de Janeiro, Rio de Janeiro, Brasil': (-22.9068, -43.2729),
    'Natal, Rio Grande do Norte, Brasil': (-5.7945, -35.2110),
    'Porto Alegre, Rio Grande do Sul, Brasil': (-30.0346, -51.2177),
    'Porto Velho, Rondonia, Brasil': (-8.7612, -63.9004),
    'Boa Vista, Roraima, Brasil': (2.8235, -60.6758),
    'Florianopolis, Santa Catarina, Brasil': (-27.5954, -48.5480),
    'Sao Paulo, Sao Paulo, Brasil': (-23.5505, -46.6333),
    'Aracaju, Sergipe, Brasil': (-10.9472, -37.0731),
    'Palmas, Tocantins, Brasil': (-10.1689, -48.3317),
}

def nearest_brazil_capital(lon, lat):
    """Retorna nome, coordenadas e distancia geodesica ate a capital mais proxima."""
    def haversine(lon1, lat1, lon2, lat2):
        r = 6371.0088
        p1, p2 = math.radians(lat1), math.radians(lat2)
        dp = math.radians(lat2-lat1)
        dl = math.radians(lon2-lon1)
        a = math.sin(dp/2)**2 + math.cos(p1)*math.cos(p2)*math.sin(dl/2)**2
        return 2*r*math.asin(math.sqrt(a))
    name, (clat, clon), dist = min(
        ((name, coords, haversine(lon, lat, coords[1], coords[0]))
         for name, coords in BRAZIL_CAPITALS.items()),
        key=lambda item: item[2]
    )
    return {'name': name, 'lon': clon, 'lat': clat,
            'distance_km': dist, 'method': 'Menor distancia geodesica entre o ponto representativo do imovel e as capitais brasileiras'}

def http_json(url, params=None, data=None, timeout=18):
    """Consulta JSON com cache local, timeout curto e uma unica tentativa."""
    import requests, hashlib, json as _json
    from requests.adapters import HTTPAdapter
    from urllib3.util.retry import Retry
    for logger_name in ('urllib3', 'urllib3.connectionpool', 'requests'):
        _logger = logging.getLogger(logger_name)
        _logger.propagate = False
        if not _logger.handlers:
            _logger.addHandler(logging.NullHandler())

    # Cache persistente: evita repetir consultas caras entre execucoes do QGIS.
    try:
        cache_dir = Path.home() / '.qgis_georef_cache' / 'json'
        cache_dir.mkdir(parents=True, exist_ok=True)
        cache_key = hashlib.sha256(_json.dumps(
            [url, params or {}, data or {}], sort_keys=True, default=str
        ).encode('utf-8')).hexdigest()
        cache_file = cache_dir / (cache_key + '.json')
        low_url = str(url).lower()
        ttl = 3600 if '/forecast' in low_url else (
            30*86400 if ('archive-api.open-meteo.com' in low_url or
                         '/elevation' in low_url or 'servicodados.ibge.gov.br' in low_url)
            else 7*86400)
        if cache_file.is_file() and time.time() - cache_file.stat().st_mtime < ttl:
            with cache_file.open('r', encoding='utf-8') as fh:
                return _json.load(fh)
    except Exception:
        cache_file = None

    session = requests.Session()
    # Sem repeticoes automáticas: cada API lenta não pode multiplicar o tempo total.
    retry = Retry(total=2, connect=2, read=1, status=2, backoff_factor=0.45,
                  status_forcelist=(429, 500, 502, 503, 504),
                  allowed_methods=frozenset(['GET']),
                  raise_on_status=False, respect_retry_after_header=True)
    session.mount('https://', HTTPAdapter(max_retries=retry))
    session.mount('http://', HTTPAdapter(max_retries=retry))
    headers = {'User-Agent': USER_AGENT, 'Accept': 'application/json'}
    try:
        bounded = max(4, min(int(timeout), 25))
        if data is None:
            response = session.get(url, params=params, headers=headers, timeout=(5, bounded))
        else:
            response = session.post(url, data=data, headers=headers, timeout=(5, bounded))
        response.raise_for_status()
        try:
            payload = response.json()
        except ValueError as exc:
            raise RuntimeError('O serviço respondeu, mas o conteúdo não é JSON válido: {}'.format(response.url)) from exc
        if payload is None:
            raise RuntimeError('O serviço retornou resposta JSON vazia: {}'.format(response.url))
        if cache_file is not None:
            try:
                tmp = str(cache_file) + '.tmp'
                with open(tmp, 'w', encoding='utf-8') as fh:
                    _json.dump(payload, fh, ensure_ascii=False)
                os.replace(tmp, str(cache_file))
            except Exception:
                pass
        return payload
    except requests.exceptions.Timeout as exc:
        raise RuntimeError('Tempo limite excedido ({} s) ao consultar {}'.format(bounded, url)) from exc
    except requests.exceptions.HTTPError as exc:
        status = getattr(exc.response, 'status_code', 'desconhecido')
        raise RuntimeError('Erro HTTP {} ao consultar {}'.format(status, url)) from exc
    except requests.exceptions.RequestException as exc:
        raise RuntimeError('Falha de conexão com {}: {}'.format(url, exc)) from exc
    finally:
        session.close()




# --------------------------- CONSULTAS FUNDIÁRIAS ---------------------------
# A integração remota autenticada Conecta gov.br foi retirada.
# O GEOORÇAMENTO não solicita nem armazena login, senha, chave ou token.

def _official_fundiary_html(data=None):
    return (
        '<p>A consulta remota às APIs SIGEF GEO/SNCR não integra esta versão. '
        'Nenhum login, senha, chave de acesso ou token é solicitado. '
        'A análise fundiária permanece restrita às camadas INCRA/SIGEF/SNCI '
        'já carregadas no projeto QGIS e às demais fontes públicas sem autenticação.</p>'
        '<p class="small">Para confirmação cadastral, utilize os canais oficiais do INCRA. '
        'A ausência de resultado nas camadas locais não comprova inexistência de cadastro, '
        'domínio ou certificação.</p>'
    )


def ibge_bdg_nearby(lat, lon, radius_km=50, max_radius_km=800):
    """Busca estações do IBGE/BDG com expansão progressiva do raio.

    Estratégia:
      1) começa no raio solicitado (padrão 50 km);
      2) se a resposta for válida, mas vazia, dobra o raio: 100, 200, 400 e 800 km;
      3) para cada raio tenta proximidade e, se necessário, o endpoint oficial de
         enquadramento (bbox) como rota alternativa;
      4) em falha transitória repete a chamada uma vez; erros são diferenciados
         de resposta válida sem estações.
    A distância final é recalculada localmente por Haversine quando possível.
    """
    import time as _time

    def _rows_from_payload(data):
        if isinstance(data, dict):
            return (data.get('estacoes') or data.get('content') or data.get('resultado')
                    or data.get('features') or data.get('data') or [])
        return data if isinstance(data, list) else []

    def _parse_rows(rows, radius):
        def first_value(obj, *keys):
            if not isinstance(obj, dict):
                return None
            for key in keys:
                val = obj.get(key)
                if val not in (None, ''):
                    return val
            return None

        out = []
        for original in rows:
            if not isinstance(original, dict):
                continue
            props = original.get('properties') if isinstance(original.get('properties'), dict) else {}
            row = dict(original); row.update(props)

            def flatten_dict(obj, depth=0):
                flat = {}
                if not isinstance(obj, dict) or depth > 4:
                    return flat
                for k, v in obj.items():
                    if isinstance(v, dict):
                        flat.update(flatten_dict(v, depth + 1))
                    elif v not in (None, ''):
                        flat.setdefault(k, v)
                return flat

            nested = flatten_dict(row); nested.update(row)
            geom = original.get('geometry') if isinstance(original.get('geometry'), dict) else {}
            coords = geom.get('coordinates') if isinstance(geom, dict) else None
            code = first_value(nested, 'codigo', 'codEstacao', 'codigoEstacao',
                               'identificador', 'sigla', 'codigo_estacao')
            typ = first_value(nested, 'tipoEstacao', 'tipo', 'tipo_estacao',
                              'descricaoTipo', 'tipoEstacaoDescricao')
            name = first_value(nested, 'nome', 'denominacao', 'descricao',
                               'nomeEstacao', 'nomeCompleto', 'nome_estacao')
            lat_st = first_value(nested, 'latitude', 'lat', 'latitudeDecimal',
                                 'latitude_grau', 'latDecimal')
            lon_st = first_value(nested, 'longitude', 'lon', 'long',
                                 'longitudeDecimal', 'lonDecimal')
            if (lat_st is None or lon_st is None) and isinstance(coords, (list, tuple)) and len(coords) >= 2:
                lon_st, lat_st = coords[0], coords[1]
            try:
                lat_st = float(str(lat_st).replace(',', '.'))
                lon_st = float(str(lon_st).replace(',', '.'))
            except (TypeError, ValueError):
                lat_st = lon_st = None
            dist = first_value(nested, 'distanciaKm', 'distancia_km',
                               'distancia', 'distanciaEmKm')
            try:
                dist = float(str(dist).replace(',', '.')) if dist is not None else None
            except (TypeError, ValueError):
                dist = None
            # Prefere a distância calculada com coordenadas, quando disponíveis.
            if lat_st is not None and lon_st is not None:
                dist = haversine_km(float(lon), float(lat), lon_st, lat_st)
            municipality_raw = first_value(nested, 'municipio', 'municipioNome', 'nomeMunicipio')
            uf_raw = first_value(nested, 'uf', 'siglaUf', 'estado')
            municipality_value = (
                municipality_raw.get('nomeMunicipio') or municipality_raw.get('nome')
                or municipality_raw.get('descricao')
                if isinstance(municipality_raw, dict) else municipality_raw)
            uf_value = (
                uf_raw.get('sigla') or uf_raw.get('uf') or uf_raw.get('nomeUF')
                if isinstance(uf_raw, dict) else uf_raw)
            if dist is None or dist > float(radius) + 1e-6:
                continue
            out.append({
                'code': str(code or name or '—'),
                'type': str(typ or 'Tipo não informado'),
                'name': str(name or code or '—'),
                'distance_km': dist, 'latitude': lat_st, 'longitude': lon_st,
                'municipality': str(municipality_value) if municipality_value not in (None, '') else '—',
                'uf': str(uf_value) if uf_value not in (None, '') else '—',
                'raw': original
            })
        unique = {}
        for item in out:
            key = item['code'] if item['code'] != '—' else (
                item['name'], item['latitude'], item['longitude'])
            if key not in unique or item['distance_km'] < unique[key]['distance_km']:
                unique[key] = item
        return sorted(unique.values(), key=lambda x: x['distance_km'])

    initial = max(1, int(radius_km))
    maximum = max(initial, int(max_radius_km))
    radii = []
    r = initial
    while r < maximum:
        radii.append(r); r *= 2
    if not radii or radii[-1] != maximum:
        radii.append(maximum)

    history = []
    errors = []
    for radius in radii:
        # 1) Endpoint de proximidade documentado pelo IBGE.
        proximity_url = (
            'https://servicodados.ibge.gov.br/api/v1/bdg/proximidade/{}/{}/{}/estacoes'
            .format(float(lat), float(lon), int(radius)))
        payload = None
        endpoint_used = None
        try:
            for attempt in range(2):
                try:
                    payload = http_json(proximity_url, timeout=18)
                    endpoint_used = 'proximidade'
                    break
                except Exception as exc:
                    errors.append('{} km tentativa {}: {}'.format(radius, attempt + 1, exc))
                    if attempt == 0:
                        _time.sleep(0.8)
            if payload is None:
                raise RuntimeError('endpoint de proximidade indisponível')
        except Exception as endpoint_exc:
            errors.append('{} km endpoint de proximidade indisponível: {}'.format(radius, endpoint_exc))
            payload = None

        if payload is None:
            history.append({'radius_km': radius, 'count': 0, 'status': 'erro'})
            # Se os dois endpoints falharam, não simula ausência de estações
            # nem multiplica consultas enquanto o serviço está fora do ar.
            continue

        stations = _parse_rows(_rows_from_payload(payload), radius)
        history.append({'radius_km': radius, 'count': len(stations),
                        'status': 'ok', 'endpoint': endpoint_used})
        if stations:
            return {
                'stations': stations, 'radius_km': radius, 'count': len(stations),
                'source': 'IBGE — API Banco de Dados Geodésicos (BDG)',
                'radii_attempted': history, 'endpoint_used': endpoint_used,
                'search_note': ('Busca progressiva: ' + ' → '.join(
                    '{} km'.format(x['radius_km']) for x in history) +
                    '. Primeiro raio com resultado: {} km.'.format(radius)),
                'errors': errors
            }

    if history and all(x['status'] == 'erro' for x in history):
        raise RuntimeError('API BDG indisponível no endpoint de proximidade. ' +
                           ' | '.join(errors[-4:]))
    return {
        'stations': [], 'radius_km': history[-1]['radius_km'] if history else initial,
        'count': 0, 'source': 'IBGE — API Banco de Dados Geodésicos (BDG)',
        'radii_attempted': history, 'endpoint_used': None,
        'search_note': ('Nenhuma estação retornada após busca progressiva até {} km.'
                        .format(history[-1]['radius_km'] if history else initial)),
        'errors': errors
    }


def incra_local_intersections(project, geom, source_crs):
    """Audita sobreposições com camadas INCRA/SIGEF/SNCI em área métrica.

    Além da área de interseção, calcula percentuais de cobertura, diferença
    simétrica e afastamento de Hausdorff. A comparação é reprojetada para
    EPSG:6933 (área equivalente), evitando calcular áreas em graus geográficos.
    A busca espacial continua limitada à extensão/bbox da feição selecionada.
    """
    keywords = ('sigef', 'snci', 'incra', 'acervo fundiario', 'acervo fundiário',
                'parcela certificada', 'imovel certificado', 'imóvel certificado')
    hits = []
    equal_area = QgsCoordinateReferenceSystem('EPSG:6933')
    for lyr in project.mapLayers().values():
        try:
            if not lyr.isValid() or not hasattr(lyr, 'getFeatures'):
                continue
            if QgsWkbTypes.geometryType(lyr.wkbType()) != QgsWkbTypes.PolygonGeometry:
                continue
            field_names = [f.name() for f in lyr.fields()]
            searchable = (lyr.name() + ' ' + ' '.join(field_names)).lower()
            if not any(k in searchable for k in keywords):
                continue
            selected_layer = QgsGeometry(geom)
            if lyr.crs() != source_crs:
                selected_layer.transform(QgsCoordinateTransform(source_crs, lyr.crs(), project))
            request = QgsFeatureRequest().setFilterRect(selected_layer.boundingBox())
            for ft in lyr.getFeatures(request):
                feature_geom = ft.geometry()
                if feature_geom is None or feature_geom.isEmpty():
                    continue
                # Reprojetar ambas as geometrias para uma projeção equivalente métrica.
                selected_metric = QgsGeometry(selected_layer)
                feature_metric = QgsGeometry(feature_geom)
                try:
                    if not selected_metric.isGeosValid(): selected_metric = selected_metric.makeValid()
                    if not feature_metric.isGeosValid(): feature_metric = feature_metric.makeValid()
                except Exception:
                    pass
                if lyr.crs() != equal_area:
                    transform = QgsCoordinateTransform(lyr.crs(), equal_area, project)
                    selected_metric.transform(transform)
                    feature_metric.transform(transform)
                if selected_metric.isEmpty() or feature_metric.isEmpty():
                    continue
                selected_area = max(0.0, selected_metric.area())
                feature_area = max(0.0, feature_metric.area())
                if selected_area <= 0 or feature_area <= 0:
                    continue
                intersects = selected_metric.intersects(feature_metric)
                intersection = selected_metric.intersection(feature_metric) if intersects else QgsGeometry()
                intersection_area = max(0.0, intersection.area()) if not intersection.isEmpty() else 0.0
                symmetric = selected_metric.symDifference(feature_metric)
                symmetric_area = max(0.0, symmetric.area()) if not symmetric.isEmpty() else 0.0
                try:
                    hausdorff_m = float(selected_metric.hausdorffDistance(feature_metric))
                    if not math.isfinite(hausdorff_m): hausdorff_m = None
                except Exception:
                    hausdorff_m = None
                attrs = {n: ft[n] for n in field_names
                         if any(k in n.lower() for k in ('parcela', 'codigo', 'cod_imovel',
                            'nome_area', 'detentor', 'situacao', 'status', 'matricula',
                            'municipio', 'area_hecta', 'area_ha', 'sigef', 'sncr'))}
                selected_pct = intersection_area / selected_area * 100.0
                feature_pct = intersection_area / feature_area * 100.0
                hits.append({
                    'layer': lyr.name(), 'fid': ft.id(),
                    'intersection_ha': intersection_area / 10000.0,
                    'selected_area_ha': selected_area / 10000.0,
                    'feature_area_ha': feature_area / 10000.0,
                    'selected_overlap_pct': selected_pct,
                    'feature_overlap_pct': feature_pct,
                    'symmetric_difference_ha': symmetric_area / 10000.0,
                    'selected_minus_feature_ha': max(0.0, selected_metric.difference(feature_metric).area()) / 10000.0,
                    'feature_minus_selected_ha': max(0.0, feature_metric.difference(selected_metric).area()) / 10000.0,
                    'area_crs': equal_area.authid(),
                    'hausdorff_m': hausdorff_m,
                    'intersects': bool(intersects),
                    'geometry_status': ('SOBREPOSIÇÃO' if intersection_area > 0.000001 else 'SEM INTERSEÇÃO POSITIVA'),
                    'attributes': attrs})
        except Exception as exc:
            try: _diag_log('AUDITORIA SIGEF | camada {} | {}'.format(lyr.name(), exc))
            except Exception: pass
            continue
    hits.sort(key=lambda x: (x['intersection_ha'], x['symmetric_difference_ha']), reverse=True)
    return hits[:100]

def geocode(query):
    d = http_json(NOMINATIM_URL + '/search', {'q': query, 'format': 'jsonv2', 'limit': 1}, timeout=25)
    if not d: raise RuntimeError('Origem não encontrada no Nominatim.')
    return float(d[0]['lon']), float(d[0]['lat']), d[0].get('display_name', query)


def reverse_geocode(lon, lat):
    d = http_json(NOMINATIM_URL + '/reverse', {'lon': lon, 'lat': lat, 'format': 'jsonv2', 'zoom': 10}, timeout=20)
    return d.get('display_name', 'Localidade não identificada')


def osrm_route(a, b):
    """Calcula rota rodoviária com fallback entre serviços públicos OSRM.

    Os serviços são de melhor esforço, sujeitos a limites e indisponibilidade.
    Não há garantia de que o destino roteável corresponda à entrada do imóvel.
    """
    coords = '{},{};{},{}'.format(a[0], a[1], b[0], b[1])
    errors = []
    for base_url, provider in ROUTING_ENDPOINTS:
        try:
            url = base_url.rstrip('/') + '/route/v1/driving/' + coords
            d = http_json(url, {
                'overview': 'false', 'steps': 'false',
                'alternatives': 'false', 'continue_straight': 'default'
            }, timeout=25)
            if d.get('code') != 'Ok' or not d.get('routes'):
                raise RuntimeError('resposta sem rota válida ({})'.format(d.get('code', 'sem código')))
            r = d['routes'][0]
            distance = float(r.get('distance') or 0)
            duration = float(r.get('duration') or 0)
            if distance <= 0 or duration <= 0:
                raise RuntimeError('distância ou duração retornada inválida')
            return {
                'dist_km': distance / 1000.0, 'dur_h': duration / 3600.0,
                'provider': provider + ' / OpenStreetMap',
                'status': 'Rota estimada pela rede viária roteável; acesso final não confirmado',
                'routing_endpoint': base_url, 'routing_fallback_used': bool(errors),
                'routing_errors': errors
            }
        except Exception as exc:
            errors.append('{}: {}'.format(provider, exc))
    raise RuntimeError('Todos os serviços de roteamento falharam: ' + ' | '.join(errors))


def _closest_point_on_segment(lon, lat, a_lon, a_lat, b_lon, b_lat):
    """Ponto aproximado mais próximo em segmento WGS84 usando plano local métrico."""
    lat0 = math.radians(lat)
    sx = 111320.0 * max(0.01, math.cos(lat0))
    sy = 110574.0
    ax, ay = (a_lon - lon) * sx, (a_lat - lat) * sy
    bx, by = (b_lon - lon) * sx, (b_lat - lat) * sy
    dx, dy = bx - ax, by - ay
    denom = dx * dx + dy * dy
    t = 0.0 if denom <= 1e-12 else max(0.0, min(1.0, -(ax * dx + ay * dy) / denom))
    return a_lon + t * (b_lon - a_lon), a_lat + t * (b_lat - a_lat)



def haversine_km(lon1, lat1, lon2, lat2):
    """Distancia geodesica aproximada entre coordenadas WGS84."""
    r = 6371.0088
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2-lat1)
    dl = math.radians(lon2-lon1)
    a = math.sin(dp/2.0)**2 + math.cos(p1)*math.cos(p2)*math.sin(dl/2.0)**2
    return 2.0*r*math.asin(math.sqrt(max(0.0, min(1.0, a))))



def overpass_json(query, timeout=40):
    """Consulta Overpass com espelhos alternativos; falha somente após tentar todos."""
    errors = []
    for endpoint in OVERPASS_ENDPOINTS:
        try:
            result = http_json(endpoint, data={'data': query}, timeout=timeout)
            if isinstance(result, dict) and isinstance(result.get('elements'), list):
                result['_endpoint'] = endpoint
                return result
            errors.append('{}: resposta sem lista elements'.format(endpoint))
        except Exception as exc:
            errors.append('{}: {}'.format(endpoint, exc))
    raise RuntimeError('Todos os espelhos Overpass falharam: ' + ' | '.join(errors[-3:]))

def nearest_mapped_access(lon, lat, radii=(5000, 20000, 50000)):
    """Encontra o trecho de via OSM mais próximo usando geometria real da via.

    A consulta é progressiva (5, 20 e 50 km). Calcula o ponto mais próximo em
    cada segmento retornado, em vez de usar o centro geométrico da estrada.
    O ponto é opcionalmente ajustado à rede roteável por OSRM Nearest.
    """
    last_error = None
    candidates = []
    used_radius = None
    road_counts = {}
    total_roads = 0
    for radius in radii:
        query = (
            '[out:json][timeout:25];'
            'way(around:{},{},{})[highway][highway!~"proposed|construction|abandoned|razed|disused|planned"];'
            'out geom;'
        ).format(int(radius), lat, lon)
        try:
            data = overpass_json(query, timeout=22)
            elements = data.get('elements', [])
            total_roads = len(elements)
            for element in elements:
                tags = element.get('tags') or {}
                highway = tags.get('highway', 'nao_classificada')
                road_counts[highway] = road_counts.get(highway, 0) + 1
                geometry = element.get('geometry') or []
                if len(geometry) < 2:
                    center = element.get('center') or {}
                    if center.get('lon') is not None and center.get('lat') is not None:
                        geometry = [center, center]
                    else:
                        continue
                best_segment = None
                for p1, p2 in zip(geometry[:-1], geometry[1:]):
                    try:
                        qlon, qlat = _closest_point_on_segment(
                            lon, lat, float(p1['lon']), float(p1['lat']),
                            float(p2['lon']), float(p2['lat']))
                        dist = haversine_km(lon, lat, qlon, qlat)
                        if best_segment is None or dist < best_segment[0]:
                            best_segment = (dist, qlon, qlat)
                    except (KeyError, TypeError, ValueError):
                        continue
                if best_segment is None:
                    continue
                dist, qlon, qlat = best_segment
                candidates.append({
                    'lon': qlon, 'lat': qlat, 'distance_km': dist,
                    'name': tags.get('name') or tags.get('ref') or 'Via sem nome no OpenStreetMap',
                    'highway': highway, 'surface': tags.get('surface', 'nao informada'),
                    'tracktype': tags.get('tracktype', 'nao informado'),
                    'access': tags.get('access', 'nao informado'),
                    'osm_id': element.get('id'), 'osm_type': element.get('type', 'way')
                })
            if candidates:
                used_radius = radius
                break
        except Exception as exc:
            last_error = str(exc)
    if not candidates:
        if last_error:
            raise RuntimeError('Consulta de vias indisponível nos raios progressivos: {}'.format(last_error))
        raise RuntimeError('Nenhuma via mapeada encontrada nos raios de 5, 20 ou 50 km.')
    best = min(candidates, key=lambda item: item['distance_km'])
    # Snap só é aceito se a distância de ajuste for coerente; preserva ponto OSM original.
    best['osm_lon'], best['osm_lat'] = best['lon'], best['lat']
    best['snap_distance_m'] = None
    best['snapped_to_routable_network'] = False
    snap_errors = []
    for base_url, provider in ROUTING_ENDPOINTS:
        try:
            nearest_url = base_url.rstrip('/') + '/nearest/v1/driving/{},{}'.format(best['lon'], best['lat'])
            nearest_data = http_json(nearest_url, {'number': 1}, timeout=18)
            if nearest_data.get('code') == 'Ok' and nearest_data.get('waypoints'):
                wp = nearest_data['waypoints'][0]
                snap_distance = float(wp.get('distance') or 0)
                best['snap_distance_m'] = snap_distance
                best['nearest_provider'] = provider
                if snap_distance <= 250:
                    best['lon'], best['lat'] = wp['location'][0], wp['location'][1]
                    best['snapped_to_routable_network'] = True
                else:
                    best['snap_warning'] = 'Ajuste à rede roteável excedeu 250 m; mantido ponto OSM original.'
                break
        except Exception as exc:
            snap_errors.append('{}: {}'.format(provider, exc))
    if snap_errors and not best.get('snapped_to_routable_network'):
        best['snap_warning'] = 'Não foi possível ajustar à rede roteável: ' + ' | '.join(snap_errors)
    best['search_radius_m'] = used_radius
    best['vias_total'] = total_roads
    best['vias_por_tipo'] = road_counts
    best['provider'] = 'OpenStreetMap Overpass + serviço OSRM Nearest'
    best['status'] = ('Trecho de via mais próximo calculado pela geometria OSM; ponto ajustado à rede roteável'
                      if best['snapped_to_routable_network'] else
                      'Trecho de via mais próximo calculado pela geometria OSM; ajuste à rede não confirmado')
    return best


def overpass_context(lon, lat, radius):
    q = '[out:json][timeout:25];(way(around:{},{},{})[highway];);out tags;'.format(int(radius), lat, lon)
    d = overpass_json(q, timeout=35)
    counts = {}
    for el in d.get('elements', []):
        k = el.get('tags', {}).get('highway', 'nao_classificada')
        counts[k] = counts.get(k, 0) + 1
    return {'vias_total': len(d.get('elements', [])), 'vias_por_tipo': counts,
            'raio_m': radius, 'provider': 'OpenStreetMap / Overpass API'}


def find_nearby_lodging(lon, lat, radius_m=50000, limit=5):
    """Localiza hospedagens OSM no entorno; não informa preço ou disponibilidade."""
    query = (
        '[out:json][timeout:35];('
        'node(around:{},{},{})[tourism~"hotel|guest_house|hostel|motel|apartment|chalet"];'
        'way(around:{},{},{})[tourism~"hotel|guest_house|hostel|motel|apartment|chalet"];'
        'relation(around:{},{},{})[tourism~"hotel|guest_house|hostel|motel|apartment|chalet"];'
        ');out center tags;'
    ).format(int(radius_m), lat, lon, int(radius_m), lat, lon, int(radius_m), lat, lon)
    data = overpass_json(query, timeout=40)
    found = {}
    for element in data.get('elements', []):
        tags = element.get('tags') or {}
        center = element.get('center') or element
        try:
            hlat, hlon = float(center['lat']), float(center['lon'])
        except (KeyError, TypeError, ValueError):
            continue
        distance = haversine_km(lon, lat, hlon, hlat)
        if distance * 1000 > radius_m:
            continue
        osm_type = element.get('type', 'element')
        osm_id = element.get('id')
        key = (tags.get('name', '').strip().casefold(), round(hlat, 5), round(hlon, 5))
        if not key[0]:
            key = (osm_type, osm_id)
        item = {
            'name': tags.get('name') or 'Hospedagem sem nome cadastrado',
            'tourism': tags.get('tourism', 'hospedagem'),
            'lat': hlat, 'lon': hlon, 'distance_km': distance,
            'phone': tags.get('phone') or tags.get('contact:phone') or '',
            'website': tags.get('website') or tags.get('contact:website') or '',
            'email': tags.get('email') or tags.get('contact:email') or '',
            'street': tags.get('addr:street') or '',
            'housenumber': tags.get('addr:housenumber') or '',
            'suburb': tags.get('addr:suburb') or '',
            'city': tags.get('addr:city') or '',
            'osm_type': osm_type, 'osm_id': osm_id,
            'source': 'OpenStreetMap / Overpass API'
        }
        old = found.get(key)
        if old is None or item['distance_km'] < old['distance_km']:
            found[key] = item
    results = sorted(found.values(), key=lambda x: x['distance_km'])[:max(1, int(limit))]
    return {'items': results, 'radius_m': int(radius_m), 'provider': 'OpenStreetMap / Overpass API',
            'queried_at': datetime.now().astimezone().isoformat(timespec='seconds'),
            'status': 'ok' if results else 'empty'}


def sample_terrain_open_meteo(m, geom_utm, max_grid=10):
    """
    Amostra elevacao Copernicus GLO-90 em grade regular dentro do poligono.
    Estima declividade entre amostras vizinhas; nao substitui MDE raster detalhado.
    Limite: ate 100 coordenadas por requisicao, conforme API.
    """
    # Classes QGIS ja importadas no escopo global; evita imports locais redundantes.
    bbox = geom_utm.boundingBox()
    nx = ny = max_grid
    dx = bbox.width() / nx if bbox.width() else 0
    dy = bbox.height() / ny if bbox.height() else 0
    points = []
    grid = {}
    for iy in range(ny):
        for ix in range(nx):
            x = bbox.xMinimum() + (ix + 0.5) * dx
            y = bbox.yMinimum() + (iy + 0.5) * dy
            pt = QgsPointXY(x, y)
            pg = QgsGeometry.fromPointXY(pt)
            if geom_utm.intersects(pg):
                grid[(ix, iy)] = len(points)
                points.append(pt)
    if not points:
        p = geom_utm.pointOnSurface().asPoint()
        points = [QgsPointXY(p)]
        grid = {}
    if len(points) > 100:
        points = points[:100]
    tr = QgsCoordinateTransform(m['utm'], QgsCoordinateReferenceSystem('EPSG:4326'),
                                QgsProject.instance())
    lats, lons = [], []
    for p in points:
        g = QgsGeometry.fromPointXY(p)
        g.transform(tr)
        q = g.asPoint()
        lons.append(q.x())
        lats.append(q.y())
    params = {
        'latitude': ','.join('{:.6f}'.format(v) for v in lats),
        'longitude': ','.join('{:.6f}'.format(v) for v in lons)
    }
    result = http_json('https://api.open-meteo.com/v1/elevation', params=params, timeout=18)
    elev = result.get('elevation', [])
    if len(elev) != len(points):
        raise RuntimeError('A API de elevacao retornou quantidade inesperada de amostras.')
    valid = [(i, float(z)) for i, z in enumerate(elev) if z is not None]
    if not valid:
        raise RuntimeError('A API nao retornou cotas validas.')
    zvals = [z for _, z in valid]
    slopes = []
    # Declividade aproximada entre amostras contiguas na grade, em direcoes E-W e N-S.
    valid_by_grid = {key: float(elev[idx]) for key, idx in grid.items()
                     if idx < len(elev) and elev[idx] is not None}
    for (ix, iy), z1 in valid_by_grid.items():
        for key2 in ((ix + 1, iy), (ix, iy + 1)):
            if key2 not in valid_by_grid:
                continue
            z2 = valid_by_grid[key2]
            dist = dx if key2[0] != ix else dy
            if dist > 0:
                pct = abs(z2 - z1) / dist * 100.0
                deg = math.degrees(math.atan(pct / 100.0))
                slopes.append({'declividade_pct': pct, 'declividade_graus': deg,
                               'desnivel_m': abs(z2-z1), 'distancia_m': dist})
    slope_values = [x['declividade_pct'] for x in slopes]
    def pct_class(v):
        if v < 3: return '0–3%'
        if v < 8: return '3–8%'
        if v < 20: return '8–20%'
        if v < 45: return '20–45%'
        return '>45%'
    classes = {}
    for v in slope_values:
        k = pct_class(v)
        classes[k] = classes.get(k, 0) + 1
    return {
        'provider': 'Open-Meteo Elevation API / Copernicus DEM GLO-90',
        'resolution_m': 90, 'sample_count': len(valid),
        'elev_min_m': min(zvals), 'elev_mean_m': sum(zvals)/len(zvals),
        'elev_max_m': max(zvals), 'relief_m': max(zvals)-min(zvals),
        'slope_count': len(slopes),
        'slope_mean_pct': sum(slope_values)/len(slope_values) if slope_values else None,
        'slope_max_pct': max(slope_values) if slope_values else None,
        'slope_mean_deg': (math.degrees(math.atan((sum(slope_values)/len(slope_values))/100))
                           if slope_values else None),
        'slope_classes': classes,
        'slope_class_pct': {k: (v / len(slopes) * 100.0 if slopes else 0.0) for k, v in classes.items()},
        'grid_spacing_x_m': dx, 'grid_spacing_y_m': dy,
        'elev_median_m': sorted(zvals)[len(zvals)//2],
        'elev_p10_m': sorted(zvals)[max(0, int((len(zvals)-1)*0.10))],
        'elev_p90_m': sorted(zvals)[min(len(zvals)-1, int((len(zvals)-1)*0.90))],
        'elev_std_m': (sum((z-sum(zvals)/len(zvals))**2 for z in zvals)/len(zvals))**0.5,
        'slope_median_pct': sorted(slope_values)[len(slope_values)//2] if slope_values else None,
        'slope_p90_pct': sorted(slope_values)[min(len(slope_values)-1, int((len(slope_values)-1)*0.90))] if slope_values else None,
        'max_sample': (lambda item: {'x': points[item[0]].x(), 'y': points[item[0]].y(), 'elevation_m': item[1]})(max(valid, key=lambda item:item[1])),
        'min_sample': (lambda item: {'x': points[item[0]].x(), 'y': points[item[0]].y(), 'elevation_m': item[1]})(min(valid, key=lambda item:item[1])),
        'samples': [{'x': points[i].x(), 'y': points[i].y(), 'elevation_m': float(elev[i])}
                    for i in range(min(len(points), len(elev))) if elev[i] is not None],
        'method_note': 'Estimativa por amostras em grade regular; espacamento pode ser superior a 90 m e pontos vizinhos representam gradiente medio entre celulas.'
    }



def get_weather_open_meteo(lat, lon):
    """Previsao de 7 dias, condicoes recentes e perfil climatico diario recente de 5 anos."""
    forecast = http_json('https://api.open-meteo.com/v1/forecast', params={
        'latitude': lat, 'longitude': lon,
        'daily': ('temperature_2m_max,temperature_2m_min,temperature_2m_mean,'
                  'apparent_temperature_max,dew_point_2m_mean,'
                  'relative_humidity_2m_mean,relative_humidity_2m_max,'
                                    'precipitation_sum,precipitation_probability_max,'
                  'wind_speed_10m_max,wind_gusts_10m_max,'
                  'et0_fao_evapotranspiration,shortwave_radiation_sum'),
        'hourly': 'relative_humidity_2m,soil_moisture_0_to_7cm,soil_moisture_7_to_28cm',
        'forecast_days': 7, 'timezone': 'auto'
    }, timeout=18)
    daily = forecast.get('daily', {})
    forecast_rows = []
    n = len(daily.get('time', []))
    def daily_value(key, i):
        vals = daily.get(key) or []
        return vals[i] if i < len(vals) else None
    hourly = forecast.get('hourly') or {}
    hourly_times = hourly.get('time') or []
    def hourly_day_mean(key, day):
        vals=[]
        for j, stamp in enumerate(hourly_times):
            if str(stamp).startswith(str(day)):
                arr=hourly.get(key) or []
                if j < len(arr) and arr[j] is not None:
                    vals.append(float(arr[j]))
        return sum(vals)/len(vals) if vals else None
    for i in range(n):
        forecast_rows.append({
            'date': daily['time'][i],
            'tmax_c': daily_value('temperature_2m_max', i),
            'apparent_tmax_c': daily_value('apparent_temperature_max', i),
            'dewpoint_mean_c': daily_value('dew_point_2m_mean', i),
            'soil_moisture_0_7': hourly_day_mean('soil_moisture_0_to_7cm', daily['time'][i]),
            'soil_moisture_7_28': hourly_day_mean('soil_moisture_7_to_28cm', daily['time'][i]),
            'tmin_c': daily_value('temperature_2m_min', i),
            'tmean_c': daily_value('temperature_2m_mean', i),
            'precip_mm': daily_value('precipitation_sum', i),
            'humidity_mean_pct': daily_value('relative_humidity_2m_mean', i),
            'humidity_max_pct': daily_value('relative_humidity_2m_max', i),
            'precip_prob_pct': daily_value('precipitation_probability_max', i),
            'wind_max_kmh': daily_value('wind_speed_10m_max', i),
            'gust_max_kmh': daily_value('wind_gusts_10m_max', i),
            'et0_mm': daily_value('et0_fao_evapotranspiration', i),
            'radiation_mj': daily_value('shortwave_radiation_sum', i)
        })

    end = date.today() - timedelta(days=5)
    recent_start = end - timedelta(days=29)
    daily_vars = ('precipitation_sum,temperature_2m_mean,temperature_2m_max,'
                  'temperature_2m_min,relative_humidity_2m_mean,wind_speed_10m_max')
    recent_error = None
    try:
        recent = http_json('https://archive-api.open-meteo.com/v1/archive', params={
            'latitude': lat, 'longitude': lon,
            'start_date': recent_start.isoformat(), 'end_date': end.isoformat(),
            'daily': daily_vars, 'timezone': 'auto'
        }, timeout=14)
    except Exception as exc:
        recent = {'daily': {}}
        recent_error = 'Histórico recente indisponível: {}'.format(exc)
    rd = recent.get('daily', {})
    def valid_values(obj, key):
        return [float(v) for v in (obj.get(key) or []) if v is not None]
    rain = valid_values(rd, 'precipitation_sum')
    rain_hours = valid_values(rd, 'precipitation_hours')
    temps = valid_values(rd, 'temperature_2m_mean')
    humidity = valid_values(rd, 'relative_humidity_2m_mean')
    tmax_recent = valid_values(rd, 'temperature_2m_max')
    tmin_recent = valid_values(rd, 'temperature_2m_min')
    wind_recent = valid_values(rd, 'wind_speed_10m_max')
    et0_recent = valid_values(rd, 'et0_fao_evapotranspiration')

    # Climatologia de cinco anos completos: médias/medianas mensais, não previsão.
    climate_end = date.today().replace(month=1, day=1) - timedelta(days=1)
    climate_start = date(climate_end.year - 4, 1, 1)
    climate_error = None
    try:
        climate = http_json('https://archive-api.open-meteo.com/v1/archive', params={
            'latitude': lat, 'longitude': lon,
            'start_date': climate_start.isoformat(), 'end_date': climate_end.isoformat(),
            'daily': daily_vars, 'timezone': 'auto'
        }, timeout=18)
    except Exception as exc:
        climate = {'daily': {}}
        climate_error = 'Climatologia histórica indisponível: {}'.format(exc)
    cd = climate.get('daily', {})
    climate_rows = []
    times = cd.get('time') or []
    for i, day in enumerate(times):
        try:
            month = int(str(day)[5:7])
        except Exception:
            continue
        climate_rows.append({
            'month': month, 'date': day,
            'rain': (cd.get('precipitation_sum') or [None]*len(times))[i],
            'tmean': (cd.get('temperature_2m_mean') or [None]*len(times))[i],
            'tmax': (cd.get('temperature_2m_max') or [None]*len(times))[i],
            'tmin': (cd.get('temperature_2m_min') or [None]*len(times))[i],
            'humidity': (cd.get('relative_humidity_2m_mean') or [None]*len(times))[i],
            'soil_moisture_0_7': (cd.get('soil_moisture_0_to_7cm_mean') or [None]*len(times))[i],
            'soil_moisture_7_28': (cd.get('soil_moisture_7_to_28cm_mean') or [None]*len(times))[i],
            'wind': (cd.get('wind_speed_10m_max') or [None]*len(times))[i],
            'et0': (cd.get('et0_fao_evapotranspiration') or [None]*len(times))[i]
        })
    monthly = []
    monthly_year_rain = {}
    for row in climate_rows:
        year = int(row['date'][:4])
        if row['rain'] is not None:
            monthly_year_rain.setdefault((year,row['month']),[]).append(float(row['rain']))
    monthly_totals = {}
    for (year,month), values in monthly_year_rain.items():
        monthly_totals.setdefault(month,[]).append(sum(values))
    for month in range(1, 13):
        subset = [r for r in climate_rows if r['month'] == month]
        def avg(key):
            vals = [float(r[key]) for r in subset if r[key] is not None]
            return sum(vals)/len(vals) if vals else None
        rain_values = monthly_totals.get(month,[])
        monthly.append({
            'month': month,
            'rain_mean_mm': sum(rain_values)/len(rain_values) if rain_values else None,
            'tmean_c': avg('tmean'), 'tmax_c': avg('tmax'), 'tmin_c': avg('tmin'),
            'humidity_pct': avg('humidity'), 'wind_max_kmh': avg('wind'),
            'soil_moisture_0_7': avg('soil_moisture_0_7'),
            'soil_moisture_7_28': avg('soil_moisture_7_28'),
            'et0_mm_day': avg('et0'),
            'days_sampled': len(subset), 'years_with_rain_data':len(rain_values)
        })
    annual_rain = {}
    for row in climate_rows:
        year = int(row['date'][:4])
        if row['rain'] is not None:
            annual_rain.setdefault(year, []).append(float(row['rain']))
    annual_totals = [{'year': y, 'precip_mm': sum(v)} for y, v in sorted(annual_rain.items())]
    monthly_rains = [x['rain_mean_mm'] for x in monthly if x['rain_mean_mm'] is not None]
    wettest = max((x for x in monthly if x['rain_mean_mm'] is not None),
                  key=lambda x:x['rain_mean_mm'], default=None)
    driest = min((x for x in monthly if x['rain_mean_mm'] is not None),
                 key=lambda x:x['rain_mean_mm'], default=None)
    valid_climate_days = [r for r in climate_rows if r['rain'] is not None]
    dry_days = sum(1 for r in valid_climate_days if float(r['rain']) < 1.0)
    return {
        'provider': 'Open-Meteo Forecast + Historical Weather (ERA5/ERA5-Land)',
        'forecast': forecast_rows, 'forecast_days': len(forecast_rows),
        'history_start': recent_start.isoformat(), 'history_end': end.isoformat(),
        'history_precip_total_mm': sum(rain) if rain else None,
        'history_precip_hours': sum(rain_hours) if rain_hours else None,
        'history_temp_mean_c': sum(temps)/len(temps) if temps else None,
        'history_temp_max_mean_c': sum(tmax_recent)/len(tmax_recent) if tmax_recent else None,
        'history_temp_min_mean_c': sum(tmin_recent)/len(tmin_recent) if tmin_recent else None,
        'history_humidity_mean_pct': sum(humidity)/len(humidity) if humidity else None,
        'history_wind_max_mean_kmh': sum(wind_recent)/len(wind_recent) if wind_recent else None,
        'history_et0_total_mm': sum(et0_recent) if et0_recent else None,
        'climate_start': climate_start.isoformat(), 'climate_end': climate_end.isoformat(),
        'monthly_climatology': monthly, 'annual_precipitation': annual_totals,
        'wettest_month': wettest, 'driest_month': driest,
        'dry_day_fraction_pct': (dry_days/len(valid_climate_days)*100.0 if valid_climate_days else None),
        'climate_sample_days': len(climate_rows),
        'note': ('Previsao pontual para 7 dias; historico recente e climatologia de 5 anos por reanalise em grade. '
                 'Nao representa medicao de estacao instalada no imovel nem substitui serie INMET local.' +
                 ((' ' + recent_error) if recent_error else '') +
                 ((' ' + climate_error) if climate_error else '')),
        'history_available': bool(rain or temps or humidity),
        'climatology_available': bool(climate_rows)
    }



def query_soil_ibge(lat, lon, geom_utm=None, source_crs=None, max_samples=5):
    """Consulta unidades pedologicas em pontos internos e resume classes dominantes."""
    url = 'https://geoportal.sgb.gov.br/server/rest/services/pronasolos/IBGE_solos_250k/MapServer/0/query'
    sample_coords = [(float(lon), float(lat))]
    if geom_utm is not None and source_crs is not None:
        try:
            geom = QgsGeometry(geom_utm)
            candidates = []
            p = geom.pointOnSurface()
            if not p.isEmpty():
                candidates.append(p.asPoint())
            bbox = geom.boundingBox()
            nx = 3; ny = 3
            for ix in range(nx):
                for iy in range(ny):
                    x = bbox.xMinimum() + (ix+0.5)*bbox.width()/nx
                    y = bbox.yMinimum() + (iy+0.5)*bbox.height()/ny
                    pg = QgsGeometry.fromPointXY(QgsPointXY(x,y))
                    if geom.contains(pg):
                        candidates.append(QgsPointXY(x,y))
            tr = QgsCoordinateTransform(source_crs, QgsCoordinateReferenceSystem('EPSG:4326'),
                                        QgsProject.instance())
            seen = set()
            for pt in candidates:
                q = QgsPointXY(pt)
                tr.transform(q)
                key = (round(q.x(),5),round(q.y(),5))
                if key not in seen:
                    seen.add(key); sample_coords.append(key)
                if len(sample_coords) >= max_samples:
                    break
        except Exception:
            pass
    records = []
    errors = []
    # As consultas sao independentes: paralelismo reduz a espera de 5 pontos
    # sem executar operacoes QgsGeometry fora da thread principal.
    from concurrent.futures import ThreadPoolExecutor, as_completed
    def _soil_request(coord):
        xlon, xlat = coord
        return http_json(url, params={
            'geometry': '{},{}'.format(xlon, xlat),
            'geometryType': 'esriGeometryPoint',
            'inSR': 4326, 'spatialRel': 'esriSpatialRelIntersects',
            'outFields': '*', 'returnGeometry': 'false', 'f': 'json'
        }, timeout=12)
    with ThreadPoolExecutor(max_workers=min(5, max(1, len(sample_coords[:max_samples])))) as pool:
        futures = [pool.submit(_soil_request, coord) for coord in sample_coords[:max_samples]]
        for future in as_completed(futures):
            try:
                features = future.result().get('features') or []
                if features:
                    records.append(features[0].get('attributes') or {})
            except Exception as exc:
                errors.append(str(exc))
    if not records:
        raise RuntimeError(errors[0] if errors else 'Nenhuma unidade pedologica retornada.')
    def pick(attrs, *names):
        lower = {str(k).lower():v for k,v in attrs.items()}
        for name in names:
            val = lower.get(name.lower())
            if val not in (None,''):
                return val
        return None
    def signature(attrs):
        return str(pick(attrs,'legenda','legenda_su','nome_unidad','cod_simbol','simbolo') or
                   pick(attrs,'ordem') or 'Unidade sem legenda')
    counts = {}
    for attrs in records:
        key = signature(attrs)
        counts[key] = counts.get(key,0)+1
    dominant_key = max(counts, key=counts.get)
    dominant = next(a for a in records if signature(a)==dominant_key)
    classes = []
    for key,count in sorted(counts.items(),key=lambda x:(-x[1],x[0])):
        attrs = next(a for a in records if signature(a)==key)
        classes.append({'mapping_unit':key,'sample_count':count,
                        'sample_fraction_pct':count/len(records)*100.0,
                        'order':pick(attrs,'ordem'),
                        'suborder':pick(attrs,'subordem'),
                        'great_group':pick(attrs,'grande_gru','gde_grupo','grande_grupo'),
                        'texture':pick(attrs,'textura')})
    return {
        'provider': 'IBGE / PronaSolos — Mapa de Solos do Brasil 1:250.000',
        'scale': '1:250.000', 'sample_count':len(records),
        'class_count':len(classes), 'classes':classes,
        'attributes':dominant,
        'class_symbol':pick(dominant,'simbolo','cod_simbol','sigla','legenda'),
        'legend':pick(dominant,'legenda','legenda_su','nome_unidad','nome'),
        'order':pick(dominant,'ordem'), 'suborder':pick(dominant,'subordem'),
        'great_group':pick(dominant,'grande_gru','gde_grupo','grande_grupo'),
        'subgroup':pick(dominant,'subgrupos','subgrupo'),
        'texture':pick(dominant,'textura'), 'drainage':pick(dominant,'drenagem'),
        'relief':pick(dominant,'relevo','relevo_reg'),
        'erosion':pick(dominant,'erosao','fse_erosao'),
        'stoniness':pick(dominant,'pedregosid','fse_pedreg'),
        'rockiness':pick(dominant,'fse_rochos','rochosidade'),
        'aluminium_saturation':pick(dominant,'sat_alum','saturacao'),
        'method_note':('Consulta por amostras pontuais internas no mapa pedologico 1:250.000. A participacao e a frequencia '
          'dos pontos amostrados, nao percentual de area. Unidades cartograficas podem conter associacoes e inclusoes; '
          'nao equivale a analise laboratorial nem levantamento pedologico de detalhe.')
    }


def fetch_vtn_official(year=2026):
    """Baixa e extrai a tabela oficial VTN da Receita Federal; depende de leitor PDF opcional."""
    url = ('https://www.gov.br/receitafederal/pt-br/centrais-de-conteudo/publicacoes/'
           'documentos-tecnicos/vtn/tabela-vtn-2026-para-publicacao-6.pdf/@@download/file')
    import tempfile, time
    import requests
    from requests.adapters import HTTPAdapter
    from urllib3.util.retry import Retry
    cache_dir = Path.home() / '.qgis_georef_cache'
    cache_dir.mkdir(parents=True, exist_ok=True)
    cached_pdf = cache_dir / 'receita_vtn_{}.pdf'.format(year)
    cache_valid = cached_pdf.is_file() and (time.time()-cached_pdf.stat().st_mtime) < 30*86400
    if not cache_valid:
        session = requests.Session()
        try:
            try:
                retry = Retry(total=1, connect=1, read=0, status=1, backoff_factor=0.2,
                              status_forcelist=(429,500,502,503,504), allowed_methods=frozenset(('GET',)))
            except TypeError:
                retry = Retry(total=1, connect=1, read=0, status=1, backoff_factor=0.2,
                              status_forcelist=(429,500,502,503,504), method_whitelist=frozenset(('GET',)))
            session.mount('https://', HTTPAdapter(max_retries=retry))
            response = session.get(url, headers={'User-Agent':USER_AGENT}, timeout=(4,20))
            response.raise_for_status()
            if not response.content.startswith(b'%PDF'):
                raise RuntimeError('A Receita Federal nao retornou o PDF VTN esperado.')
            if len(response.content) > 25*1024*1024:
                raise RuntimeError('O arquivo VTN excedeu o limite de seguranca de 25 MB.')
            tmp_cache = str(cached_pdf)+'.tmp'
            with open(tmp_cache,'wb') as cache_file:
                cache_file.write(response.content)
            os.replace(tmp_cache,str(cached_pdf))
        except Exception:
            if not cached_pdf.is_file():
                raise
        finally:
            session.close()
    temp = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf')
    try:
        with open(cached_pdf,'rb') as cached_file:
            temp.write(cached_file.read())
        temp.close()
        extracted = ''
        try:
            import fitz
            doc = fitz.open(temp.name)
            extracted = '\n'.join(page.get_text('text') for page in doc)
            doc.close()
        except Exception:
            try:
                from pypdf import PdfReader
                reader = PdfReader(temp.name)
                extracted = '\n'.join(page.extract_text() or '' for page in reader.pages)
            except Exception:
                try:
                    from PyPDF2 import PdfReader
                    reader = PdfReader(temp.name)
                    extracted = '\n'.join(page.extract_text() or '' for page in reader.pages)
                except Exception as exc:
                    raise RuntimeError('PDF oficial baixado, mas falta biblioteca de leitura PDF (fitz/pypdf/PyPDF2): {}'.format(exc))
        if not extracted.strip():
            raise RuntimeError('O PDF oficial foi baixado, mas nao foi possivel extrair texto.')
    finally:
        try: os.remove(temp.name)
        except Exception: pass
    rows = []
    number = r'(?:\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}|s/informa[cç][aã]o)'
    # Alguns extratores PDF concatenam o fim de uma linha ao inicio da proxima (ex.: '... 1GO').
    extracted = re.sub(r'(?<=[0-9])(?=[A-Z]{2}\s+[A-Z])', '\\n', extracted.upper())
    row_pattern = re.compile(r'^([A-Z]{2})\s+(.+?)\s+(' + number +
                             r'(?:\s+' + number + r'){5})\s+\d+\s*$', re.I)
    for raw in extracted.splitlines():
        line = ' '.join(raw.replace('\\xa0', ' ').split()).upper()
        match = row_pattern.match(line)
        if not match:
            continue
        uf, municipality, values_text = match.groups()
        vals = re.findall(number, values_text, flags=re.I)
        if len(vals) != 6:
            continue
        values = []
        for value in vals[:6]:
            if 'INFORMA' in value:
                values.append(None)
            else:
                try: values.append(float(value.replace('.', '').replace(',', '.')))
                except Exception: values.append(None)
        if len(values) == 6:
            rows.append({'uf': uf, 'municipality': municipality.strip(),
                         'values': values, 'source': 'Receita Federal — VTN {}'.format(year)})
    if not rows:
        raise RuntimeError('Nao foi possivel interpretar as linhas da tabela VTN no PDF oficial.')
    return {'year': year, 'url': url, 'rows': rows,
            'categories': ['Lavoura aptidao boa','Lavoura aptidao regular',
                           'Lavoura aptidao restrita','Pastagem plantada',
                           'Silvicultura ou pastagem natural','Preservacao da fauna e flora'],
            'provider': 'Receita Federal — Valores de Terra Nua {}'.format(year)}


def normalize_name(value):
    value = unicodedata.normalize('NFKD', str(value or ''))
    value = ''.join(ch for ch in value if not unicodedata.combining(ch))
    return re.sub(r'[^A-Z0-9]+', ' ', value.upper()).strip()


def vtn_nearby_context(lat, lon, location_text, radius_m=150000):
    """Usa o município do geocodificador; evita segunda consulta Overpass de grande raio."""
    municipality = None
    state = None
    try:
        rev = http_json(NOMINATIM_URL + '/reverse',
                        {'lon':lon,'lat':lat,'format':'jsonv2','zoom':10,'addressdetails':1},
                        timeout=12)
        addr = rev.get('address') or {}
        municipality = (addr.get('municipality') or addr.get('city') or
                        addr.get('town') or addr.get('county'))
        state = addr.get('state')
    except Exception:
        pass
    nearby = []
    if municipality:
        nearby.append({'municipality': municipality, 'distance_km': 0.0,
                       'admin_level': 'municipio do ponto'})
    return {'municipality': municipality, 'state': state,
            'nearby_municipalities': nearby, 'radius_km': 0,
            'location_text': location_text,
            'method_note': ('Municipio obtido por geocodificacao reversa. Para evitar uma segunda consulta '
                            'Overpass demorada, nao foram inferidos municipios vizinhos; validar na Malha Municipal IBGE.')}



def fmt_num(v, n=2):
    return ('{:,.%df}' % n).format(v).replace(',', 'X').replace('.', ',').replace('X', '.')


def money(v): return 'R$ ' + fmt_num(v, 2)


def dms(deg):
    d = int(deg); mf = (deg-d)*60; m = int(mf); s = (mf-m)*60
    return '{:03d}°{:02d}\'{:05.2f}"'.format(d, m, s)



def bearing_from_azimuth(az):
    """Converte azimute de quadrícula (0-360°) em rumo quadrantal."""
    a = float(az) % 360.0
    if abs(a) < 1e-10 or abs(a-360.0) < 1e-10:
        return 'N'
    if abs(a-90.0) < 1e-10:
        return 'E'
    if abs(a-180.0) < 1e-10:
        return 'S'
    if abs(a-270.0) < 1e-10:
        return 'W'
    if 0 < a < 90:
        angle, q = a, 'NE'
    elif 90 < a < 180:
        angle, q = 180-a, 'SE'
    elif 180 < a < 270:
        angle, q = a-180, 'SW'
    else:
        angle, q = 360-a, 'NW'
    d = int(angle)
    minute_float = (angle-d)*60
    minute = int(minute_float)
    second = (minute_float-minute)*60
    return "{}°{:02d}'{:05.2f}\" {}".format(d, minute, second, q)


def azimuth(p1, p2):
    dx, dy = p2.x()-p1.x(), p2.y()-p1.y()
    return (math.degrees(math.atan2(dx, dy)) + 360) % 360


def get_selected_feature(layer):
    """Obtém a feição selecionada; sem seleção, solicita o FID ao usuário.

    A solicitação por FID evita carregar milhares de registros em uma caixa
    de combinação quando a camada contém uma base cadastral extensa.
    """
    if layer is None or not layer.isValid():
        raise RuntimeError('A camada ativa não existe ou não é válida.')

    fs = layer.selectedFeatures()

    if len(fs) == 1:
        return fs[0]

    if len(fs) > 1:
        choices = [
            'FID {} | {}'.format(
                f.id(),
                ' | '.join(str(x) for x in f.attributes()[:3] if x not in (None, ''))
            )
            for f in fs
        ]
        choice, ok = QInputDialog.getItem(
            None, 'Selecionar imóvel',
            'Há {} polígonos selecionados. Escolha a feição para analisar:'.format(len(fs)),
            choices, 0, False
        )
        if not ok:
            return None
        return fs[choices.index(choice)]

    # Nenhuma seleção ativa: orientar e permitir informar o identificador.
    QMessageBox.information(
        None,
        'Nenhuma feição selecionada',
        'A camada ativa é válida, mas não possui polígonos selecionados.\\n\\n'
        'Você pode cancelar e selecionar o imóvel no mapa ou na tabela de atributos. '
        'Se souber o identificador da feição (FID), informe-o na próxima janela.'
    )
    fid_text, ok = QInputDialog.getText(
        None,
        'Localizar imóvel pelo FID',
        'Informe o FID da feição que deseja analisar:'
    )
    if not ok or not str(fid_text).strip():
        return None

    try:
        fid = int(str(fid_text).strip())
    except (TypeError, ValueError):
        QMessageBox.warning(None, 'FID inválido', 'Informe um identificador inteiro válido.')
        return None

    feature = layer.getFeature(fid)
    if not feature or not feature.isValid():
        QMessageBox.warning(
            None, 'Feição não encontrada',
            'Não foi encontrada uma feição com FID {} na camada "{}".'.format(fid, layer.name())
        )
        return None

    if not feature.hasGeometry() or feature.geometry().isEmpty():
        QMessageBox.warning(
            None, 'Geometria ausente',
            'A feição FID {} não possui geometria válida.'.format(fid)
        )
        return None

    return feature


def get_name(layer, feat):
    for fld in ['nome_area','nome','fazenda','imovel','propriedade','denominacao','nome_imovel']:
        if fld in layer.fields().names() and feat[fld] not in (None, ''):
            return str(feat[fld])
    return 'Imovel_FID_{}'.format(feat.id())


def polygon_rings(geom):
    polys = geom.asMultiPolygon() if geom.isMultipart() else [geom.asPolygon()]
    rings = []
    for ip, poly in enumerate(polys, 1):
        for ir, ring in enumerate(poly):
            pts = [QgsPointXY(p) for p in ring]
            if len(pts) > 1 and pts[0] == pts[-1]: pts = pts[:-1]
            if pts: rings.append((ip, 'Externo' if ir == 0 else 'Interno', pts))
    return rings


def audit_polygon_geometry(geom, rings, duplicate_tol_m=0.001, short_segment_tol_m=0.05,
                           collinear_angle_tol_deg=0.02, collinear_offset_tol_m=0.10):
    """Auditoria geométrica não destrutiva: nunca remove nem altera vértices."""
    duplicates = []
    short_segments = []
    collinear_vertices = []
    long_segments = []
    sharp_angles = []
    ring_count = 0
    for part, ring_type, pts in rings or []:
        ring_count += 1
        n = len(pts)
        if n < 3:
            continue
        buckets = {}
        for i, point in enumerate(pts):
            px, py = float(point.x()), float(point.y())
            key = (math.floor(px / duplicate_tol_m), math.floor(py / duplicate_tol_m))
            match = None
            for dx in (-1, 0, 1):
                for dy in (-1, 0, 1):
                    for prior in buckets.get((key[0] + dx, key[1] + dy), []):
                        other = pts[prior]
                        if math.hypot(px-float(other.x()), py-float(other.y())) <= duplicate_tol_m:
                            match = prior
                            break
                    if match is not None:
                        break
                if match is not None:
                    break
            if match is not None:
                duplicates.append({'parte': part, 'anel': ring_type,
                                   'vertices': (match + 1, i + 1)})
            buckets.setdefault(key, []).append(i)
            nxt = pts[(i + 1) % n]
            seg_len = math.hypot(float(nxt.x()-point.x()), float(nxt.y()-point.y()))
            if seg_len < short_segment_tol_m:
                short_segments.append({'parte': part, 'anel': ring_type,
                                       'segmento': (i + 1, (i + 1) % n + 1),
                                       'dist_m': seg_len})
            if seg_len > 1000.0:
                long_segments.append({'parte': part, 'anel': ring_type,
                                      'segmento': (i + 1, (i + 1) % n + 1),
                                      'dist_m': seg_len})
        for i in range(n):
            a, b, c = pts[(i-1) % n], pts[i], pts[(i+1) % n]
            ux, uy = float(b.x()-a.x()), float(b.y()-a.y())
            vx, vy = float(c.x()-b.x()), float(c.y()-b.y())
            lu, lv = math.hypot(ux,uy), math.hypot(vx,vy)
            if lu <= duplicate_tol_m or lv <= duplicate_tol_m:
                continue
            dot = ux*vx + uy*vy
            cross = ux*vy - uy*vx
            angle = math.degrees(math.atan2(abs(cross), dot))
            if angle < 5.0:
                sharp_angles.append({'parte': part, 'anel': ring_type, 'vertice': i + 1,
                                     'deflexao_graus': angle, 'tipo': 'deflexao muito pequena'})
            chord = math.hypot(float(c.x()-a.x()), float(c.y()-a.y()))
            offset = abs(cross) / chord if chord > duplicate_tol_m else float('inf')
            # Vetor de entrada e saída quase paralelos e no mesmo sentido:
            # o vértice intermediário pode ser redundante, mas nunca é removido.
            if dot > 0 and angle <= collinear_angle_tol_deg and offset <= collinear_offset_tol_m:
                collinear_vertices.append({'parte': part, 'anel': ring_type,
                    'vertice': i + 1, 'deflexao_graus': angle, 'afastamento_m': offset})
    try:
        valid = bool(geom.isGeosValid())
    except Exception:
        valid = None
    reason = ''
    if valid is False:
        try:
            reason = str(geom.lastError() or 'Geometria não validada pelo GEOS.')
        except Exception:
            reason = 'Geometria não validada pelo GEOS.'
    return {
        'valid': valid, 'validity_reason': reason, 'rings_checked': ring_count,
        'duplicate_vertices': duplicates, 'short_segments': short_segments,
        'long_segments': long_segments, 'sharp_angles': sharp_angles,
        'collinear_vertices': collinear_vertices,
        'tolerances': {'duplicate_m': duplicate_tol_m, 'short_segment_m': short_segment_tol_m,
                       'collinear_angle_deg': collinear_angle_tol_deg,
                       'collinear_offset_m': collinear_offset_tol_m}
    }



def analyze_project_pedology_overlay(project, geom_utm, utm_crs):
    """Calcula interseções por área com camadas pedológicas vetoriais já carregadas no projeto.

    Não baixa nem presume bases: só processa camadas poligonais identificáveis como solo/pedologia.
    As áreas são calculadas em EPSG:6933 e os resultados são explicitamente locais ao projeto QGIS.
    """
    keywords = ('solo', 'solos', 'pedolog', 'pronasolos', 'soil')
    candidates = []
    for layer in project.mapLayers().values():
        try:
            if not layer.isValid() or QgsWkbTypes.geometryType(layer.wkbType()) != QgsWkbTypes.PolygonGeometry:
                continue
            descriptor = (layer.name() + ' ' + ' '.join(layer.fields().names())).lower()
            if not any(k in descriptor for k in keywords):
                continue
            fields = layer.fields().names()
            class_field = next((f for f in fields if any(k in f.lower() for k in
                ('legenda','classe','solo','unidade','sigla','descricao','descrição','symbol'))), None)
            source_geom = QgsGeometry(geom_utm)
            source_geom.transform(QgsCoordinateTransform(utm_crs, layer.crs(), project))
            request = QgsFeatureRequest().setFilterRect(source_geom.boundingBox())
            area_crs = QgsCoordinateReferenceSystem('EPSG:6933')
            to_area = QgsCoordinateTransform(layer.crs(), area_crs, project)
            totals = {}
            for feat in layer.getFeatures(request):
                g = feat.geometry()
                if g is None or g.isEmpty() or not g.intersects(source_geom):
                    continue
                inter = g.intersection(source_geom)
                if inter is None or inter.isEmpty():
                    continue
                inter.transform(to_area)
                area_ha = inter.area() / 10000.0
                if area_ha <= 0:
                    continue
                label = str(feat[class_field]) if class_field and feat[class_field] not in (None, '') else 'Classe não identificada'
                totals[label] = totals.get(label, 0.0) + area_ha
            if totals:
                total = sum(totals.values())
                candidates.append({'layer': layer.name(), 'class_field': class_field,
                    'area_ha': total, 'classes': [
                        {'classe': k, 'area_ha': v, 'percentual': (v/total*100.0 if total else 0.0)}
                        for k,v in sorted(totals.items(), key=lambda kv: kv[1], reverse=True)]})
        except Exception as exc:
            _diag_log('PEDOLOGIA LOCAL | camada {} ignorada: {}'.format(layer.name(), exc), Qgis.Warning)
    return candidates


def sample_project_dem(project, geom_utm, utm_crs, max_axis=60):
    """Amostra MDE raster já carregado no QGIS dentro do imóvel (máximo 3.600 pontos)."""
    candidates = []
    for layer in project.mapLayers().values():
        try:
            if not isinstance(layer, QgsRasterLayer) or not layer.isValid():
                continue
            name = (layer.name() + ' ' + layer.source()).lower()
            if not any(k in name for k in ('mde','dem','elev','altim','srtm','copernicus','terrain')):
                continue
            to_raster = QgsCoordinateTransform(utm_crs, layer.crs(), project)
            bbox = geom_utm.boundingBox()
            nx = max(2, min(max_axis, int(max_axis * bbox.width() / max(bbox.width(), bbox.height(), 1.0))))
            ny = max(2, min(max_axis, int(max_axis * bbox.height() / max(bbox.width(), bbox.height(), 1.0))))
            vals=[]
            for iy in range(ny):
                y = bbox.yMinimum() + (iy + 0.5) * bbox.height() / ny
                for ix in range(nx):
                    x = bbox.xMinimum() + (ix + 0.5) * bbox.width() / nx
                    p = QgsPointXY(x,y)
                    if not geom_utm.contains(QgsGeometry.fromPointXY(p)):
                        continue
                    rp = to_raster.transform(p)
                    result = layer.dataProvider().identify(rp, QgsRaster.IdentifyFormatValue)
                    if not result.isValid():
                        continue
                    for value in result.results().values():
                        try:
                            value=float(value)
                            if math.isfinite(value) and value > -9999:
                                vals.append(value)
                                break
                        except Exception:
                            continue
            if vals:
                ordered=sorted(vals)
                def pct(q):
                    pos=(len(ordered)-1)*q; lo=int(math.floor(pos)); hi=int(math.ceil(pos))
                    return ordered[lo] if lo==hi else ordered[lo]*(hi-pos)+ordered[hi]*(pos-lo)
                mean=sum(vals)/len(vals)
                std=(sum((v-mean)**2 for v in vals)/len(vals))**0.5
                candidates.append({'layer':layer.name(),'count':len(vals),'min_m':min(vals),'max_m':max(vals),
                    'mean_m':mean,'median_m':pct(.5),'p10_m':pct(.1),'p90_m':pct(.9),'std_m':std,
                    'coverage_sample_pct':len(vals)/(nx*ny)*100.0,'grid_nx':nx,'grid_ny':ny})
        except Exception as exc:
            _diag_log('MDE LOCAL | camada {} ignorada: {}'.format(layer.name(), exc), Qgis.Warning)
    return max(candidates, key=lambda x:x['count']) if candidates else None

def metrics(geom, src_crs):
    wgs = QgsCoordinateReferenceSystem('EPSG:4674')
    tr_wgs = QgsCoordinateTransform(src_crs, wgs, QgsProject.instance())
    gw = QgsGeometry(geom); gw.transform(tr_wgs)
    cp = gw.pointOnSurface().asPoint()
    lon, lat = cp.x(), cp.y()
    zone = int((lon + 180)//6) + 1
    # SIRGAS 2000 / UTM para Brasil (hemisferio sul); WGS84 UTM para norte.
    utm = QgsCoordinateReferenceSystem('EPSG:{}'.format(31960 + zone if lat < 0 else 32600 + zone))
    gm = QgsGeometry(geom)
    gm.transform(QgsCoordinateTransform(src_crs, utm, QgsProject.instance()))
    if gm.isEmpty() or gm.area() <= 0: raise RuntimeError('Nao foi possivel calcular area/perimetro. Verifique o CRS e a geometria.')
    rings = polygon_rings(gm)
    rows=[]; outer_lens=[]; idx=0
    tr_geo = QgsCoordinateTransform(utm, wgs, QgsProject.instance())
    def _coord_dms(value, positive, negative):
        hemi = positive if value >= 0 else negative
        a = abs(float(value)); deg = int(a); mf = (a-deg)*60; minute = int(mf); sec = (mf-minute)*60
        return "{:02d}°{:02d}'{:05.2f}\" {}".format(deg, minute, sec, hemi)
    for part, ring_type, pts in rings:
        base = idx
        for i,p in enumerate(pts):
            q=pts[(i+1)%len(pts)]
            dist=math.hypot(q.x()-p.x(), q.y()-p.y())
            az=azimuth(p,q)
            geo_pt = QgsPointXY(p)
            geo_pt = tr_geo.transform(p)
            lon, lat = geo_pt.x(), geo_pt.y()
            idx += 1
            rows.append({'vertice':idx,'parte':part,'anel':ring_type,'x':p.x(),'y':p.y(),
                         'lon':lon,'lat':lat,'lon_dms':_coord_dms(lon,'E','W'),'lat_dms':_coord_dms(lat,'N','S'),
                         'proximo':base+((i+1)%len(pts))+1,'dist_m':dist,'az_graus':az,'az_dms':dms(az),'rumo':bearing_from_azimuth(az)})
            if ring_type=='Externo': outer_lens.append(dist)
    perim=gm.length(); area=gm.area()
    compact=perim/(2*math.sqrt(math.pi*area)) if area>0 else 0
    ordered_lens=sorted(outer_lens)
    def _percentile(values, q):
        if not values: return 0.0
        pos=(len(values)-1)*q; lo=int(math.floor(pos)); hi=int(math.ceil(pos))
        return values[lo] if lo==hi else values[lo]*(hi-pos)+values[hi]*(pos-lo)
    mean_len=sum(outer_lens)/len(outer_lens) if outer_lens else 0.0
    std_len=(sum((v-mean_len)**2 for v in outer_lens)/len(outer_lens))**0.5 if outer_lens else 0.0
    geometry_audit = audit_polygon_geometry(gm, rings)
    return {'geom_utm':gm,'geom_wgs':gw,'lon':lon,'lat':lat,'utm':utm,'epsg':utm.postgisSrid(),
            'area_m2':area,'area_ha':area/10000,'perim_m':perim,'perim_km':perim/1000,
            'outer_vertices':sum(len(p) for _,t,p in rings if t=='Externo'),
            'inner_vertices':sum(len(p) for _,t,p in rings if t=='Interno'),
            'vertices_total':idx,'mean_seg_m':mean_len,
            'median_seg_m':_percentile(ordered_lens,.50),'p25_seg_m':_percentile(ordered_lens,.25),
            'p75_seg_m':_percentile(ordered_lens,.75),'std_seg_m':std_len,
            'cv_seg_pct':(std_len/mean_len*100.0 if mean_len else 0.0),
            'min_seg_m':min(outer_lens) if outer_lens else 0,'max_seg_m':max(outer_lens) if outer_lens else 0,
            'compactness':compact,'rings':rings,'vertex_rows':rows,'geometry_audit':geometry_audit}


def assess_difficulty(m, osm, terrain=None):
    # Triagem heuristica. Atributos ambientais remotos nao substituem reconhecimento.
    pts=[]; score=0
    if m['perim_km'] > 20: score+=2; pts.append('Perimetro superior a 20 km (+2)')
    elif m['perim_km'] > 8: score+=1; pts.append('Perimetro entre 8 e 20 km (+1)')
    if m['outer_vertices'] > 500: score+=2; pts.append('Mais de 500 vertices externos (+2)')
    elif m['outer_vertices'] > 150: score+=1; pts.append('Mais de 150 vertices externos (+1)')
    if m['compactness'] > 3: score+=2; pts.append('Forma muito alongada/irregular (+2)')
    elif m['compactness'] > 1.8: score+=1; pts.append('Forma irregular (+1)')
    if m['mean_seg_m'] and m['mean_seg_m'] < 80: score+=1; pts.append('Lados medios curtos (+1)')
    if osm is not None and osm.get('vias_total',0)<3:
        score+=1; pts.append('Poucas vias mapeadas no raio consultado (+1)')
    if terrain and terrain.get('slope_mean_pct') is not None:
        sm = terrain['slope_mean_pct']
        sx = terrain.get('slope_max_pct') or 0
        if sm >= 20 or sx >= 45:
            score+=2; pts.append('Amostragem de relevo indica declividades acentuadas (+2)')
        elif sm >= 8 or sx >= 20:
            score+=1; pts.append('Amostragem de relevo indica declividades moderadas (+1)')
    level='Baixa' if score<=1 else ('Media' if score<=4 else 'Alta')
    return score,level,pts


def _index_class(score):
    return 'Baixa' if score <= 1 else ('Média' if score <= 4 else ('Alta' if score <= 7 else 'Muito alta'))


def assess_independent_indices(m, osm, terrain=None):
    """Índices separados: complexidade geométrica e dificuldade operacional.

    A classificação operacional fica como 'Não avaliada' quando não há evidência
    de terreno nem de contexto viário; ausência de dados não é tratada como baixa dificuldade.
    """
    gscore=0; greasons=[]
    if m.get('perim_km',0)>20: gscore+=2; greasons.append('Perímetro superior a 20 km (+2)')
    elif m.get('perim_km',0)>8: gscore+=1; greasons.append('Perímetro entre 8 e 20 km (+1)')
    if m.get('outer_vertices',0)>500: gscore+=2; greasons.append('Mais de 500 vértices externos (+2)')
    elif m.get('outer_vertices',0)>150: gscore+=1; greasons.append('Mais de 150 vértices externos (+1)')
    if m.get('compactness',0)>3: gscore+=2; greasons.append('Forma muito alongada/irregular (+2)')
    elif m.get('compactness',0)>1.8: gscore+=1; greasons.append('Forma irregular (+1)')
    if m.get('cv_seg_pct',0)>150: gscore+=2; greasons.append('Alta dispersão dos comprimentos dos lados (+2)')
    elif m.get('cv_seg_pct',0)>75: gscore+=1; greasons.append('Dispersão relevante dos comprimentos dos lados (+1)')
    if m.get('min_seg_m',999999)<1: gscore+=1; greasons.append('Existência de segmento inferior a 1 m (+1)')

    oscore=0; oreasons=[]; evidence=[]
    if osm is not None:
        evidence.append('viário')
        roads=osm.get('vias_total')
        if roads is not None and roads<3:
            oscore+=2; oreasons.append('Baixa densidade de vias mapeadas (+2)')
    if terrain and terrain.get('slope_mean_pct') is not None:
        evidence.append('relevo')
        sm=float(terrain.get('slope_mean_pct') or 0); sx=float(terrain.get('slope_max_pct') or 0)
        if sm>=20 or sx>=45: oscore+=3; oreasons.append('Declividades amostrais acentuadas (+3)')
        elif sm>=8 or sx>=20: oscore+=2; oreasons.append('Declividades amostrais moderadas (+2)')
        elif sm>=3 or sx>=8: oscore+=1; oreasons.append('Declividades amostrais suaves a moderadas (+1)')
    operational_level=_index_class(oscore) if evidence else 'Não avaliada'
    if not oreasons and evidence: oreasons.append('Nenhum fator adicional acionado nas evidências disponíveis.')
    return {'geometry_score':gscore,'geometry_level':_index_class(gscore),'geometry_reasons':greasons,
            'operational_score':(oscore if evidence else None),'operational_level':operational_level,
            'operational_reasons':oreasons,'operational_evidence':evidence}


def estimate_budget(m, route, score, days, local_km_day, overnight=False, _build_scenario=True):
    """Orçamento paramétrico auditável; custos de pernoite são opcionais."""
    for label, value, minimum in (
        ('dias de campo', days, 1), ('deslocamento local diário', local_km_day, 0)):
        if not isinstance(value, (int, float)) or not math.isfinite(float(value)) or value < minimum:
            raise ValueError('Valor inválido para {}.'.format(label))
    if not 0 <= C.get('tributos', 0) < 0.80:
        raise ValueError('A provisão fiscal deve estar entre 0% e 80%.')
    if BASE_IMOVEIS < 1:
        raise ValueError('BASE_IMOVEIS deve ser maior ou igual a 1.')

    field_days = int(math.ceil(float(days)))
    route_km_oneway = max(0.0, float((route or {}).get('dist_km') or 0.0))
    route_hours_oneway = max(0.0, float((route or {}).get('dur_h') or 0.0))
    transit_leg_days = 1 if route_hours_oneway >= 4.0 else 0
    transit_days = 2 * transit_leg_days
    total_away_days = field_days + transit_days
    scale = min(1.0, max(0.60, field_days / 6.0))
    rt_km = route_km_oneway * 2.0
    local_km = float(local_km_day) * field_days
    km_total = rt_km + local_km

    roles = [
        ('Engenheiro agrimensor / responsável técnico de campo', C['coordenador_dia']),
        ('Técnico de topografia / apoio GNSS', C['tecnico_dia']),
        ('Auxiliar de campo', C['auxiliar_dia'])]
    lines = []
    def add(stage, desc, qty, unit, unit_price):
        qty, unit_price = float(qty), float(unit_price)
        subtotal = qty * unit_price
        if not all(math.isfinite(x) for x in (qty, unit_price, subtotal)) or qty < 0 or unit_price < 0:
            raise ValueError('Item de orçamento inválido: {}.'.format(desc))
        lines.append({'etapa':stage, 'descricao':desc, 'quantidade':qty,
                      'unidade':unit, 'unitario':unit_price, 'subtotal':subtotal})

    add('Fundiário','Leitura e conferência individual da matrícula',1,'matrícula',C['matricula'])
    add('Fundiário','Conferência cruzada de CCIR, CIB/ITR',1,'conjunto documental',C['ccir_cib_itr'])
    add('Fundiário','Compatibilidade entre descrição registral e base espacial',1,'imóvel',C['compatibilidade'])
    add('Planejamento','Planejamento técnico rateado da estrutura mensal (base de 31 serviços)',1,'rateio/serviço',C['planejamento_lote']/BASE_IMOVEIS)

    add('Mobilização','Combustível de deslocamento rodoviário (ida e volta; custo parametrizado por km)',rt_km,'km rodado',C['combustivel_km'])
    add('Mobilização','Combustível dos deslocamentos locais (custo parametrizado por km)',local_km,'km rodado',C['combustivel_km'])
    add('Mobilização','Disponibilidade/locação de veículo — campo e trânsito',total_away_days,'veículo-dia',C['veiculo_dia'])
    add('Mobilização','Desgaste, manutenção e depreciação do veículo',km_total,'km rodado',C['desgaste_km'])

    lodging_days = total_away_days if overnight else 0
    lodging_person_days = C['hospedagem_pessoas'] * lodging_days
    if overnight:
        add('Logística','Hospedagem e alimentação (pernoite confirmado pelo usuário)',lodging_person_days,'pessoa-dia',C['hospedagem_pessoa_dia'])
    else:
        add('Logística','Hospedagem/alimentação não incluída — pernoite não informado',0,'pessoa-dia',C['hospedagem_pessoa_dia'])

    field_labor = transit_labor = 0.0
    for role, rate in roles:
        add('Mão de obra - campo',role,field_days,'profissional-dia',rate)
        field_labor += field_days * rate
        if transit_days:
            add('Mão de obra - trânsito',role+' — deslocamento de ida e retorno',transit_days,'profissional-dia',rate)
            transit_labor += transit_days * rate

    office_roles = [('Coordenação técnica de gabinete',0.5*scale,C['coordenador_dia']),
                    ('Desenho, processamento e peças técnicas',1.75*scale,C['cadista_dia'])]
    office_labor = 0.0
    for role, qty, rate in office_roles:
        add('Mão de obra - gabinete',role,qty,'profissional-dia equivalente',rate)
        office_labor += qty * rate
    labor = field_labor + transit_labor + office_labor
    add('Encargos sociais','Encargos sociais incidentes sobre mão de obra (premissa configurável)',labor,'base de MO',C['encargos'])

    add('Equipamentos','Locação de conjunto GNSS RTK completo — diária de campo',C['gnss_conjuntos']*field_days,'conjunto-receptor-dia',C['gnss_conjunto_dia'])
    add('Equipamentos','Acessórios, coletora, bastões e suporte — custo operacional diário',field_days,'equipe-dia',C['acessorios_dia'])
    add('Equipamentos','Software e estrutura de processamento — licença/uso por serviço',1,'serviço',C['software_servico'])
    add('Campo','EPI, comunicação e materiais de campo — custo diário da equipe',field_days,'equipe-dia',C['materiais_dia'])
    add('Processamento','Processamento GNSS e organização dos dados',scale,'imóvel-equivalente',C['processamento_lote']/BASE_IMOVEIS)
    add('Processamento','Ajustamento e cálculo',scale,'imóvel-equivalente',C['ajustamento_lote']/BASE_IMOVEIS)
    add('Qualidade','Controle topológico e controle de qualidade',scale,'imóvel-equivalente',C['qualidade_lote']/BASE_IMOVEIS)
    add('Peças técnicas','Elaboração e revisão da planta georreferenciada',1,'planta',C['planta'])
    add('Peças técnicas','Elaboração e revisão do memorial descritivo',1,'memorial',C['memorial'])
    add('SIGEF','Preparação e submissão ao SIGEF',1,'protocolo/imóvel',C['sigef'])
    add('SIGEF','Acompanhamento de análise e exigências ordinárias',1,'processo/imóvel',C['acompanhamento_sigef'])
    add('Gestão','Gestão contratual rateada da estrutura mensal (base de 31 serviços)',1,'rateio/serviço',C['gestao_lote']/BASE_IMOVEIS)

    # ART de obra/servico - Tabela A Confea 2026. A faixa depende do valor do contrato.
    # Calcula primeiro o preco sem ART e verifica novamente apos incluir a taxa para evitar
    # permanecer indevidamente na faixa de ate R$ 15.000,00 quando a propria taxa ultrapassa o limite.
    subtotal_sem_art = sum(x['subtotal'] for x in lines)
    def _preco_global_com_art(art_value):
        base = subtotal_sem_art + art_value
        reserve_value = base * 0.05
        direct_value = base + reserve_value
        overhead_value = direct_value * C['despesas_gerais']
        bdi_value = (direct_value + overhead_value) * C['bdi']
        pretax_value = direct_value + overhead_value + bdi_value
        rate = C['tributos']
        tax_value = pretax_value * rate / (1.0-rate) if rate else 0.0
        return pretax_value + tax_value
    art_fee = ART_TABELA_A_2026['ate_limite']
    if _preco_global_com_art(art_fee) > ART_TABELA_A_2026['limite']:
        art_fee = ART_TABELA_A_2026['acima_limite']
    add('Responsabilidade técnica','Taxa de registro da ART de obra/serviço — Tabela A Confea 2026',1,'ART',art_fee)

    direct_before_reserve = sum(x['subtotal'] for x in lines)
    reserve_rate = 0.05
    reserve = direct_before_reserve * reserve_rate
    add('Reserva técnica','Reserva operacional para imprevistos ordinários (5% do custo direto)',reserve_rate,'percentual',direct_before_reserve)
    direct = sum(x['subtotal'] for x in lines)
    overhead = direct * C['despesas_gerais']
    bdi = (direct + overhead) * C['bdi']
    pre_tax = direct + overhead + bdi
    tax_rate = C['tributos']
    tax = pre_tax * tax_rate / (1.0-tax_rate) if tax_rate else 0.0
    total = pre_tax + tax
    suggested_days = max(1, int(math.ceil((float(m.get('perim_km') or 0) / max(C.get('produtividade_km_dia',5.0),0.1)) * (1+min(.6,score*.08)))))
    result = {'detail':lines,'direct':direct,'direct_before_reserve':direct_before_reserve,
        'reserve':reserve,'reserve_rate':reserve_rate,'overhead':overhead,'bdi':bdi,
        'tax':tax,'tax_rate':tax_rate,'pre_tax':pre_tax,'total':total,
        'days':field_days,'suggested_days':suggested_days,'transit_days':transit_days,
        'total_away_days':total_away_days,'team_size':len(roles),'lodging_person_days':lodging_person_days,
        'overnight':bool(overnight),'office_scale':scale,'factor':1+min(.6,score*.08),
        'route_roundtrip_km':rt_km,'route_hours_oneway':route_hours_oneway,'local_km':local_km,
        'fuel_cost_per_km':C['combustivel_km'],'fuel_cost_total':(rt_km+local_km)*C['combustivel_km'],
        'fuel_method':'custo parametrizado por km; não representa preço de combustível/litro',
        'allocation_count':BASE_IMOVEIS,'field_labor':field_labor,'transit_labor':transit_labor,
        'equipment_mode':'Alugado','gnss_daily_rate':C['gnss_conjunto_dia'],
        'accessories_daily_rate':C['acessorios_dia'],'software_service_rate':C['software_servico'],
        'field_materials_daily_rate':C['materiais_dia'],'art_fee':art_fee,
        'art_table_year':ORCAMENTO_DATA_BASE,'art_table_limit':ART_TABELA_A_2026['limite'],
        'office_labor':office_labor,'labor_base':labor,'social_charges_rate':C['encargos'],
        'price_ha':total/m['area_ha'] if m.get('area_ha') else 0,
        'price_perim_km':total/m['perim_km'] if m.get('perim_km') else 0}
    if _build_scenario and suggested_days != field_days:
        result['productivity_scenario'] = estimate_budget(m, route, score, suggested_days, local_km_day, overnight, False)
    else:
        result['productivity_scenario'] = None
    return result


def ask_parameters():
    dlg=QDialog(); dlg.setWindowTitle('Parametros da analise e do orcamento'); form=QFormLayout(dlg)
    origin=QLineEdit(C['origem']); origin.setPlaceholderText('Em branco: identificar automaticamente a capital mais proxima'); prod=QDoubleSpinBox(); prod.setRange(.1,100); prod.setDecimals(1); prod.setValue(C['produtividade_km_dia']); prod.setSuffix(' km/dia')
    local=QDoubleSpinBox(); local.setRange(0,1000); local.setDecimals(1); local.setValue(C['km_locais_dia']); local.setSuffix(' km/dia')
    field_days=QSpinBox(); field_days.setRange(1,100); field_days.setValue(C['min_dias'])
    overnight=QCheckBox('Incluir hospedagem/alimentação com pernoite'); overnight.setChecked(False)
    form.addRow('Origem da equipe (opcional):',origin); form.addRow(QLabel('Deixe em branco para identificar automaticamente a capital brasileira mais proxima do imovel.')); form.addRow('Produtividade de referencia:',prod); form.addRow(QLabel('A produtividade serve como referencia de planejamento. Os dias de campo abaixo serao adotados exatamente como informados, sem aumento automatico. Dias de transito, quando aplicaveis, serao apresentados separadamente.')); form.addRow('Dias produtivos de campo (valor adotado):',field_days); form.addRow('Deslocamento local:',local); form.addRow('Logística:',overnight)
    buttons=QDialogButtonBox(QDialogButtonBox.Ok|QDialogButtonBox.Cancel); buttons.accepted.connect(dlg.accept); buttons.rejected.connect(dlg.reject); form.addRow(buttons)
    if dlg.exec_()!=QDialog.Accepted: return None
    return {'origin':origin.text().strip(),'prod':prod.value(),'local':local.value(),'field_days':field_days.value(),'overnight':overnight.isChecked()}


def choose_output():
    return QFileDialog.getExistingDirectory(None,'Escolha a pasta para salvar os resultados',QgsProject.instance().homePath() or str(Path.home()))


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


def _portable_xlsx_value(value):
    """Converte recursivamente valores QGIS em tipos serializáveis para o worker."""
    if value is None or isinstance(value, (str, int, float, bool)):
        if isinstance(value, float) and not math.isfinite(value): return None
        return value
    if isinstance(value, dict): return {str(k): _portable_xlsx_value(v) for k, v in value.items()}
    if isinstance(value, (list, tuple, set)): return [_portable_xlsx_value(v) for v in value]
    try:
        if hasattr(value, 'isNull') and value.isNull(): return None
    except Exception: pass
    try: return str(value)
    except Exception: return repr(value)

def make_xlsx(path, info, m, route, osm, terrain, weather, score, level, reasons,
              budget, origin, location, api_notes, basemap_status,
              bdg=None, incra_hits=None, soil=None, vtn=None):
    """Gera XLSX em Python isolado para impedir conflito de DLLs com QGIS/Qt/GDAL."""
    import subprocess, pickle, zipfile
    target = Path(path).expanduser().resolve(); target.parent.mkdir(parents=True, exist_ok=True)
    worker = Path(__file__).resolve().with_name('xlsx_worker.py')
    if not worker.is_file(): raise RuntimeError('Worker XLSX não encontrado: {}'.format(worker))
    # Exclui geometrias QGIS; a planilha utiliza métricas, vértices e CRS textual.
    mm = {k:v for k,v in m.items() if k not in ('geom_utm','geom_wgs','utm','rings')}
    mm['utm'] = str(m['utm'].authid() if hasattr(m.get('utm'),'authid') else m.get('epsg',''))
    args = [info, mm, route, osm, terrain, weather, score, level, reasons, budget,
            origin, location, api_notes, basemap_status, bdg, incra_hits, soil, vtn]
    args = _portable_xlsx_value(args)
    candidates=[]
    for root in (getattr(sys,'prefix',''),getattr(sys,'base_prefix','')):
        if root: candidates.append(Path(root)/'python.exe')
    exedir=Path(sys.executable).resolve().parent
    candidates.extend([exedir/'python.exe',exedir.parent/'Python312'/'python.exe'])
    python_exe=next((str(x) for x in candidates if x.is_file()),None)
    if not python_exe: raise RuntimeError('Python independente não encontrado. Verificados: {}'.format('; '.join(map(str,candidates))))
    temp_output=target.with_name(target.stem+'.worker.tmp.xlsx'); payload_path=target.with_name(target.stem+'.worker.payload')
    try:
        with open(payload_path,'wb') as f: pickle.dump(args,f,protocol=4)
        env=os.environ.copy()
        for key in ('PYTHONHOME','PYTHONPATH','QT_PLUGIN_PATH','QT_QPA_PLATFORM_PLUGIN_PATH','QGIS_PREFIX_PATH','GDAL_DATA','PROJ_LIB','PROJ_DATA'): env.pop(key,None)
        env['PYTHONNOUSERSITE']='1'
        proc=subprocess.run([python_exe,'-I',str(worker),str(payload_path),str(temp_output)],
            stdout=subprocess.PIPE,stderr=subprocess.PIPE,env=env,timeout=300,universal_newlines=True,
            creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
        if proc.returncode != 0: raise RuntimeError('Worker XLSX código {}: {}'.format(proc.returncode,(proc.stderr or proc.stdout or 'sem detalhes')[-5000:]))
        if not temp_output.is_file() or temp_output.stat().st_size<2000: raise RuntimeError('Worker não produziu XLSX válido.')
        with zipfile.ZipFile(str(temp_output),'r') as zf:
            bad=zf.testzip()
            if bad: raise RuntimeError('XLSX corrompido: '+str(bad))
            names=set(zf.namelist()); required={'[Content_Types].xml','xl/workbook.xml','xl/worksheets/sheet1.xml'}
            if required-names: raise RuntimeError('Estrutura XLSX incompleta: '+', '.join(sorted(required-names)))
            book=zf.read('xl/workbook.xml').decode('utf8','replace')
            for sheet in ('Resumo','Vertices e azimutes','Composicao de custos','Premissas e limitacoes'):
                if sheet not in book: raise RuntimeError('Aba obrigatória ausente: '+sheet)
            charts=[n for n in names if n.startswith('xl/charts/chart') and n.endswith('.xml')]
            if len(charts)<2: raise RuntimeError('Os dois gráficos de orçamento não foram encontrados.')
        os.replace(str(temp_output),str(target))
        _diag_log('XLSX OK | worker isolado | {:.2f} MB | Python={}'.format(target.stat().st_size/1048576,python_exe))
    except subprocess.TimeoutExpired: raise RuntimeError('Tempo limite de 300 s excedido na geração do XLSX.')
    except Exception as exc:
        try:
            if temp_output.exists(): temp_output.unlink()
        except Exception: pass
        raise RuntimeError('Falha na geração isolada do XLSX: {}'.format(exc)) from exc
    finally:
        try:
            if payload_path.exists(): payload_path.unlink()
        except Exception: pass

def concise_api_notes(notes):
    """Reduz avisos técnicos extensos a mensagens legíveis e sem duplicação."""
    result=[]
    overpass_failed=False
    seen=set()
    for raw in notes or []:
        msg=str(raw or '').strip()
        low=msg.lower()
        if not msg:
            continue
        if 'overpass' in low or 'via mapeada' in low:
            overpass_failed=True
            continue
        # Evita despejar URLs, exceções internas e mensagens repetidas no PDF.
        msg=re.sub(r'https?://\S+', '[serviço externo]', msg)
        msg=re.sub(r'HTTPSConnectionPool\([^)]*\)', 'falha de conexão', msg)
        msg=re.sub(r'\s+', ' ', msg).strip()
        if len(msg)>260:
            msg=msg[:257].rstrip()+'...'
        key=msg.casefold()
        if key not in seen:
            seen.add(key); result.append(msg)
    if overpass_failed:
        result.append('OpenStreetMap/Overpass: os servidores consultados estavam indisponíveis ou retornaram resposta inválida nesta execução. A quantidade de vias e a via mais próxima ficaram sem confirmação. Isso não comprova inexistência de estrada; recomenda-se repetir a consulta e conferir imagens recentes ou informação local.')
    return result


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



def make_memorial_pdf(path, info, m):
    # Gera memorial tabular com margens previsíveis e paginação compacta.
    from qgis.PyQt.QtGui import QTextDocument, QFont, QTextCursor, QTextBlockFormat, QTextFormat
    from qgis.PyQt.QtPrintSupport import QPrinter

    import gc, tempfile
    target_path = os.path.abspath(path)
    target_dir = os.path.dirname(target_path) or os.getcwd()
    os.makedirs(target_dir, exist_ok=True)
    fd, temp_path = tempfile.mkstemp(prefix='._memorial_', suffix='.pdf', dir=target_dir)
    os.close(fd)
    try:
        os.remove(temp_path)
    except OSError:
        pass
    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(temp_path)
    printer.setResolution(300)
    printer.setPageSize(QPrinter.A4)
    printer.setOrientation(QPrinter.Landscape)
    # Margens físicas equilibradas; o HTML não adiciona margens próprias.
    printer.setPageMargins(9, 10, 9, 10, QPrinter.Millimeter)

    def e(v):
        return html.escape(str(v if v is not None else ''))

    rows = []
    for r in m.get('vertex_rows', []):
        rows.append('<tr><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>'.format(
            e(r.get('vertice', '')), e(r.get('proximo', '')),
            fmt_num(r.get('x', 0), 3), fmt_num(r.get('y', 0), 3),
            e(r.get('lat_dms', '—')), e(r.get('lon_dms', '—')),
            fmt_num(r.get('dist_m', 0), 3), e(r.get('az_dms', '—')),
            e(r.get('rumo', '—')), e(r.get('anel', 'Externo'))))

    crs_obj = m.get('utm')
    crs = e(crs_obj.authid() if hasattr(crs_obj, 'authid') else m.get('epsg', ''))
    name = e(info.get('name', 'Imóvel analisado'))
    layer = e(info.get('layer', ''))
    fid = e(info.get('fid', ''))
    area = fmt_num(m.get('area_ha', 0), 4)
    perim = fmt_num(m.get('perim_m', 0), 3)
    count = int(m.get('vertices_total', len(rows)))
    audit = m.get('geometry_audit') or {}
    if audit.get('valid') is True:
        audit_summary = ('Geometria válida pelo GEOS. Alertas: {} vértice(s) colinear(es), '
                         '{} segmento(s) curto(s), {} segmento(s) longo(s) e {} duplicidade(s). '
                         'Nenhuma alteração automática foi realizada.').format(
            len(audit.get('collinear_vertices', [])), len(audit.get('short_segments', [])),
            len(audit.get('long_segments', [])), len(audit.get('duplicate_vertices', [])))
    else:
        audit_summary = 'Validação topológica requer conferência; consultar os avisos da análise técnica.'

    # Os dois quadros permanecem na mesma página sempre que houver espaço.
    # Para polígonos extensos, a tabela continua automaticamente nas páginas seguintes.
    if not rows:
        rows = ['<tr><td colspan="10">Não há vértices disponíveis.</td></tr>']

    colgroup = '<colgroup><col style="width:5%"><col style="width:5%"><col style="width:11%"><col style="width:11%"><col style="width:11%"><col style="width:11%"><col style="width:9%"><col style="width:13%"><col style="width:13%"><col style="width:11%"></colgroup>'
    table_header = '''<thead>
      <tr><th class="repeat-head" colspan="10">IMÓVEL: {name} | FID: {fid} | ÁREA: {area} ha | PERÍMETRO: {perim} m | VÉRTICES: {count} | CRS: {crs}</th></tr>
      <tr><th>Vértice</th><th>Próximo</th><th>Este UTM (m)</th><th>Norte UTM (m)</th><th>Latitude</th><th>Longitude</th><th>Distância (m)</th><th>Azimute</th><th>Rumo</th><th>Anel</th></tr>
    </thead>'''.format(name=name, fid=fid, area=area, perim=perim, count=count, crs=crs)
    tables_html = (
        '<div class="double-gap"></div>'
        '<h2>QUADRO DE COORDENADAS E ELEMENTOS DOS ALINHAMENTOS</h2>'
        '<table class="vertices">' + colgroup + table_header +
        '<tbody>' + ''.join(rows) + '</tbody></table>'
    )

    body = '''<!DOCTYPE html><html><head><meta charset="utf-8"><style>
    html, body { margin:0; padding:0; }
    body { font-family:Arial,sans-serif; color:#243447; font-size:7pt; line-height:1.18; }
    h1 { font-size:16pt; color:#17365D; margin:0 0 1mm 0; line-height:1.05; }
    .sub { color:#637487; font-size:7.4pt; margin:0 0 1.5mm 0; }
    .meta { width:100%; border-collapse:collapse; table-layout:fixed; margin:1.5mm 0 0 0; page-break-inside:avoid; }
    .meta td { border:1px solid #cbd5df; padding:2.6px 4px; background:#f5f8fa; line-height:1.1; }
    h2 { font-size:8.8pt; color:#17365D; margin:0 0 1.5mm 0; line-height:1.1; page-break-after:avoid; }
    .double-gap { height:8mm; min-height:8mm; }
    .page-marker { margin:0; padding:0; height:0; font-size:1pt; }
    .page-ident { color:#17365D; font-size:7pt; font-weight:bold; border-bottom:1px solid #b9c8d5; padding:0 0 2mm 0; margin:0 0 2mm 0; }
    table.vertices { width:100%; border-collapse:collapse; table-layout:fixed; font-size:6.7pt; margin:0; }
    .vertices th { background:#17365D; color:white; padding:2.5px 1.2px; border:1px solid #17365D; font-size:6.45pt; line-height:1.08; }
    .vertices td { padding:2.35px 1.2px; border:1px solid #cbd5df; text-align:center; white-space:nowrap; line-height:1.12; }
    .vertices tr:nth-child(even) td { background:#f3f6f8; }
    .vertices .repeat-head { background:#eaf0f4; color:#17365D; text-align:left; font-size:6.5pt; padding:3px 4px; }
    thead { display:table-header-group; }
    tr { page-break-inside:avoid; }
    .closing { margin-top:3mm; page-break-inside:avoid; }
    .note { margin:1mm 0; padding:4px 5px; background:#f5f8fa; border-left:2px solid #2e7180; line-height:1.16; font-size:6.45pt; page-break-inside:avoid; }
    .foot { color:#68798a; font-size:6.2pt; margin:1.5mm 0 0 0; line-height:1.12; }
    /* GEOORÇAMENTO 2.3.7 — capítulos técnicos 1 a 8 em páginas individuais */
    .report-one-page {{ page-break-before:always; page-break-after:auto; page-break-inside:auto; }}
    .report-one-page > .section-heading {{ margin:0 0 5px 0; padding:0 0 5px 0; font-size:12pt; }}
    .report-one-page p {{ font-size:8pt; line-height:1.25; margin:3px 0 5px 0; text-indent:0; }}
    .report-one-page h3 {{ font-size:9pt; margin:6px 0 3px 0; }}
    .report-one-page table {{ font-size:7pt; margin:4px 0 6px 0; }}
    .report-one-page th, .report-one-page td {{ padding:3px 4px; line-height:1.16; }}
    .report-one-page .small {{ font-size:7pt; line-height:1.2; }}
    .report-one-page .note, .report-one-page .warning, .report-one-page .info-card,
    .report-one-page .technical-callout {{ padding:5px 7px; margin:4px 0; font-size:7.2pt; line-height:1.2; }}
    #page-sec1 .decision-grid {{ margin:8px 0; }}
    #page-sec1 .decision-grid td {{ padding:8px 4px; }}
    #page-sec2 .geometry-audit {{ margin-top:4px; }}
    #page-sec2 .geometry-audit ul {{ columns:2; column-gap:12mm; }}
    #page-sec3 .complexity-kpis {{ margin:2px 0 3px 0; }}
    #page-sec3 .complexity-kpis td {{ padding:3px 3px; }}
    #page-sec3 .complexity-table {{ font-size:6.1pt; }}
    #page-sec3 .complexity-table td, #page-sec3 .complexity-table th {{ padding:1.8px 2.5px; line-height:1.05; }}
    #page-sec3 h3 {{ margin:3px 0 2px 0; font-size:8pt; }}
    #page-sec3 p, #page-sec3 .chapter-lead {{ font-size:6.8pt; line-height:1.1; margin:2px 0 3px 0; }}
    #page-sec3 .info-card, #page-sec3 .warning, #page-sec3 .technical-callout {{ padding:3px 5px; margin:2px 0; font-size:6.3pt; line-height:1.08; }}
    #page-sec4 .logistics-kpis td {{ padding:6px 3px; }}
    #page-sec5 table {{ font-size:7pt; }}
    #page-sec6 .pedology-guidance {{ background:#F2F6F9; border-left:4px solid #6B8EAA; padding:7px 9px; margin:6px 0; }}
    #page-sec7 .terrain-metrics td {{ text-align:center; }}
    #page-sec8 .climate-kpis td {{ background:#EEF4F7; border:1px solid #D3DEE6; text-align:center; padding:6px 4px; }}
    #page-sec8 .climate-kpis b {{ display:block; color:#173653; font-size:11pt; }}
    #page-sec8 .climate-kpis span {{ display:block; font-size:6.5pt; color:#607487; }}
    #page-sec8 .field-plan {{ background:#F1F6F8; border-left:4px solid #2E7180; padding:7px 9px; margin:6px 0; font-size:7.2pt; }}
        </style></head><body>
    <h1>MEMORIAL DESCRITIVO</h1>
    <div class="sub">REPRESENTAÇÃO TABULAR DOS VÉRTICES, COORDENADAS E ALINHAMENTOS</div>
    <table class="meta">
      <tr><td><b>Imóvel:</b> {name}</td><td><b>Camada:</b> {layer}</td><td><b>FID:</b> {fid}</td></tr>
      <tr><td><b>Área calculada:</b> {area} ha</td><td><b>Perímetro:</b> {perim} m</td><td><b>Vértices:</b> {count}</td></tr>
      <tr><td colspan="3"><b>Sistema projetado:</b> {crs} — SIRGAS 2000 / UTM. <b>Coordenadas geográficas:</b> SIRGAS 2000 (EPSG:4674).</td></tr>
      <tr><td colspan="3"><b>Auditoria geométrica:</b> {audit_short}</td></tr>
    </table>
    <div class="cover-note">DOCUMENTO TÉCNICO PRELIMINAR — QUADRO DE IDENTIFICAÇÃO DO IMÓVEL</div>
    {tables_html}
    <div class="closing">
      <div class="note"><b>Auditoria geométrica:</b> {audit_summary}</div>
      <div class="note"><b>Critérios técnicos:</b> coordenadas UTM e distâncias planimétricas calculadas no CRS projetado indicado; coordenadas geográficas transformadas para SIRGAS 2000 (EPSG:4674), em graus, minutos e segundos. Azimutes de quadrícula contados a partir do Norte da quadrícula; rumos em notação quadrantal. Cada linha representa o alinhamento do vértice inicial ao seguinte, incluindo o fechamento de cada anel.</div>
      <div class="foot">Documento gerado automaticamente a partir da geometria selecionada no QGIS. Peça técnica preliminar: conferir referencial, limites, método, precisão e exigências do órgão competente antes de uso registral ou certificação SIGEF.</div>
    </div>
    </body></html>'''
    for key, value in {
        'name': name, 'layer': layer, 'fid': fid, 'area': area, 'perim': perim,
        'count': count, 'crs': crs, 'tables_html': tables_html,
        'audit_summary': e(audit_summary),
        'audit_short': e('Válida pelo GEOS' if audit.get('valid') is True else 'Requer conferência topológica')
    }.items():
        body = body.replace('{' + key + '}', str(value))

    doc = QTextDocument()
    doc.setDocumentMargin(0)
    doc.setDefaultFont(QFont('Arial', 7))
    doc.setHtml(body)
    # A tabela flui naturalmente; o cabeçalho é repetido pelo mecanismo de impressão.
    doc.print_(printer)
    # QPrinter finaliza o trailer do PDF ao ser destruído; liberar os objetos
    # antes da validação evita falso negativo de arquivo ainda não descarregado.
    del doc
    del printer
    gc.collect()
    if not os.path.isfile(temp_path) or os.path.getsize(temp_path) < 1000:
        try:
            os.remove(temp_path)
        except OSError:
            pass
        raise RuntimeError('QPrinter não finalizou o PDF do memorial (arquivo ausente ou incompleto).')
    with open(temp_path, 'rb') as pdf_file:
        if pdf_file.read(5) != b'%PDF-':
            os.remove(temp_path)
            raise RuntimeError('O arquivo temporário do memorial não possui assinatura PDF válida.')
    os.replace(temp_path, target_path)


def make_report_pdf(path, info, m, route, osm, terrain, weather, score, level, reasons, budget, origin, location, api_notes, basemap_status, bdg=None, incra_hits=None, soil=None, vtn=None, hotels=None, official_fundiary=None):
    # Dado fundiário oficial é opcional; nunca deve impedir a emissão do relatório.
    if not isinstance(official_fundiary, dict):
        official_fundiary = {'status':'not_configured','sncr':[],'sigef':[],'queries':[],
                             'warnings':['Consulta oficial não disponibilizada nesta execução.']}
    from qgis.PyQt.QtGui import QTextDocument, QTextCursor, QTextBlockFormat, QTextFormat
    from qgis.PyQt.QtPrintSupport import QPrinter

    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(path)
    printer.setPageSize(QPrinter.A4)
    printer.setPageMargins(13, 13, 13, 13, QPrinter.Millimeter)
    doc = QTextDocument()
    # Evita somar a margem interna padrão do QTextDocument às margens do QPrinter.
    doc.setDocumentMargin(0)
    doc.setMetaInformation(QTextDocument.DocumentTitle, 'Relatório técnico de análise e orçamento — {}'.format(info.get('name', 'Imóvel analisado')))
    # QTextDocument não possui o metadado DocumentAuthor no Qt/PyQt do QGIS 3.40.
    # O título do documento é mantido; a autoria não é definida por essa API.
    doc.setDefaultFont(QFont('Arial', 9))

    def esc(value):
        return html.escape(str(value if value is not None else ''))

    # Dados fundiários oficiais são opcionais. Ausência de consulta remota
    # nunca pode interromper a emissão do relatório técnico.

    # Área cadastral x área geométrica: comparação informativa, sem declarar uma fonte como oficial.
    attr_area = info.get('area_attribute_ha')
    geom_area = float(m.get('area_ha') or 0.0)
    if attr_area and geom_area > 0:
        area_diff = geom_area - float(attr_area)
        area_pct = abs(area_diff) / float(attr_area) * 100.0
        area_reconciliation_html = (
            '<div class="info-card"><h3>Conciliação de áreas</h3>'
            '<table><tr><th>Origem</th><th class="num">Área (ha)</th></tr>'
            '<tr><td>Geometria calculada pelo QGIS</td><td class="num">{}</td></tr>'
            '<tr><td>Atributo cadastral ({})</td><td class="num">{}</td></tr>'
            '<tr><td><b>Diferença geométrica − atributo</b></td><td class="num"><b>{} ha</b></td></tr></table>'
            '<p class="small">Diferença absoluta: {} m² ({}%). O atributo é informação da camada e não substitui área oficial de certificação ou registro. Verificar método, precisão, CRS e origem dos dados.</p></div>'
        ).format(fmt_num(geom_area,4), esc(info.get('area_attribute_field','atributo')), fmt_num(attr_area,4),
                 fmt_num(area_diff,4), fmt_num(abs(area_diff)*10000,2), fmt_num(area_pct,3))
    else:
        area_reconciliation_html = ('<div class="info-card"><h3>Conciliação de áreas</h3><p>Não foi encontrado atributo de área cadastral válido em hectares para comparação. A área apresentada corresponde à geometria selecionada e calculada pelo QGIS.</p></div>')

    indices = assess_independent_indices(m, osm, terrain)
    audit = m.get('geometry_audit') or audit_polygon_geometry(m.get('geom_utm'), m.get('rings', []))
    audit_items = []
    if audit.get('valid') is False:
        audit_items.append('<li><b>Geometria inválida:</b> {}. Revisar antes de utilizar os resultados.</li>'.format(esc(audit.get('validity_reason') or 'falha de validação topológica')))
    elif audit.get('valid') is True:
        audit_items.append('<li>Validação GEOS: geometria válida.</li>')
    if audit.get('duplicate_vertices'):
        audit_items.append('<li><b>Vértices coincidentes:</b> {} ocorrência(s) dentro da tolerância de 1 mm.</li>'.format(len(audit['duplicate_vertices'])))
    if audit.get('short_segments'):
        audit_items.append('<li><b>Segmentos muito curtos:</b> {} ocorrência(s), abaixo de 0,05 m.</li>'.format(len(audit['short_segments'])))
    if audit.get('collinear_vertices'):
        details = ', '.join('V{} (parte {}, {})'.format(x['vertice'], x['parte'], x['anel']) for x in audit['collinear_vertices'][:8])
        audit_items.append('<li><b>Possíveis vértices colineares:</b> {} ocorrência(s): {}. Conferir necessidade geométrica e documentação; nenhum vértice é removido automaticamente.</li>'.format(len(audit['collinear_vertices']), esc(details)))
    if audit.get('long_segments'):
        details = ', '.join('V{}–V{} ({:.2f} m)'.format(x['segmento'][0],x['segmento'][1],x['dist_m']) for x in audit['long_segments'][:8])
        audit_items.append('<li><b>Segmentos longos (&gt; 1.000 m):</b> {} ocorrência(s): {}. Conferir se o alinhamento corresponde ao limite esperado.</li>'.format(len(audit['long_segments']), esc(details)))
    if audit.get('sharp_angles'):
        audit_items.append('<li><b>Deflexões muito pequenas (&lt; 5°):</b> {} ocorrência(s); revisar junto ao memorial e à origem dos vértices.</li>'.format(len(audit['sharp_angles'])))
    if not audit_items:
        audit_items.append('<li>Não foram identificadas duplicidades, segmentos muito curtos ou vértices quase colineares pelos limiares desta auditoria.</li>')
    geometry_audit_html = '<div class="info-card geometry-audit"><h3>Auditoria geométrica automática</h3><ul>{}</ul><p class="small">Triagem não destrutiva. Limiares: duplicidade 0,001 m; segmento curto 0,05 m; segmento longo acima de 1.000 m; deflexão colinear ≤ 0,02° e afastamento ≤ 0,10 m; deflexão muito pequena abaixo de 5°. A identificação não autoriza simplificação nem substitui validação cadastral.</p></div>'.format(''.join(audit_items))

    rows = ''.join(
        '<tr><td>{}</td><td>{}</td><td class="num">{}</td><td>{}</td><td class="num">{}</td><td class="num">{}</td></tr>'.format(
            esc(x.get('etapa', '')), esc(x.get('descricao', '')),
            fmt_num(x.get('quantidade', 0), 3), esc(x.get('unidade', '')),
            money(x.get('unitario', 0)), money(x.get('subtotal', 0)))
        for x in budget.get('detail', []))
    if not rows:
        rows = '<tr><td colspan="6">Composição não informada</td></tr>'
    # Gráficos vetoriais desenhados com QPainter: independentes de CSS de navegador.
    from qgis.PyQt.QtCore import QRectF
    from qgis.PyQt.QtGui import QPainterPath
    chart_images = {}
    def _chart_base(title, subtitle, width=1000, height=380):
        img = QImage(width, height, QImage.Format_ARGB32); img.fill(QColor('#FFFFFF'))
        p = QPainter(img); p.setRenderHint(QPainter.Antialiasing, True)
        p.setPen(QColor('#17365D')); p.setFont(QFont('Arial', 19, QFont.Bold)); p.drawText(35, 42, title)
        p.setPen(QColor('#657586')); p.setFont(QFont('Arial', 10)); p.drawText(35, 67, subtitle)
        return img, p
    def _finish_chart(img, painter, key):
        painter.end(); chart_images[key] = img
        # A imagem é inserida depois do setHtml por QTextImageFormat, em pontos físicos.
        # O parser HTML do Qt ignora/reescalona atributos width/height de img em alguns builds.
        return '<p class="chart-placeholder">[[CHART:{}]]</p>'.format(key)
    def _draw_bar_chart(title, subtitle, pairs, key, value_suffix='', max_items=12, sort_values=True):
        pairs = [(str(k), float(v)) for k,v in pairs if v is not None and math.isfinite(float(v)) and float(v)>=0]
        if sort_values:
            pairs = sorted(pairs, key=lambda z:z[1], reverse=True)
        pairs = pairs[:max_items]
        img,p = _chart_base(title,subtitle,1100,max(300,110+len(pairs)*34))
        maxv=max([v for _,v in pairs] or [1.0]) or 1.0
        top=95; rowh=31; labelw=310; barw=560
        for i,(label,val) in enumerate(pairs):
            y=top+i*rowh
            p.setPen(QColor('#34495E')); p.setFont(QFont('Arial',10)); p.drawText(35,y+18,label[:42])
            p.setPen(Qt.NoPen); p.setBrush(QColor('#E8EEF3')); p.drawRoundedRect(labelw,y,barw,15,5,5)
            p.setBrush(QColor('#2E7180')); p.drawRoundedRect(labelw,y,max(2,int(barw*val/maxv)),15,5,5)
            p.setPen(QColor('#263445')); p.drawText(labelw+barw+12,y+13, (money(val) if value_suffix=='R$' else fmt_num(val,1)+value_suffix))
        return _finish_chart(img,p,key)
    # Painel financeiro único: preço global + composição do preço + custos por etapa.
    # Não gerar gráficos territoriais/ambientais neste relatório.
    price_total=float(budget.get('total') or 0.0)
    price_parts=[
        ('Custos diretos',float(budget.get('direct_before_reserve') or 0.0)),
        ('Reserva operacional',float(budget.get('reserve') or 0.0)),
        ('Despesas gerais',float(budget.get('overhead') or 0.0)),
        ('BDI',float(budget.get('bdi') or 0.0)),
        ('Provisão fiscal estimativa',float(budget.get('tax') or 0.0))
    ]
    stage_totals={}
    for item in budget.get('detail',[]):
        stage=str(item.get('etapa','Outros'))
        stage_totals[stage]=stage_totals.get(stage,0.0)+float(item.get('subtotal') or 0.0)
    stage_items=list(stage_totals.items())
    stage_items.sort(key=lambda x:x[1], reverse=True)
    # Limita o painel a 18 linhas legíveis; agrega apenas a cauda visual em "Demais etapas".
    if len(stage_items) > 18:
        stage_items = stage_items[:17] + [('Demais etapas', sum(v for _,v in stage_items[17:]))]
    stage_sum=sum(v for _,v in stage_items) or 1.0

    chart_height = max(1500, 790 + len(stage_items) * 43 + 170)
    budget_img=QImage(1500, chart_height, QImage.Format_ARGB32)
    budget_img.fill(QColor('#FFFFFF'))
    bp=QPainter(budget_img)
    bp.setRenderHint(QPainter.Antialiasing, True)
    bp.setPen(QColor('#17365D')); bp.setFont(QFont('Arial',29,QFont.Bold))
    bp.drawText(55,52,'PAINEL FINANCEIRO DO ORÇAMENTO')
    bp.setPen(QColor('#657586')); bp.setFont(QFont('Arial',15))
    bp.drawText(55,88,'Preço global estimado, participação percentual e custos por etapa | Fonte: composição analítica XLSX')
    # Faixa do preço global
    bp.setPen(Qt.NoPen); bp.setBrush(QColor('#17365D'))
    bp.drawRoundedRect(QRectF(55,115,1390,94),16,16)
    bp.setPen(QColor('#FFFFFF')); bp.setFont(QFont('Arial',15,QFont.Bold))
    bp.drawText(85,151,'PREÇO GLOBAL ESTIMADO')
    bp.setFont(QFont('Arial',33,QFont.Bold))
    bp.drawText(85,190,money(price_total))
    # Gráfico de rosca da formação do preço
    colors=['#17365D','#D69E36','#2E7180','#6D8296','#9A6B83']
    cx,cy,diam=310,440,390
    angle0=0.0
    for idx,(label,val) in enumerate(price_parts):
        angle=360.0*max(0.0,val)/price_total if price_total>0 else 0.0
        bp.setBrush(QColor(colors[idx])); bp.setPen(QPen(QColor('#FFFFFF'),3))
        bp.drawPie(QRectF(cx-diam/2,cy-diam/2,diam,diam),int(angle0*16),int(angle*16))
        angle0+=angle
    bp.setPen(Qt.NoPen); bp.setBrush(QColor('#FFFFFF'))
    bp.drawEllipse(QRectF(cx-92,cy-92,184,184))
    bp.setPen(QColor('#17365D')); bp.setFont(QFont('Arial',13,QFont.Bold))
    bp.drawText(QRectF(cx-85,cy-25,170,28),Qt.AlignCenter,'PREÇO GLOBAL')
    bp.setFont(QFont('Arial',15,QFont.Bold))
    bp.drawText(QRectF(cx-86,cy+8,172,34),Qt.AlignCenter,money(price_total))
    # Legenda detalhada
    bp.setPen(QColor('#17365D')); bp.setFont(QFont('Arial',19,QFont.Bold))
    bp.drawText(575,270,'FORMAÇÃO DO PREÇO')
    for idx,(label,val) in enumerate(price_parts):
        yy=325+idx*70
        pct=(val/price_total*100.0) if price_total else 0.0
        bp.setPen(Qt.NoPen); bp.setBrush(QColor(colors[idx]))
        bp.drawRoundedRect(QRectF(575,yy-20,26,26),5,5)
        bp.setPen(QColor('#263445')); bp.setFont(QFont('Arial',14,QFont.Bold))
        bp.drawText(620,yy,label)
        bp.setFont(QFont('Arial',13))
        bp.setPen(QColor('#526273'))
        bp.drawText(620,yy+29,'{}  |  {:.1f}% do preço global'.format(money(val),pct))
    # Divisor e gráfico de barras por etapa
    bp.setPen(QPen(QColor('#D8E0E8'),2)); bp.drawLine(55,635,1445,635)
    bp.setPen(QColor('#17365D')); bp.setFont(QFont('Arial',19,QFont.Bold))
    bp.drawText(55,685,'COMPOSIÇÃO DOS CUSTOS POR ETAPA')
    bp.setPen(QColor('#657586')); bp.setFont(QFont('Arial',11))
    bp.drawText(55,715,'Valores absolutos e participação no total dos itens discriminados na composição analítica.')
    max_stage=max([v for _,v in stage_items] or [1.0]) or 1.0
    label_x,bar_x,bar_w,value_x=55,455,735,1220
    row_top,row_h=770,43
    for idx,(label,val) in enumerate(stage_items[:20]):
        yy=row_top+idx*row_h
        pct=(val/stage_sum*100.0) if stage_sum else 0.0
        bp.setPen(QColor('#34495E')); bp.setFont(QFont('Arial',14,QFont.Bold if idx==0 else QFont.Normal))
        bp.drawText(QRectF(label_x,yy-2,385,29),Qt.AlignVCenter|Qt.AlignLeft,str(label)[:44])
        bp.setPen(Qt.NoPen); bp.setBrush(QColor('#EDF1F5'))
        bp.drawRoundedRect(QRectF(bar_x,yy,bar_w,25),6,6)
        bp.setBrush(QColor('#2E7180' if idx==0 else '#477C9B'))
        bp.drawRoundedRect(QRectF(bar_x,yy,max(2,bar_w*val/max_stage),25),6,6)
        bp.setPen(QColor('#263445')); bp.setFont(QFont('Arial',13,QFont.Bold))
        bp.drawText(QRectF(value_x,yy-6,300,30),Qt.AlignVCenter,
                    '{}  ({:.1f}%)'.format(money(val),pct))
    bp.setPen(QColor('#657586')); bp.setFont(QFont('Arial',10))
    bp.drawText(55,1420,'Leitura: as barras mostram valores e participação relativa entre as etapas discriminadas.')
    bp.drawText(55,1450,'Nota: reserva operacional, BDI e provisão fiscal seguem as premissas da planilha; não representam lucro líquido.')
    bp.end()
    chart_images['budget_financial_dashboard']=budget_img
    budget_chart_html='<p class="chart-placeholder">[[CHART:budget_financial_dashboard]]</p>'
    price_chart_html=''
    stage_chart_html=''
    area_chart_html=''
    climate_vector_chart=''
    annual_chart=''
    slope_chart=''
    elevation_hist_chart=''

    geom_reason_html = ''.join('<li>{}</li>'.format(esc(x)) for x in indices['geometry_reasons']) or '<li>Nenhum fator geométrico adicional acionado.</li>'
    op_reason_html = ''.join('<li>{}</li>'.format(esc(x)) for x in indices['operational_reasons']) or '<li>Sem evidências operacionais suficientes.</li>'
    independent_indices_html = (
        '<div class="info-card"><h3>Índices independentes de avaliação</h3>'
        '<table><tr><th>Dimensão</th><th>Classe</th><th>Pontuação</th><th>Fundamentação</th></tr>'
        '<tr><td>Complexidade geométrica</td><td><b>{}</b></td><td>{}</td><td><ul>{}</ul></td></tr>'
        '<tr><td>Dificuldade operacional</td><td><b>{}</b></td><td>{}</td><td><ul>{}</ul></td></tr></table>'
        '<p class="small">Os índices são triagens internas independentes. A dificuldade operacional só é classificada quando existem evidências de contexto viário ou relevo; dados ausentes não são interpretados como ausência de dificuldade. Nenhum índice substitui a pontuação normativa da Portaria INCRA nº 12/2025 nem o reconhecimento de campo.</p></div>'
    ).format(esc(indices['geometry_level']), indices['geometry_score'], geom_reason_html,
             esc(indices['operational_level']), (indices['operational_score'] if indices['operational_score'] is not None else 'N/A'), op_reason_html)

    if isinstance(route, dict) and route.get('dist_km') is not None:
        route_txt = (fmt_num(route.get('dist_km')) + ' km; ' + fmt_num(route.get('dur_h')) +
                     ' h (estimativa) até o trecho roteável da via mapeada ' +
                     str(route.get('access_name', 'destino aproximado')))
    elif isinstance(route, dict) and route.get('access_distance_km') is not None:
        route_txt = ('Rota rodoviária indisponível; via mapeada mais próxima: ' +
                     str(route.get('access_name', 'via sem nome')) + '; distância imóvel–via: ' +
                     fmt_num(route.get('access_distance_km')) + ' km em linha reta.')
    else:
        route_txt = 'Rota rodoviária e via próxima não identificadas nesta execução.'
    reasons_html = ''.join('<li>{}</li>'.format(esc(x)) for x in reasons)
    if not reasons_html:
        reasons_html = '<li>Nenhum fator adicional identificado pela regra heuristica.</li>'

    # Referência monetária oficial INCRA (Portaria 12/2025) e referências históricas AETESP.
    # O score heurístico do analisador NÃO é equivalente à pontuação oficial de seis critérios.
    refs = incra_portaria_12_reference()
    quoted_km = float(budget.get('price_perim_km') or 0.0)
    quoted_ha = float(budget.get('price_ha') or 0.0)
    scenario = budget.get('productivity_scenario')
    if scenario:
        scenario_comparison_html = ('<table class="budget-summary"><tr><th>Cenário</th><th class="num">Dias de campo</th><th class="num">Custo direto + reserva</th><th class="num">Preço global</th><th class="num">Diferença</th></tr>'
            '<tr><td>Prazo informado</td><td class="num">{}</td><td class="num">{}</td><td class="num">{}</td><td class="num">—</td></tr>'
            '<tr><td>Prazo por produtividade</td><td class="num">{}</td><td class="num">{}</td><td class="num">{}</td><td class="num">{}</td></tr></table>').format(
                budget['days'], money(budget['direct']), money(budget['total']), scenario['days'],
                money(scenario['direct']), money(scenario['total']), money(scenario['total']-budget['total']))
    else:
        scenario_comparison_html = '<div class="note">O prazo informado é igual ou superior ao prazo indicativo calculado pela produtividade configurada; não há cenário alternativo de maior duração nesta simulação.</div>'
    budget_logistics_warning = ''
    if route is None or route.get('dist_km') is None:
        budget['route_cost_unconfirmed'] = True
        budget_logistics_warning = ('<div class="warning"><b>Deslocamento não calculado:</b> a rota rodoviária não foi obtida nesta execução. '
            'O custo de mobilização rodoviária foi mantido em zero apenas como ausência de valor calculado, não como deslocamento gratuito. '
            'Preencher distância, tempo, combustível, desgaste e eventual pernoite antes de aprovar o preço.</div>')
    if float(budget.get('route_hours_oneway') or 0) >= 4 and not budget.get('overnight'):
        budget_logistics_warning = ('<div class="warning"><b>Validação logística pendente:</b> a rota estimada exige deslocamento prolongado por sentido, mas hospedagem/alimentação com pernoite não foi incluída. Confirmar se a equipe realizará o trajeto sem pernoite; caso contrário, atualizar os dias e custos de logística antes de fechar a proposta.</div>')
    monetary_reference_section = (
        '<div class="technical-callout"><b>Referência principal — Portaria INCRA nº 12, de 23/04/2025:</b> '
        'o Anexo I estabelece seis faixas de pontuação e preços médios por quilômetro linear, hectare e lote. '
        'A nota [1] admite variação de ±10% em função das particularidades do objeto e dos encargos/insumos regionais. '
        'A Portaria foi concebida para contratações do INCRA em áreas do PNRA, glebas públicas federais e outras '
        'sob sua jurisdição; constitui parâmetro comparativo qualificado, não tarifa obrigatória para contratação privada.</div>'
    )
    monetary_reference_section += (
        '<h3>Anexo I — Quadro 2: referência por quilômetro linear</h3>'
        '<table><tr><th>Pontuação</th><th class="num">Rendimento (km/dia)</th>'
        '<th class="num">Preço médio (R$/km)</th><th class="num">Faixa ±10% (R$/km)</th></tr>{}</table>'
        '<h3>Anexo I — Quadro 2: referências por hectare e por lote</h3>'
        '<table><tr><th>Pontuação</th><th class="num">Preço médio (R$/ha)</th>'
        '<th class="num">Faixa ±10% (R$/ha)</th><th class="num">Preço médio (R$/lote)</th>'
        '<th class="num">Faixa ±10% (R$/lote)</th></tr>{}</table>'
    ).format(
        ''.join(
            '<tr><td>{:02d}–{:02d}</td><td class="num">{}</td><td class="num">{}</td><td class="num">{} a {}</td></tr>'.format(
                r['min'], r['max'], fmt_num(r['productivity'], 2), money(r['km']), money(r['km_low']), money(r['km_high']))
            for r in refs
        ),
        ''.join(
            '<tr><td>{:02d}–{:02d}</td><td class="num">{}</td><td class="num">{} a {}</td><td class="num">{}</td><td class="num">{} a {}</td></tr>'.format(
                r['min'], r['max'], money(r['ha']), money(r['ha_low']), money(r['ha_high']),
                money(r['lot']), money(r['lot_low']), money(r['lot_high']))
            for r in refs
        )
    )
    monetary_reference_section += (
        '<h3>Indicadores do orçamento deste imóvel</h3>'
        '<table><tr><th>Indicador calculado</th><th class="num">Orçamento estimado</th>'
        '<th>Como interpretar</th></tr>'
        '<tr><td>Preço por km de perímetro</td><td class="num">{}</td><td>Comparar com a faixa oficial somente após classificar formalmente os seis critérios.</td></tr>'
        '<tr><td>Preço por hectare</td><td class="num">{}</td><td>Indicador alternativo ao preço por km; não somar as duas bases.</td></tr>'
        '<tr><td>Preço global preliminar</td><td class="num">{}</td><td>Composição própria deste imóvel, com escopo e premissas discriminados na seção 9.</td></tr></table>'
    ).format(money(quoted_km), money(quoted_ha), money(budget.get('total', 0)))
    monetary_reference_section += (
        '<div class="warning"><b>Não equivalência de pontuação:</b> a pontuação heurística de complexidade exibida na seção 3 '
        'não foi convertida em faixa oficial da Portaria. O art. 3º exige pontuar individualmente: vegetação, relevo, '
        'insalubridade, acesso, clima e área média dos lotes. Parte desses dados depende de inspeção, informação sanitária '
        'e anteprojeto de parcelamento. A classificação oficial deve ser preenchida/validada pelo responsável técnico; '
        'não seria correto selecionar automaticamente uma faixa usando o score interno do script.</div>'
    )
    monetary_reference_section += (
        '<h3>Referências complementares — AETESP / APEAESP</h3>'
        '<table><tr><th>Documento</th><th>Conteúdo aproveitável</th><th>Uso neste orçamento</th><th>Limitação</th></tr>'
        '<tr><td><b>Composição de Preços Unitários Referenciais — janeiro/2015</b></td>'
        '<td>Composições por equipe/dia e produtividade; poligonais entre R$ 715,00 e R$ 1.417,00/km; '
        'levantamentos planialtimétricos de R$ 1.303,00 a R$ 1.628,00/ha; cadastrais de R$ 3.195,00 a '
        'R$ 5.592,00/ha; mobilização, estadia, alimentação e abertura de picadas discriminadas.</td>'
        '<td>Referência metodológica para decompor equipe, produtividade, mobilização, apoio logístico, '
        'equipamentos e serviços adicionais.</td>'
        '<td>Valores nominais antigos e salários/equipamentos informados com referência de abril/2004; '
        'não usar como preço atual sem atualização e pesquisa regional. Topografia não é idêntica a '
        'georreferenciamento rural/SIGEF.</td></tr>'
        '<tr><td><b>Composição de Preços Unitários Referenciais — janeiro/2009</b></td>'
        '<td>Estrutura de equipes, produtividade, custos de campo e gabinete, mobilização, estadia e '
        'serviços acessórios de topografia.</td>'
        '<td>Referência histórica de estruturação do orçamento e identificação de itens que não devem '
        'ser omitidos.</td>'
        '<td>Base ainda mais antiga; valores monetários não são diretamente comparáveis aos atuais e '
        'não devem ser somados nem utilizados como tarifa vigente.</td></tr></table>'
        '<h3>Critérios de adaptação à execução rural no Norte/Centro-Oeste</h3>'
        '<ul>'
        '<li><b>Produtividade:</b> adotar a produtividade da Portaria como referência de planejamento, '
        'mas ajustar conforme vegetação, relevo, densidade de vértices, limites naturais/artificiais, '
        'fragmentação da área e deslocamento interno.</li>'
        '<li><b>Acesso remoto:</b> quando não houver via mapeada até o imóvel, orçar deslocamento até a '
        'via/localidade mais próxima identificada e prever reconhecimento do trecho final, sem presumir '
        'que a rota pública chega ao perímetro.</li>'
        '<li><b>Equipe e equipamentos:</b> dimensionar apenas os recursos efetivamente necessários ao '
        'método e ao escopo. Evitar replicar automaticamente a estrutura de duas equipes e três receptores '
        'da composição de referência do INCRA para um imóvel isolado de pequena escala.</li>'
        '<li><b>Custos regionais:</b> atualizar combustível, diárias, hospedagem, alimentação, mão de obra, '
        'manutenção, depreciação e materiais com cotações da região e data da proposta.</li>'
        '<li><b>BDI e tributos:</b> manter separados custos diretos, despesas indiretas, riscos, seguros, '
        'despesas financeiras, lucro e tributos. Não somar novamente impostos que já estejam incorporados '
        'na composição de BDI; conferir regime tributário e retenções do contrato.</li>'
        '</ul>'
        '<div class="warning"><b>Nota de interpretação:</b> a pontuação automática deste relatório é uma '
        'triagem baseada em dados geoespaciais e APIs. A classificação da Portaria exige avaliação explícita '
        'dos seis critérios do art. 3º. Insalubridade, clima no período efetivo de campo, vegetação observada '
        'e área média dos lotes não podem ser inferidos integralmente por uma API. A faixa indicada deve ser '
        'confirmada pelo responsável técnico antes de servir como parâmetro de preço.</div>'
        '<p class="small"><b>Fontes monetárias:</b> Portaria INCRA nº 12, de 23/04/2025, Anexo I, Quadros 1 e 2, '
        'e Anexos II a IV; AETESP/APEAESP, Composição de Preços Unitários Referenciais de Serviços de Topografia, '
        'janeiro/2015, especialmente premissas (p. 4), dificuldades (p. 5), composições (pp. 6–24) e tabela '
        'de preços (p. 25); APEAESP, composição referencial de janeiro/2009, utilizada apenas como registro histórico.</p>'
    )


    # Indicadores observados para qualificar a leitura operacional, sem confundir
    # dados remotos de triagem com vistoria ou garantia de acesso em campo.
    def valnum(obj, key, digits=2, suffix=''):
        value = obj.get(key) if isinstance(obj, dict) else None
        try:
            if value is None:
                return 'Não disponível'
            return fmt_num(float(value), digits) + suffix
        except Exception:
            return esc(value)

    access_km = route.get('access_distance_km') if isinstance(route, dict) else None
    access_name = route.get('access_name', 'Não identificado') if isinstance(route, dict) else 'Não identificado'
    access_type = route.get('access_highway', 'Não informado') if isinstance(route, dict) else 'Não informado'
    access_surface = route.get('access_surface', 'Não informada') if isinstance(route, dict) else 'Não informada'
    access_tracktype = route.get('access_tracktype', 'Não informado') if isinstance(route, dict) else 'Não informado'
    access_status = route.get('access_status', 'Não identificado') if isinstance(route, dict) else 'Não identificado'
    access_radius = route.get('access_search_radius_m') if isinstance(route, dict) else None
    snap_distance = route.get('access_snap_distance_m') if isinstance(route, dict) else None
    route_provider = route.get('provider', 'Não disponível') if isinstance(route, dict) else 'Não disponível'
    route_distance = route.get('dist_km') if isinstance(route, dict) else None
    route_duration = route.get('dur_h') if isinstance(route, dict) else None
    route_gap_text = (fmt_num(access_km, 2) + ' km (reta)') if access_km is not None else 'N/D'
    route_distance_text = (fmt_num(route_distance, 2) + ' km') if route_distance is not None else 'N/D'
    route_duration_text = (fmt_num(route_duration, 2) + ' h') if route_duration is not None else 'N/D'
    route_roundtrip_text = (fmt_num(route_distance * 2, 2) + ' km') if route_distance is not None else 'N/D'
    if route_distance is not None and route_duration and route_duration > 0:
        route_speed_text = fmt_num(route_distance / route_duration, 1) + ' km/h (média implícita da rota)'
    else:
        route_speed_text = 'Não calculada'
    road_counts = osm.get('vias_por_tipo', {}) if isinstance(osm, dict) else {}
    road_labels = {'motorway':'Rodovia principal (motorway)','trunk':'Via arterial (trunk)','primary':'Rodovia principal (primary)',
                   'secondary':'Rodovia secundária','tertiary':'Via terciária','unclassified':'Via não classificada',
                   'residential':'Via local/residencial','service':'Via de serviço','track':'Estrada/trilha (track)',
                   'path':'Caminho/trilha (path)','footway':'Caminho de pedestres','bridleway':'Caminho de uso equestre',
                   'living_street':'Via compartilhada','road':'Via sem classe definida'}
    road_rows = ''.join('<tr><td>{}</td><td class="num">{}</td></tr>'.format(
        esc(road_labels.get(str(k), str(k).replace('_',' ').capitalize())), int(v or 0))
        for k,v in sorted(road_counts.items(), key=lambda kv: (-int(kv[1] or 0), str(kv[0]))) if int(v or 0) > 0)
    if not road_rows:
        road_rows = '<tr><td colspan="2">Nenhum elemento viário retornado ou consulta indisponível no raio analisado.</td></tr>'
    road_data_note = ('Contagem de {} elementos no raio de {} m; classes representam objetos retornados pela consulta Overpass, não extensão linear nem garantia de conexão com a propriedade.'.format(
        int(osm.get('vias_total',0)), int(osm.get('raio_m', C.get('raio_osm_m',5000)))) if isinstance(osm,dict) else
        'Consulta viária indisponível; ausência de resultado não comprova inexistência de vias.')
    snap_text = (fmt_num(snap_distance,1) + ' m entre o ponto consultado e a rede roteável') if snap_distance is not None else 'Não informado'
    search_radius_text = (fmt_num(access_radius,0) + ' m') if access_radius is not None else 'Não informado'
    access_name_text = esc(access_name)
    access_surface_text = esc(access_surface)
    access_type_text = esc(access_type)
    slope_mean = terrain.get('slope_mean_pct') if isinstance(terrain, dict) else None
    slope_max = terrain.get('slope_max_pct') if isinstance(terrain, dict) else None
    relief = terrain.get('relief_m') if isinstance(terrain, dict) else None
    climate_rain = weather.get('history_precip_total_mm') if isinstance(weather, dict) else None
    climate_hum = weather.get('history_humidity_mean_pct') if isinstance(weather, dict) else None
    soil_name = (soil.get('legend') or soil.get('class_symbol') or 'Não identificado') if isinstance(soil, dict) else 'Não consultado'
    complexity_rows = [
        ('Área e perímetro', fmt_num(m.get('area_ha',0),4)+' ha | '+fmt_num(m.get('perim_km',0),3)+' km'),
        ('Configuração geométrica', '{} vértices externos; lado médio {} m; menor lado {} m; índice de forma {}'.format(
            m.get('outer_vertices',0),fmt_num(m.get('mean_seg_m',0)),fmt_num(m.get('min_seg_m',0)),fmt_num(m.get('compactness',0),3))),
        ('Densidade viária mapeada', '{} elemento(s) viário(s) no raio consultado de {} m'.format(
            osm.get('vias_total','N/D') if isinstance(osm,dict) else 'N/D', C.get('raio_osm_m',5000))),
        ('Via mapeada mais próxima', '{} | classe: {} | superfície: {}{}'.format(
            esc(access_name),esc(access_type),esc(access_surface),
            (' | distância reta: '+fmt_num(access_km,2)+' km') if access_km is not None else ' | distância não calculada')),
        ('Rota de referência (acesso físico não confirmado)', (fmt_num(route.get('dist_km'),2)+' km / '+fmt_num(route.get('dur_h'),2)+' h até o destino roteável mapeado; confirmar se corresponde ao acesso físico')
            if isinstance(route,dict) and route.get('dist_km') is not None else 'Não calculada; validar deslocamento por reconhecimento'),
        ('Relevo amostral', ('declividade média '+fmt_num(slope_mean,2)+'%; máxima '+fmt_num(slope_max,2)+'%; amplitude '+fmt_num(relief,1)+' m'
            if slope_mean is not None else 'Dados altimétricos não disponíveis')),
        ('Contexto pedológico', esc(soil_name)),
        ('Contexto climático', ('precipitação histórica recente '+fmt_num(climate_rain,1)+' mm; umidade relativa média '+fmt_num(climate_hum,1)+'%'
            if climate_rain is not None or climate_hum is not None else 'Série climática não disponível'))
    ]
    complexity_rows.extend([
        ('Vegetação', 'Não avaliada por inspeção de campo; consulta remota, se disponível, não comprova porte/densidade no traçado.'),
        ('Insalubridade', 'Não avaliada; requer fonte sanitária pertinente e validação para o período/local.'),
        ('Área média dos lotes', 'Não avaliada; depende de anteprojeto ou cadastro de lotes aplicável.')
    ])
    def _evidence_confidence(label):
        if label == 'Área e perímetro' or label == 'Configuração geométrica': return 'Alta — cálculo da geometria selecionada'
        if label in ('Relevo amostral',): return 'Média — modelo remoto de 90 m e amostragem'
        if label in ('Contexto climático',): return 'Média — reanálise em grade / previsão'
        if label in ('Densidade viária mapeada','Via mapeada mais próxima','Rota de referência (não comprova acesso físico)'):
            return 'Baixa — cobertura OSM e roteamento'
        if label == 'Contexto pedológico': return 'Baixa — consulta cartográfica pontual/amostral'
        return 'Não avaliada — evidência insuficiente'
    complexity_table = '<table class="complexity-table"><tr><th>Dimensão avaliada</th><th>Evidência observada</th><th>Qualidade da evidência</th></tr>{}</table>'.format(
        ''.join('<tr><td><b>{}</b></td><td>{}</td><td>{}</td></tr>'.format(esc(k),v,esc(_evidence_confidence(k))) for k,v in complexity_rows))
    complexity_interpretation = []
    complexity_interpretation.append('A pontuação heurística é uma triagem interna, não é escala oficial nem medida absoluta. Zero significa apenas que as regras atualmente codificadas não acionaram acréscimos; não significa ausência de dificuldade. Critérios sem evidência devem ser classificados como não avaliados.')
    if access_km is not None:
        if access_km >= 5:
            complexity_interpretation.append('A via identificada está a distância significativa do ponto representativo; prever deslocamento a pé ou com veículo apropriado, reconhecimento do traçado e margem de tempo para acesso interno.')
        elif access_km >= 1:
            complexity_interpretation.append('A via mapeada não alcança o ponto representativo; confirmar em campo a existência de ramais, trilhas, porteiras e condições de circulação no trecho final.')
        else:
            complexity_interpretation.append('A via mapeada está próxima do ponto representativo, mas a proximidade cartográfica não comprova acesso autorizado ou trafegável ao imóvel.')
    else:
        complexity_interpretation.append('A ausência de via roteável identificada não significa ausência de acesso físico; realizar reconhecimento prévio com imagens recentes, contatos locais e vistoria.')
    if slope_mean is not None and (slope_mean >= 8 or (slope_max is not None and slope_max >= 20)):
        complexity_interpretation.append('A amostragem altimétrica aponta setores com maior esforço potencial de deslocamento; planejar rotas internas e segurança da equipe.')
    elif slope_mean is not None:
        complexity_interpretation.append('A declividade amostral média é baixa, mas o modelo de 90 m pode suavizar talvegues, barrancos, ravinas e microrelevo.')
    if climate_rain is not None:
        complexity_interpretation.append('A precipitação recente e a umidade do ar devem ser consideradas no cronograma, sobretudo para trafegabilidade de vias não pavimentadas e conservação dos equipamentos.')
    complexity_interpretation_html = ''.join('<li>{}</li>'.format(esc(x)) for x in complexity_interpretation)
    _api_short = []
    for _note in (api_notes or []):
        _txt = str(_note).split(' Max retries exceeded')[0].split(' falha de conexão:')[0]
        _txt = re.sub(r'https?://\S+', '[serviço externo]', _txt)
        if _txt and _txt not in _api_short:
            _api_short.append(_txt[:180])
    api_html = ''.join('<li>{}</li>'.format(esc(x)) for x in _api_short[:6])
    if not api_html:
        api_html = '<li>Consultas externas sem alertas relevantes registrados.</li>'
    pending_actions = []
    if not route or (isinstance(route,dict) and route.get('access_distance_km') is None):
        pending_actions.append('Reconhecer o acesso físico, confirmar porteiras/ramais, trafegabilidade e autorização de passagem; a rota automática não comprova chegada ao imóvel.')
    if not soil or int((soil or {}).get('sample_count',0) or 0) <= 1:
        pending_actions.append('Validar a unidade pedológica por interseção espacial do polígono com a base temática; a consulta pontual não caracteriza toda a propriedade.')
    if not terrain or terrain.get('slope_count',0) < 10:
        pending_actions.append('Confirmar o relevo com MDE de maior resolução ou levantamento de campo antes de decisões que dependam de declividade.')
    if not info.get('area_attribute_ha'):
        pending_actions.append('Conferir a área da geometria com matrícula, certificação SIGEF e demais documentos cadastrais disponíveis.')
    pending_actions.extend(['Conferir matrícula, CCIR, CIB/ITR, confrontantes e correspondência entre descrição registral e geometria.',
        'Validar equipe, produtividade, deslocamentos, rateio da estrutura, diárias, equipamentos, tributos e itens não incluídos antes de fechar a proposta.',
        'Definir os produtos técnicos, método GNSS, materialização de vértices, controle de qualidade e responsabilidades pela submissão/acompanhamento SIGEF.'])
    pending_actions_html='<ol>'+''.join('<li>{}</li>'.format(esc(x)) for x in pending_actions)+'</ol>'
    suggested_field_days = int(budget.get('suggested_days', budget.get('days', 1)))
    adopted_field_days = int(budget.get('days', 1))
    if suggested_field_days > adopted_field_days:
        budget_warning_html = ('<div class="warning"><b>Atenção ao prazo de campo:</b> foram adotados {} dia(s), conforme seleção do usuário. ' +
            'Pela produtividade de referência de {:.2f} km/dia e pelo perímetro de {:.3f} km, o dimensionamento indicativo aponta {} dia(s). ' +
            'O prazo escolhido é mantido no orçamento, mas pode ser insuficiente caso os vértices não estejam materializados, haja vegetação densa, deslocamento interno ou dificuldades de acesso. Recomenda-se validar a viabilidade antes da contratação.</div>').format(
                adopted_field_days, C.get('produtividade_km_dia',5.0), m.get('perim_km',0), suggested_field_days)
    else:
        budget_warning_html = '<div class="note">O prazo produtivo adotado é compatível com a referência paramétrica de produtividade utilizada nesta simulação; confirmar as condições reais de campo.</div>'

    if terrain and terrain.get('sample_count') is not None:
        slope_dist = ', '.join('{}: {} pares ({:.1f}%)'.format(k, v, terrain.get('slope_class_pct', {}).get(k, 0))
                               for k, v in terrain.get('slope_classes', {}).items()) or 'sem pares válidos'
        minp, maxp = terrain.get('min_sample', {}), terrain.get('max_sample', {})
        terrain_section = (
            '<p><b>Fonte e resolução:</b> Copernicus DEM GLO-90 via Open-Meteo Elevation API; resolução nominal de 90 m. '
            '<b>Amostragem:</b> {} pontos válidos; espaçamento da grade de aproximadamente {:.1f} m (E–W) × {:.1f} m (N–S).</p>'
            '<table><tr><th>Indicador altimétrico</th><th>Resultado</th><th>Indicador de declividade</th><th>Resultado</th></tr>'
            '<tr><td>Cota mínima</td><td>{:.1f} m</td><td>Declividade média</td><td>{}</td></tr>'
            '<tr><td>Cota P10</td><td>{:.1f} m</td><td>Declividade mediana</td><td>{}</td></tr>'
            '<tr><td>Cota mediana</td><td>{:.1f} m</td><td>Declividade P90</td><td>{}</td></tr>'
            '<tr><td>Cota média</td><td>{:.1f} m</td><td>Declividade máxima amostral</td><td>{}</td></tr>'
            '<tr><td>Cota P90</td><td>{:.1f} m</td><td>Declividade média em graus</td><td>{}</td></tr>'
            '<tr><td>Cota máxima</td><td>{:.1f} m</td><td>Quantidade de pares analisados</td><td>{}</td></tr>'
            '<tr><td>Amplitude altimétrica</td><td>{:.1f} m</td><td>Desvio-padrão das cotas</td><td>{:.1f} m</td></tr>'
            '</table>'
            '<p><b>Localização das cotas extremas:</b> mínima E={:.2f} m / N={:.2f} m; máxima E={:.2f} m / N={:.2f} m, no CRS {}.</p>'
            '<p><b>Distribuição das classes de declividade entre pares vizinhos:</b> {}.</p>'
            '<div class="note"><b>Leitura técnica:</b> P10 e P90 representam percentis da amostra, úteis para identificar a faixa predominante de cotas sem depender exclusivamente dos extremos. '
            'A amplitude expressa a diferença entre as cotas extremas; o desvio-padrão indica a dispersão altimétrica da amostragem.</div>'
            '<div class="warning">A declividade é estimada por diferenças de cotas entre amostras vizinhas, não por derivação de um raster contínuo. '
            'As proporções das classes referem-se aos pares amostrais e não devem ser interpretadas como percentual comprovado da área do imóvel. '
            'A resolução nominal do DEM e o espaçamento efetivo podem não representar talvegues, encostas curtas, erosões ou microrelevo. '
            'Para projeto executivo, cálculo de volumes, drenagem, curvas de nível ou delimitação de áreas com restrição de declividade, utilizar MDE de maior resolução e validação em campo.</div>'
        ).format(
            terrain['sample_count'], terrain['grid_spacing_x_m'], terrain['grid_spacing_y_m'],
            terrain['elev_min_m'], fmt_num(terrain.get('slope_mean_pct'))+'%' if terrain.get('slope_mean_pct') is not None else 'N/D',
            terrain.get('elev_p10_m', terrain['elev_min_m']),
            fmt_num(terrain.get('slope_median_pct'))+'%' if terrain.get('slope_median_pct') is not None else 'N/D',
            terrain.get('elev_median_m', terrain['elev_mean_m']),
            fmt_num(terrain.get('slope_p90_pct'))+'%' if terrain.get('slope_p90_pct') is not None else 'N/D',
            terrain['elev_mean_m'],
            fmt_num(terrain.get('slope_max_pct'))+'%' if terrain.get('slope_max_pct') is not None else 'N/D',
            terrain.get('elev_p90_m', terrain['elev_max_m']),
            fmt_num(terrain.get('slope_mean_deg'))+'°' if terrain.get('slope_mean_deg') is not None else 'N/D',
            terrain['elev_max_m'], terrain.get('slope_count', 0), terrain['relief_m'],
            terrain.get('elev_std_m', 0), minp.get('x', 0), minp.get('y', 0),
            maxp.get('x', 0), maxp.get('y', 0), esc(m['utm'].authid()), esc(slope_dist))
    else:
        terrain_section = '<p>Consulta de elevação indisponível. Não foi possível estimar altitude ou declividade; a ausência de dados não deve ser interpretada como terreno plano.</p>'
    if terrain and terrain.get('local_dem_stats'):
        ld=terrain['local_dem_stats']
        terrain_section += ('<h3>Verificação complementar com MDE raster do projeto QGIS</h3>'
            '<p><b>Camada:</b> {}. <b>Amostras válidas:</b> {}. <b>Grade amostral:</b> {} × {} pontos; cobertura amostral válida: {:.1f}%.</p>'
            '<table><tr><th>Mínima</th><th>P10</th><th>Mediana</th><th>Média</th><th>P90</th><th>Máxima</th><th>Desvio-padrão</th></tr>'
            '<tr><td>{:.2f} m</td><td>{:.2f} m</td><td>{:.2f} m</td><td>{:.2f} m</td><td>{:.2f} m</td><td>{:.2f} m</td><td>{:.2f} m</td></tr></table>'
            '<div class="note">Estatísticas amostrais extraídas de raster MDE já carregado no projeto. Não equivalem a estatística zonal integral de todos os pixels; a grade é limitada para controlar o tempo de processamento.</div>').format(
                esc(ld['layer']),ld['count'],ld['grid_nx'],ld['grid_ny'],ld['coverage_sample_pct'],
                ld['min_m'],ld['p10_m'],ld['median_m'],ld['mean_m'],ld['p90_m'],ld['max_m'],ld['std_m'])
    # Gráficos de classes de declividade e histograma altimétrico removidos do PDF.

    if weather:
        forecast = weather.get('forecast', [])
        valid_precip = [d.get('precip_mm') for d in forecast if d.get('precip_mm') is not None]
        max_precip = max(valid_precip) if valid_precip else 0
        chart_rows = ''.join(
            '<tr><td>{}</td><td class="num">{}</td><td><div style="background:#E8EEF3;width:100%;height:12px;border-radius:3px;">'
            '<div style="background:#3984B7;width:{}%;height:12px;border-radius:3px;"></div></div></td>'
            '<td class="num">{}</td><td class="num">{}</td><td class="num">{}</td></tr>'.format(
                esc(d.get('date', '')),
                fmt_num(d.get('precip_mm')) if d.get('precip_mm') is not None else '—',
                max(0, min(100, float(d['precip_mm']) / max_precip * 100)) if d.get('precip_mm') is not None and max_precip > 0 else 0,
                fmt_num(d.get('tmin_c'))+'°' if d.get('tmin_c') is not None else '—',
                fmt_num(d.get('tmax_c'))+'°' if d.get('tmax_c') is not None else '—',
                fmt_num(d.get('humidity_mean_pct'))+'%' if d.get('humidity_mean_pct') is not None else '—')
            for d in forecast)
        weather_chart = (
            '<h3>Previsão meteorológica — próximos 7 dias</h3>'
            '<p class="small">Chuva em barras proporcionais; temperaturas mínima e máxima e umidade relativa média por dia.</p>'
            '<table><tr><th>Data</th><th>Chuva (mm)</th><th>Volume relativo</th><th>T mín.</th><th>T máx.</th><th>UR média</th></tr>{}</table>'
        ).format(chart_rows or '<tr><td colspan="6">Sem dados diários válidos.</td></tr>')
        frows = ''.join(
            '<tr><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>'.format(
                esc(d['date']), fmt_num(d['precip_mm']) if d['precip_mm'] is not None else '—',
                fmt_num(d['precip_prob_pct'])+'%' if d['precip_prob_pct'] is not None else '—',
                fmt_num(d['tmin_c'])+' °C' if d['tmin_c'] is not None else '—',
                fmt_num(d['tmax_c'])+' °C' if d['tmax_c'] is not None else '—',
                fmt_num(d.get('humidity_mean_pct'))+'%' if d.get('humidity_mean_pct') is not None else '—',
                fmt_num(d['wind_max_kmh'])+' km/h' if d['wind_max_kmh'] is not None else '—')
            for d in weather['forecast'])
        weather_section = (
            '<p><b>Fonte:</b> Open-Meteo Forecast API e Historical Weather API. '
            '<b>Precipitação histórica acumulada ({} a {}):</b> {} mm; '
            '<b>horas com precipitação:</b> {} h; <b>temperatura média:</b> {} °C.</p>'
            '<p><b>Umidade relativa média histórica:</b> {}%; <b>temperatura máxima média recente:</b> {} °C; <b>mínima média:</b> {} °C; <b>vento máximo médio diário:</b> {} km/h; <b>ET0 acumulada:</b> {} mm.</p>'
            '<table><tr><th>Data</th><th>Precipitação (mm)</th><th>Prob. chuva (%)</th>'
            '<th>T mín. (°C)</th><th>T máx. (°C)</th><th>UR média (%)</th><th>Vento máx. (km/h)</th></tr>{}</table>'
            '{}'
            '<div class="note">A previsão de sete dias é indicativa para planejamento. A reanálise histórica é estimativa de grade, '
            'não observação de estação meteorológica dentro da propriedade. Confirmar condições próximas à data da campanha.</div>'
        ).format(weather['history_start'], weather['history_end'],
                 fmt_num(weather['history_precip_total_mm']) if weather['history_precip_total_mm'] is not None else '—',
                 fmt_num(weather['history_precip_hours']) if weather['history_precip_hours'] is not None else '—',
                 fmt_num(weather['history_temp_mean_c']) if weather['history_temp_mean_c'] is not None else '—',
                 fmt_num(weather.get('history_humidity_mean_pct')) if weather.get('history_humidity_mean_pct') is not None else '—',
                 fmt_num(weather.get('history_temp_max_mean_c')) if weather.get('history_temp_max_mean_c') is not None else '—',
                 fmt_num(weather.get('history_temp_min_mean_c')) if weather.get('history_temp_min_mean_c') is not None else '—',
                 fmt_num(weather.get('history_wind_max_mean_kmh')) if weather.get('history_wind_max_mean_kmh') is not None else '—',
                 fmt_num(weather.get('history_et0_total_mm')) if weather.get('history_et0_total_mm') is not None else '—',
                 frows, weather_chart)

        monthly_data = weather.get('monthly_climatology', [])
        climate_columns = [('month','Mês',lambda x: str(x.get('month',''))),
            ('rain_mean_mm','Chuva média (mm)',lambda x: fmt_num(x.get('rain_mean_mm'))),
            ('tmean_c','T média (°C)',lambda x: fmt_num(x.get('tmean_c'))),
            ('tmax_c','T máx. (°C)',lambda x: fmt_num(x.get('tmax_c'))),
            ('tmin_c','T mín. (°C)',lambda x: fmt_num(x.get('tmin_c'))),
            ('humidity_pct','UR média (%)',lambda x: fmt_num(x.get('humidity_pct'))),
            ('et0_mm_day','ET0 (mm/dia)',lambda x: fmt_num(x.get('et0_mm_day'))),
            ('soil_moisture_0_7','Umidade solo 0–7 cm',lambda x: fmt_num(x.get('soil_moisture_0_7'),3)),
            ('soil_moisture_7_28','Umidade solo 7–28 cm',lambda x: fmt_num(x.get('soil_moisture_7_28'),3))]
        climate_columns = [c for c in climate_columns if c[0]=='month' or any(x.get(c[0]) is not None for x in monthly_data)]
        climate_header_html=''.join('<th>{}</th>'.format(c[1]) for c in climate_columns)
        climate_rows_html=''.join('<tr>{}</tr>'.format(''.join('<td class="num">{}</td>'.format(c[2](x) if c[2](x) not in ('None','') else '—') for c in climate_columns)) for x in monthly_data)
        annual_rows_html=''.join('<tr><td>{}</td><td class="num">{}</td></tr>'.format(x['year'],fmt_num(x['precip_mm'])) for x in weather.get('annual_precipitation',[]))
        monthly_climate = weather.get('monthly_climatology', [])
        max_month_rain = max([float(x.get('rain_mean_mm') or 0) for x in monthly_climate] or [0])
        climate_chart_rows = ''.join(
            '<tr><td>{}</td><td class="num">{}</td><td><div style="background:#E8EEF3;width:100%;height:9px;">'
            '<div style="background:#3984B7;width:{}%;height:9px;"></div></div></td>'
            '<td class="num">{} / {} °C</td><td class="num">{}</td><td><div style="background:#E8EEF3;width:100%;height:9px;">'
            '<div style="background:#3A9B78;width:{}%;height:9px;"></div></div></td></tr>'.format(
                esc(x.get('month','')),
                fmt_num(x.get('rain_mean_mm')) if x.get('rain_mean_mm') is not None else '—',
                max(0, min(100, float(x.get('rain_mean_mm') or 0) / max_month_rain * 100)) if max_month_rain else 0,
                fmt_num(x.get('tmin_c')) if x.get('tmin_c') is not None else '—',
                fmt_num(x.get('tmax_c')) if x.get('tmax_c') is not None else '—',
                fmt_num(x.get('humidity_pct')) if x.get('humidity_pct') is not None else '—',
                max(0, min(100, float(x.get('humidity_pct') or 0))))
            for x in monthly_climate)
        climate_chart = ''  # substituído por gráficos vetoriais QPainter

        _wet = weather.get('wettest_month', {}).get('month', 'N/D') if weather.get('wettest_month') else 'N/D'
        _dry = weather.get('driest_month', {}).get('month', 'N/D') if weather.get('driest_month') else 'N/D'
        _rain_means = [float(x.get('rain_mean_mm')) for x in monthly_data if x.get('rain_mean_mm') is not None]
        _rain_mean = sum(_rain_means) / len(_rain_means) if _rain_means else None
        climate_summary=(
            '<h3>Síntese climática — reanálise de 5 anos ({} a {})</h3>'
            '<p><b>Chuva média mensal:</b> {} mm; <b>mês mais chuvoso:</b> {}; '
            '<b>mês menos chuvoso:</b> {}; <b>dias com chuva inferior a 1 mm:</b> {}%.</p>'
            '<h3>Precipitação anual no período</h3>'
            '<table><tr><th>Ano</th><th>Precipitação acumulada (mm)</th></tr>{}</table>'
            '<p class="small">A síntese substitui o gráfico e a tabela mensal extensa no relatório; a série mensal detalhada permanece na planilha XLSX. '
            'A ET0 e a umidade do solo são estimativas modeladas, não medições in situ.</p>'
        ).format(weather.get('climate_start',''), weather.get('climate_end',''),
                 fmt_num(_rain_mean) if _rain_mean is not None else 'N/D', _wet, _dry,
                 fmt_num(weather.get('dry_day_fraction_pct')) if weather.get('dry_day_fraction_pct') is not None else 'N/D',
                 annual_rows_html or '<tr><td colspan="2">Sem acumulados anuais</td></tr>')
        weather_section += climate_summary
    else:
        weather_section = '<p>Consulta meteorológica indisponível. Não foi possível obter previsão ou histórico recente; verificar boletins oficiais antes da mobilização.</p>'


    if soil:
        soil_labels = [
            ('Unidade / legenda', soil.get('legend') or soil.get('class_symbol')),
            ('Ordem', soil.get('order')), ('Subordem', soil.get('suborder')),
            ('Grande grupo', soil.get('great_group')), ('Subgrupo', soil.get('subgroup')),
            ('Textura', soil.get('texture')), ('Drenagem', soil.get('drainage')),
            ('Relevo', soil.get('relief')), ('Fase de erosao', soil.get('erosion')),
            ('Pedregosidade', soil.get('stoniness')), ('Rochosidade', soil.get('rockiness')),
            ('Saturacao por aluminio', soil.get('aluminium_saturation'))]
        soil_rows_html=''.join('<tr><td>{}</td><td>{}</td></tr>'.format(esc(k),esc(v if v not in (None,'') else 'Nao informado na unidade consultada')) for k,v in soil_labels)
        soil_section=('<p><b>Fonte:</b> {} — escala {}. Consulta pontual/amostral; não constitui cálculo de área por unidade pedológica na totalidade do polígono.</p>'
          '<table><tr><th>Parametro</th><th>Resultado da unidade cartografica dominante</th></tr>{}</table>'
          '<h3>Unidades pedologicas encontradas nas amostras internas</h3>'
          '<table><tr><th>Unidade / legenda</th><th>Pontos</th><th>Frequencia amostral (%)</th><th>Ordem</th><th>Subordem</th><th>Grande grupo</th><th>Textura</th></tr>{}</table>'
          '<p class="small">Pontos consultados: {}. Frequencias expressam somente a composicao da amostra espacial, nao percentuais de area. Com apenas um ponto, a classe representa somente a unidade cartografica naquele local e nao permite afirmar dominancia pedologica em toda a propriedade.</p>'
          '<p class="small">{}</p>').format(esc(soil.get('provider')),esc(soil.get('scale')),soil_rows_html,
            ''.join('<tr><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>'.format(
                esc(x.get('mapping_unit')),x.get('sample_count'),fmt_num(x.get('sample_fraction_pct')),
                esc(x.get('order')),esc(x.get('suborder')),esc(x.get('great_group')),esc(x.get('texture')))
                for x in soil.get('classes',[])),
            soil.get('sample_count',1),esc(soil.get('method_note')))
    else:
        soil_section=('<p><b>Resultado desta execução:</b> não foi obtida unidade pedológica com atributos válidos para caracterizar o polígono.</p>'
            '<div class="pedology-guidance"><b>Interpretação e providências:</b><ul>'
            '<li>Não é tecnicamente adequado atribuir ordem, subordem, textura, drenagem ou suscetibilidade à erosão sem interseção espacial válida.</li>'
            '<li>Consultar a base pedológica oficial disponível para o Maranhão e conferir escala, legenda, data e sistema de referência.</li>'
            '<li>Quando houver camada vetorial, calcular a área e a proporção de cada unidade efetivamente interceptada pelo imóvel.</li>'
            '<li>Para planejamento de campo, observar em reconhecimento local drenagem, encharcamento, consistência superficial, erosão, afloramentos e trafegabilidade; esses aspectos não são inferidos nesta execução.</li>'
            '</ul></div><p class="small"><b>Limitação:</b> ausência de atributos retornados não significa ausência de solos mapeados nem permite concluir que o terreno seja homogêneo.</p>')
    if soil and soil.get('project_spatial_overlay'):
        for overlay in soil['project_spatial_overlay']:
            overlay_rows=''.join('<tr><td>{}</td><td class="num">{}</td><td class="num">{}</td></tr>'.format(
                esc(item['classe']),fmt_num(item['area_ha'],4),fmt_num(item['percentual'],2)+'%') for item in overlay['classes'])
            soil_section += ('<h3>Interseção espacial com camada pedológica do projeto</h3>'
                '<p><b>Camada:</b> {}. <b>Área total interceptada:</b> {} ha. <b>Atributo de classe:</b> {}.</p>'
                '<table><tr><th>Unidade / classe</th><th>Área de interseção (ha)</th><th>Participação na interseção</th></tr>{}</table>'
                '<div class="note">Resultado calculado por interseção geométrica com camada vetorial já carregada no projeto QGIS e áreas em EPSG:6933. Conferir escala, legenda, associações pedológicas e metadados da camada.</div>').format(
                    esc(overlay['layer']),fmt_num(overlay['area_ha'],4),esc(overlay.get('class_field') or 'não identificado'),overlay_rows)

    nearby_vtn_rows_html = ''
    if vtn and vtn.get('nearby'):
        matched_norm = {normalize_name(x['municipality']) for x in vtn.get('matched_rows',[])}
        for item in vtn['nearby'].get('nearby_municipalities',[]):
            has_vtn = normalize_name(item['municipality']) in matched_norm
            nearby_vtn_rows_html += '<tr><td>{}</td><td class="num">{}</td><td>{}</td></tr>'.format(
                esc(item['municipality']),
                fmt_num(item.get('distance_km')) if item.get('distance_km') is not None else '—',
                'Consta na tabela VTN' if has_vtn else 'Sem declaracao localizada na tabela consultada')
    if vtn and vtn.get('matched_rows'):
        vtn_rows_html=''
        categories = vtn.get('categories') or ['Lavoura aptidao boa','Lavoura aptidao regular',
            'Lavoura aptidao restrita','Pastagem plantada','Silvicultura ou pastagem natural',
            'Preservacao da fauna e flora']
        for row in vtn['matched_rows']:
            vals=row.get('values') or [None]*6
            near=next((x for x in (vtn.get('nearby') or {}).get('nearby_municipalities',[])
                       if normalize_name(x['municipality'])==normalize_name(row['municipality'])),{})
            dist_txt=fmt_num(near.get('distance_km')) if near.get('distance_km') is not None else '—'
            for category,value in zip(categories,vals):
                vtn_rows_html += '<tr><td>{}</td><td class="num">{}</td><td>{}</td><td class="num">{}</td></tr>'.format(
                    esc(row['municipality']),dist_txt,esc(category),money(value) if value is not None else 's/informacao')
        vtn_section=('<p><b>Fonte:</b> Receita Federal, tabela oficial VTN do exercicio {}. Valores fiscais informados por municipio, em R$/ha, separados por seis classes de aptidao/uso.</p>'
          '<table><tr><th>Municipio</th><th>Dist. (km)</th><th>Classificacao de uso/aptidao</th><th>VTN (R$/ha)</th></tr>{}</table>'
          '<p class="small">A distancia e aproximada a partir do ponto representativo e da localizacao administrativa mapeada. VTN fiscal nao equivale a preco de mercado, valor de transacao, valor de avaliacao ou valor individual do imovel. Se houver apenas um municipio com declaracao disponivel, a referencia e municipal isolada e nao constitui comparacao regional conclusiva. Municipios sem declaracao nao recebem valor imputado.</p>'
          '<h3>Municipios identificados no entorno</h3><table><tr><th>Municipio</th><th>Distancia aproximada (km)</th><th>Situacao na tabela VTN</th></tr>{}</table>').format(vtn.get('year'),vtn_rows_html,nearby_vtn_rows_html)
    else:
        vtn_section=('<p>A tabela oficial VTN {} nao foi interpretada nesta execucao. {}</p>'
          '<p class="small">Nao foram estimados valores para municipios sem dado oficial; nao usar media regional como se fosse declaracao municipal.</p>'
          '<h3>Municipios identificados no entorno</h3><table><tr><th>Municipio</th><th>Distancia aproximada (km)</th><th>Situacao na tabela VTN</th></tr>{}</table>').format(
              vtn.get('year',2026) if vtn else 2026,
              esc(vtn.get('note','Consulta indisponivel') if vtn else 'Consulta nao realizada'),
              nearby_vtn_rows_html or '<tr><td colspan="3">Nao foi possivel identificar municipios vizinhos.</td></tr>')

    vertex_rows = ''.join(
        '<tr><td>{}</td><td>{}</td><td class="num">{}</td><td class="num">{}</td><td class="num">{}</td><td>{}</td><td>{}</td><td>{}</td></tr>'.format(
            r['vertice'], r['proximo'], fmt_num(r['x'], 3), fmt_num(r['y'], 3),
            fmt_num(r['dist_m'], 3), esc(r['az_dms']), esc(r['rumo']), esc(r['anel']))
        for r in m['vertex_rows']
    )

    # Croqui técnico em página própria: geometria centralizada e quadro de identificação.
    sketch_img = QImage(1400, 900, QImage.Format_ARGB32)
    sketch_img.fill(QColor('#FFFFFF'))
    painter = QPainter(sketch_img)
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.setPen(QPen(QColor('#52677A'), 2))
    painter.drawRect(12, 12, 1376, 876)
    painter.setPen(QColor('#17365D'))
    painter.setFont(QFont('Arial', 22, QFont.Bold))
    painter.drawText(42, 52, 'CROQUI TÉCNICO DA POLIGONAL')
    painter.setPen(QColor('#465565'))
    painter.setFont(QFont('Arial', 13))
    painter.drawText(42, 80, 'Imóvel: {}  |  FID: {}  |  Camada: {}'.format(info.get('name',''), info.get('fid',''), info.get('layer','')))
    # Quadro técnico superior: sistema de referência e dimensões.
    painter.setPen(QPen(QColor('#CAD4DE'), 1))
    painter.setBrush(QColor('#F3F6F9'))
    painter.drawRoundedRect(40, 98, 1320, 82, 5, 5)
    painter.setPen(QColor('#263445'))
    painter.setFont(QFont('Arial', 12, QFont.Bold))
    painter.drawText(58, 126, 'ÁREA: {} ha'.format(fmt_num(m['area_ha'],3)))
    painter.drawText(340, 126, 'PERÍMETRO: {} km'.format(fmt_num(m['perim_km'],3)))
    painter.drawText(650, 126, 'VÉRTICES: {}'.format(m['vertices_total']))
    painter.drawText(900, 126, 'CRS: {}'.format(m['utm'].authid()))
    painter.setFont(QFont('Arial', 10))
    painter.drawText(58, 155, 'Sistema projetado UTM | Coordenadas em metros | Representação esquemática, sem valor de demarcação')
    bbox_sk = m['geom_utm'].boundingBox()
    sx = max(bbox_sk.width(), 1.0); sy = max(bbox_sk.height(), 1.0)
    # Margens iguais no quadro de desenho mantêm a poligonal visualmente centralizada.
    plot_left, plot_top, plot_w, plot_h = 130.0, 220.0, 1140.0, 540.0
    scale_sk = min((plot_w*0.82)/sx, (plot_h*0.82)/sy)
    draw_w, draw_h = sx*scale_sk, sy*scale_sk
    ox = plot_left + (plot_w-draw_w)/2.0
    oy = plot_top + (plot_h-draw_h)/2.0
    painter.setPen(QPen(QColor('#D6DEE6'), 1))
    painter.setBrush(QColor('#FFFFFF'))
    painter.drawRect(int(plot_left), int(plot_top), int(plot_w), int(plot_h))
    # Grade UTM esquemática em coordenadas do CRS projetado do imóvel.
    painter.save()
    painter.setClipRect(int(plot_left+1), int(plot_top+1), int(plot_w-2), int(plot_h-2))
    painter.setPen(QPen(QColor('#E5EBF0'), 1, Qt.DotLine))
    for gi in range(1,5):
        gx=plot_left+plot_w*gi/5.0; gy=plot_top+plot_h*gi/5.0
        painter.drawLine(int(gx),int(plot_top),int(gx),int(plot_top+plot_h))
        painter.drawLine(int(plot_left),int(gy),int(plot_left+plot_w),int(gy))
    painter.restore()
    painter.setPen(QColor('#647586')); painter.setFont(QFont('Arial',8))
    for gi in range(6):
        gx=plot_left+plot_w*gi/5.0
        east=bbox_sk.xMinimum()+sx*gi/5.0
        painter.drawText(int(gx-34),int(plot_top+plot_h+17),'{:.0f}'.format(east))
    for gi in range(6):
        gy=plot_top+plot_h-plot_h*gi/5.0
        north=bbox_sk.yMinimum()+sy*gi/5.0
        painter.drawText(int(plot_left-78),int(gy+4),'{:.0f}'.format(north))
    for part, ring_type, ring_pts in m['rings']:
        qpoly = QPolygonF()
        for pt in ring_pts:
            qpoly.append(QPointF(ox + (pt.x()-bbox_sk.xMinimum())*scale_sk,
                                 plot_top + plot_h - ((pt.y()-bbox_sk.yMinimum())*scale_sk + (plot_h-draw_h)/2.0)))
        if ring_type == 'Externo':
            painter.setPen(QPen(QColor('#9B3D24'), 4))
            painter.setBrush(QBrush(QColor(244, 184, 83, 115)))
        else:
            painter.setPen(QPen(QColor('#9B3D24'), 3, Qt.DashLine))
            painter.setBrush(QBrush(QColor(255, 255, 255, 255)))
        painter.save(); painter.setClipRect(int(plot_left+2), int(plot_top+2), int(plot_w-4), int(plot_h-4)); painter.drawPolygon(qpoly); painter.restore()
    # Norte gráfico discreto.
    painter.setPen(QPen(QColor('#17365D'), 3))
    painter.drawLine(1320, 240, 1320, 300)
    painter.drawLine(1320, 240, 1308, 257)
    painter.drawLine(1320, 240, 1332, 257)
    painter.setFont(QFont('Arial', 14, QFont.Bold))
    painter.drawText(1309, 225, 'N')
    painter.setPen(QPen(QColor('#52677A'), 1))
    painter.drawLine(40, 810, 1360, 810)
    painter.setFont(QFont('Arial', 10))
    painter.setPen(QColor('#263445'))
    painter.drawText(42, 834, 'CRS de cálculo: {}  |  Área: {} ha  |  Perímetro: {} km'.format(m['utm'].authid(), fmt_num(m['area_ha'],3), fmt_num(m['perim_km'],3)))
    # Escala gráfica em metros, calculada com a escala de desenho do croqui.
    scale_ground=max(1.0, min(1000.0, (220.0/max(scale_sk,0.0001))//10*10))
    scale_px=max(25.0,min(220.0,scale_ground*scale_sk))
    painter.setPen(QPen(QColor('#263445'),3)); painter.drawLine(980,835,int(980+scale_px),835)
    painter.drawLine(980,828,980,842); painter.drawLine(int(980+scale_px),828,int(980+scale_px),842)
    painter.setFont(QFont('Arial',9,QFont.Bold)); painter.drawText(980,824,'0'); painter.drawText(int(980+scale_px-48),824,'{} m'.format(int(scale_ground)))
    painter.setPen(QColor('#52677A')); painter.setFont(QFont('Arial',9))
    painter.drawText(42, 858, 'Grade UTM em metros | Norte para cima | Poligonal em destaque; anéis internos tracejados.')
    painter.drawText(800, 858, 'Croqui ilustrativo; validar datum, fuso, limites e vértices em campo.')
    painter.end()
    # QUrl ja esta importado no escopo global; evita sombreamento local desnecessario.
    sketch_url = QUrl('croqui_poligonal.png')
    doc.addResource(QTextDocument.ImageResource, sketch_url, sketch_img)
    # Croqui em página exclusiva, com dimensões explícitas para evitar miniaturização.
    sketch_html = (
        '<div style="page-break-before: always; page-break-inside: avoid; width:100%; text-align:center; margin:0 auto;">'
        '<h2 style="font-size: 13pt; margin: 2px 0 4px 0;">CROQUI DA POLIGONAL ANALISADA</h2>'
        '<p style="font-size: 8pt; color: #5B6875; margin:2px 0 4px 0;">Representação esquemática em planta, com proporção preservada. '
        'Norte para cima; anéis internos representados quando existentes.</p>'
        '<p style="text-align: center; margin: 2px auto 3px auto;">'
        '<img src="croqui_poligonal.png" width="470" height="285" style="display:block; margin:0 auto; max-width:100%; max-height:285px; height:auto;" /></p>'
        '<p style="font-size: 7pt; color: #66727E; margin:2px 0 0 0;">Croqui ilustrativo; não substitui planta cartográfica, '
        'memorial descritivo ou levantamento de campo.</p></div>'
    )
    bdg_rows = ''
    if bdg and bdg.get('stations'):
        for st in bdg['stations'][:8]:
            bdg_rows += '<tr><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>'.format(
                esc(st.get('code','—')), esc(st.get('type','—')), esc(st.get('name','—')),
                esc(st.get('municipality','—'))+' / '+esc(st.get('uf','—')),
                fmt_num(st['latitude'], 6) if st.get('latitude') is not None else '—',
                fmt_num(st['longitude'], 6) if st.get('longitude') is not None else '—',
                (fmt_num(st['distance_km'], 2)+' km') if st.get('distance_km') is not None else 'Não calculável')
    else:
        bdg_rows = '<tr><td colspan="7">Nenhuma estação retornada pela API no raio consultado ou serviço indisponível.</td></tr>'
    bdg_with_distance = sum(1 for st in ((bdg or {}).get('stations') or []) if st.get('distance_km') is not None)
    if bdg and bdg.get('stations') and bdg_with_distance == 0:
        bdg_rows += '<tr><td colspan="7">A API retornou identificadores, mas não forneceu coordenadas suficientes para calcular distâncias. Consultar as fichas individuais no BDG antes de definir estação de apoio.</td></tr>'
    incra_rows = ''
    if incra_hits:
        for hit in incra_hits[:20]:
            attrs = hit.get('attributes') or {}
            # Relatório sintético: exibir atributos cadastrais de maior valor interpretativo.
            # A lista integral permanece nas camadas de origem; evita células de centenas de palavras.
            preferred = ('nome_area', 'detentor_nome', 'status', 'situacao_informada',
                         'codigo_imovel', 'registro_matricula', 'area_hectares', 'parcela_codigo')
            selected = [(k, attrs.get(k)) for k in preferred if attrs.get(k) not in (None, '')]
            if not selected:
                selected = list((k, v) for k, v in attrs.items() if v not in (None, ''))[:4]
            attr_txt = '<br>'.join('<b>{}</b>: {}'.format(esc(k), esc(str(v)[:90])) for k,v in selected[:5])
            incra_rows += ('<tr><td>{} / FID {}</td><td>{} ha</td><td>{} ha / {} ha</td><td>{}% / {}%</td><td>{} ha</td><td>{} m</td><td>{}</td></tr>').format(
                esc(hit['layer']), esc(hit['fid']), fmt_num(hit['intersection_ha'], 4),
                fmt_num(hit.get('selected_area_ha'),4), fmt_num(hit.get('feature_area_ha'),4),
                fmt_num(hit.get('selected_overlap_pct',0),2), fmt_num(hit.get('feature_overlap_pct',0),2),
                fmt_num(hit.get('symmetric_difference_ha',0),4),
                fmt_num(hit.get('hausdorff_m'),2) if hit.get('hausdorff_m') is not None else 'N/D',
                attr_txt or 'Sem atributos identificadores')
    else:
        incra_rows = '<tr><td colspan="7">Nenhum registro candidato encontrado nas extensões espaciais consultadas das camadas INCRA/SIGEF/SNCI carregadas no projeto QGIS. Isso não comprova inexistência de cadastro.</td></tr>'
    incra_section = (
        '<h3>10.1 Cruzamento e auditoria geométrica com bases locais INCRA / SIGEF / SNCI</h3>'
        '<p>Foi realizada verificação espacial nas camadas com identificação SIGEF, SNCI ou INCRA já carregadas no projeto QGIS. Para cada feição candidata na extensão da geometria selecionada, as áreas são calculadas em projeção equivalente métrica (EPSG:6933), com interseção, percentual de cobertura da geometria selecionada e da feição cadastral, diferença simétrica e distância de Hausdorff. As áreas deste quadro são calculadas em EPSG:6933; diferenças em relação à área UTM da seção 2 podem decorrer da projeção e devem ser avaliadas com o mesmo CRS antes de concluir divergência geométrica.</p>'
        '<table class="institution-table"><tr><th>Camada / FID</th><th>Interseção</th><th>Área selecionada / base</th><th>Sobreposição (% selecionada / base)</th><th>Diferença simétrica</th><th>Hausdorff</th><th>Atributos disponíveis</th></tr>{}</table>'
        '<p><b>Interpretação:</b> interseção zero com diferença simétrica positiva indica que as geometrias não coincidem integralmente, ainda que compartilhem atributos ou identificadores. A distância de Hausdorff mede afastamento entre contornos, não substitui análise registral nem define, isoladamente, erro de posicionamento. A busca automática considera candidatos cuja extensão espacial intercepta a caixa envolvente da geometria selecionada; feições deslocadas para fora dessa extensão podem não ser listadas.</p>'
        '<p>O resultado não comprova domínio, titularidade, situação registral ou certificação válida. Para confirmação oficial, consultar o Acervo Fundiário e a Pesquisa Pública do SIGEF. A consulta automatizada limita-se às camadas locais carregadas no projeto QGIS; esta versão não realiza consultas remotas autenticadas.</p>'
        '<p><b>Links oficiais:</b> <a href="https://sigef.incra.gov.br/">Acervo Fundiário</a> | <a href="https://www.gov.br/conecta/catalogo/apis/sigef-geo">API SIGEF-GEO</a> | <a href="https://www.gov.br/conecta/catalogo/apis/sncr-sistema-nacional-de-cadastro-rural">API SNCR</a></p>'
    ).format(incra_rows)
    incra_section += (
        '<h3>10.2 Limites das consultas cadastrais remotas</h3>'
        + _official_fundiary_html(official_fundiary)
    )
    hotel_items = (hotels or {}).get('items', []) if isinstance(hotels, dict) else []
    if hotel_items:
        hotel_rows = ''.join(
            '<tr><td>{}</td><td>{}</td><td class="num">{} km</td><td>{}</td><td>{}</td></tr>'.format(
                esc(h.get('name')), esc(h.get('tourism')), fmt_num(h.get('distance_km', 0), 2),
                esc(' — '.join(x for x in [h.get('street'), h.get('housenumber'), h.get('suburb'), h.get('city')] if x) or 'Endereço não cadastrado'),
                esc(h.get('phone') or 'Não informado')) for h in hotel_items)
        lodging_section = ('<h3>4.4 Hospedagens identificadas no entorno</h3>'
            '<p>Busca automática em raio de {} km a partir do ponto representativo do imóvel. Resultados ordenados por distância geodésica em linha reta; não representam distância rodoviária, disponibilidade, tarifa ou recomendação comercial.</p>'
            '<table><tr><th>Estabelecimento</th><th>Categoria OSM</th><th>Distância</th><th>Endereço cadastrado</th><th>Telefone</th></tr>{}</table>'
            '<p class="small">Fonte: OpenStreetMap / Overpass API. Consulta: {}. Confirmar diretamente endereço, funcionamento, tarifa, vagas e condições de acesso antes da mobilização.</p>').format(
                fmt_num((hotels or {}).get('radius_m', 0)/1000.0, 0), hotel_rows, esc((hotels or {}).get('queried_at', 'não registrado')))
    else:
        _hotel_status = (hotels or {}).get('status') if isinstance(hotels, dict) else None
        _hotel_radius = fmt_num((hotels or {}).get('radius_m', 50000) / 1000.0, 0) if isinstance(hotels, dict) else '50'
        if _hotel_status == 'error':
            _hotel_message = 'A consulta aos serviços de hospedagem não foi concluída por indisponibilidade ou erro de resposta. Não é possível afirmar que não existam estabelecimentos na região.'
        else:
            _hotel_message = 'Nenhum estabelecimento com coordenadas válidas foi localizado na base OpenStreetMap no raio consultado. Isso não comprova inexistência de hotéis ou pousadas.'
        lodging_section = ('<h3>4.4 Hospedagens identificadas no entorno</h3>'
            '<div class="warning">{} Raio pesquisado: {} km. Confirmar por pesquisa local o funcionamento, tarifa, vagas e condições de acesso antes de definir pernoite.</div>'
            '<p class="small">Fonte: OpenStreetMap / Overpass API. Os resultados dependem do cadastro colaborativo e da disponibilidade dos servidores.</p>').format(_hotel_message, _hotel_radius)

    # Seções auxiliares só aparecem quando há dados efetivamente retornados.
    _stations = (bdg or {}).get('stations') or []
    if _stations:
        bdg_section_html = (
            '<h2 class="section-heading" id="sec5">5. ESTAÇÕES GEODÉSICAS DO IBGE</h2>'
            '<p>Estações encontradas no raio final de {} km; {} registro(s), ordenados pela distância.</p>'
            '<table><tr><th>Código</th><th>Tipo</th><th>Estação</th><th>Município/UF</th><th>Distância</th></tr>{}</table>'
            '<p class="small">Confirmar ficha, situação operacional e adequação ao método GNSS antes do uso.</p>'
        ).format(bdg.get('radius_km',50), len(_stations), ''.join(
            '<tr><td>{}</td><td>{}</td><td>{}</td><td>{}/{}</td><td>{} km</td></tr>'.format(
                esc(st.get('code','—')), esc(st.get('type','—')), esc(st.get('name','—')),
                esc(st.get('municipality','—')), esc(st.get('uf','—')),
                fmt_num(st.get('distance_km'),2) if st.get('distance_km') is not None else 'N/D')
            for st in _stations[:10]))
    else:
        bdg_section_html = ('<h2 class="section-heading" id="sec5">5. ESTAÇÕES GEODÉSICAS DO IBGE</h2>'
            '<p>Não foram retornadas estações geodésicas com coordenadas válidas no raio consultado nesta execução.</p>'
            '<div class="note"><b>Procedimento recomendado:</b> consultar o Banco de Dados Geodésicos do IBGE, verificar código, tipo, situação, coordenadas, marco físico e ficha descritiva. Selecionar estação compatível com o método de posicionamento e avaliar distância, visibilidade, estabilidade e condições de acesso. A ausência de resultado nesta consulta não comprova inexistência de estações na região.</div>')
    # Remover linhas pedológicas sem atributos válidos: não imprimir tabelas preenchidas por "não informado".
    if soil:
        _soil_known = [x for x in soil_labels if x[1] not in (None, '')]
        if not _soil_known and not soil.get('project_spatial_overlay'):
            soil_section = ('<p><b>Resultado da consulta:</b> o serviço/base consultado não retornou atributos pedológicos válidos para a geometria analisada.</p>'
                '<div class="pedology-guidance"><b>Dados que precisam ser confirmados em fonte cartográfica:</b><ul>'
                '<li>unidade de mapeamento e legenda pedológica efetivamente interceptadas pelo polígono;</li>'
                '<li>ordem, subordem, grande grupo e subgrupo, quando disponíveis na escala da base;</li>'
                '<li>textura, drenagem, relevo, pedregosidade e rochosidade, somente quando descritos pela fonte;</li>'
                '<li>área e percentual de cada unidade dentro do imóvel, calculados por interseção espacial.</li>'
                '</ul></div><p class="small">Não foram atribuídas classes por aproximação. A indisponibilidade ou ausência de atributos não comprova inexistência de unidades pedológicas nem homogeneidade do solo.</p>')
        elif _soil_known and not soil.get('project_spatial_overlay'):
            soil_section = ('<p><b>Fonte:</b> {} — escala {}.</p><table><tr><th>Indicador</th><th>Resultado</th></tr>{}</table>'
                .format(esc(soil.get('provider')), esc(soil.get('scale')),
                ''.join('<tr><td>{}</td><td>{}</td></tr>'.format(esc(k),esc(v)) for k,v in _soil_known)))
    # Síntese altimétrica curta; sem gráficos secundários no PDF.
    if terrain and terrain.get('sample_count'):
        terrain_section = ('<p><b>Fonte:</b> Copernicus DEM GLO-90 (resolução nominal de 90 m); amostragem com {} pontos válidos. '
            'Os resultados descrevem o relevo regional na escala do modelo, não substituindo MDE de alta resolução.</p>'
            '<table class="terrain-metrics"><tr><th>Cota mínima</th><th>Cota média</th><th>Cota máxima</th><th>Amplitude</th><th>Declividade média</th></tr>'
            '<tr><td>{} m</td><td>{} m</td><td>{} m</td><td>{} m</td><td>{}%</td></tr></table>'
            '<table><tr><th>Indicador complementar</th><th>Resultado</th><th>Interpretação</th></tr>'
            '<tr><td>Desvio-padrão altimétrico</td><td>{} m</td><td>Dispersão das cotas amostradas em torno da média.</td></tr>'
            '<tr><td>Declividade máxima amostral</td><td>{}%</td><td>Maior valor estimado entre as amostras válidas.</td></tr>'
            '<tr><td>Declividade mediana</td><td>{}%</td><td>Valor central da distribuição amostral, quando calculado.</td></tr>'
            '<tr><td>Declividade P90</td><td>{}%</td><td>90% dos valores amostrados não ultrapassam este patamar.</td></tr></table>'
            '<div class="note"><b>Leitura geomorfológica:</b> a amplitude e a dispersão altimétrica ajudam a reconhecer o gradiente geral do terreno. '
            'A declividade média isolada não revela rupturas locais, talvegues, ravinas ou rampas curtas.</div>'
            '<div class="warning"><b>Aplicação operacional:</b> usar os dados como triagem para planejar deslocamentos e reconhecimento. '
            'Antes de definir acessos, locar marcos ou projetar drenagem, conferir o relevo em campo e, quando necessário, utilizar MDE de maior resolução. '
            'A amostragem não permite calcular a porcentagem da área em cada classe de declividade.</div>').format(
                terrain.get('sample_count'), fmt_num(terrain.get('elev_min_m'),1),
                fmt_num(terrain.get('elev_mean_m'),1), fmt_num(terrain.get('elev_max_m'),1),
                fmt_num(terrain.get('relief_m'),1), fmt_num(terrain.get('slope_mean_pct'),2),
                fmt_num(terrain.get('elev_std_m'),1) if terrain.get('elev_std_m') is not None else 'N/D',
                fmt_num(terrain.get('slope_max_pct'),2) if terrain.get('slope_max_pct') is not None else 'N/D',
                fmt_num(terrain.get('slope_median_pct'),2) if terrain.get('slope_median_pct') is not None else 'N/D',
                fmt_num(terrain.get('slope_p90_pct'),2) if terrain.get('slope_p90_pct') is not None else 'N/D')
    # Clima: manter somente resumo histórico e previsão útil; suprimir tabelas mensais sem dados.
    if weather:
        _forecast = weather.get('forecast') or []
        _forecast_rows = ''.join('<tr><td>{}</td><td>{}</td><td>{}°–{}°</td></tr>'.format(
            esc(x.get('date','')), fmt_num(x.get('precip_mm'),1) if x.get('precip_mm') is not None else '—',
            fmt_num(x.get('tmin_c'),1) if x.get('tmin_c') is not None else '—',
            fmt_num(x.get('tmax_c'),1) if x.get('tmax_c') is not None else '—') for x in _forecast)
        weather_section = ('<p><b>Histórico:</b> precipitação acumulada {} mm; temperatura média {} °C; umidade média {}% ({} a {}).</p>'
            '<h3>Previsão resumida</h3><table><tr><th>Data</th><th>Chuva (mm)</th><th>Temperatura mínima/máxima</th></tr>{}</table>'
            '<p class="small">Tabela com {} dia(s) retornado(s); os indicadores do painel consideram exatamente esse mesmo período. Dados meteorológicos em grade/modelo; confirmar previsão perto da mobilização.</p>').format(
                fmt_num(weather.get('history_precip_total_mm'),1) if weather.get('history_precip_total_mm') is not None else 'N/D',
                fmt_num(weather.get('history_temp_mean_c'),1) if weather.get('history_temp_mean_c') is not None else 'N/D',
                fmt_num(weather.get('history_humidity_mean_pct'),1) if weather.get('history_humidity_mean_pct') is not None else 'N/D',
                esc(weather.get('history_start','')), esc(weather.get('history_end','')), _forecast_rows or '<tr><td colspan="3">Sem previsão válida.</td></tr>',
                len(_forecast))
        _rain_values = [float(x.get('precip_mm')) for x in _forecast if x.get('precip_mm') is not None]
        _temp_max_values = [float(x.get('tmax_c')) for x in _forecast if x.get('tmax_c') is not None]
        _temp_min_values = [float(x.get('tmin_c')) for x in _forecast if x.get('tmin_c') is not None]
        _forecast_rain_sum = sum(_rain_values) if _rain_values else None
        _wet_forecast_day = max(_forecast, key=lambda x: float(x.get('precip_mm') or 0)) if _rain_values else None
        weather_section += (
            '<table class="climate-kpis"><tr>'
            '<td><b>{} mm</b><span>CHUVA PREVISTA NO PERÍODO</span></td>'
            '<td><b>{} °C</b><span>MÁXIMA MAIS ELEVADA</span></td>'
            '<td><b>{} °C</b><span>MÍNIMA MAIS BAIXA</span></td>'
            '<td><b>{}</b><span>DIAS NA PREVISÃO DISPONÍVEL</span></td></tr></table>'
            '<p><b>Maior precipitação diária prevista:</b> {} mm em {}.</p>'
            '<div class="field-plan"><b>Planejamento de campo — recomendações condicionais</b><ul>'
            '<li>Reconsultar a previsão entre 24 e 48 horas antes da mobilização; modelos em grade podem divergir das condições observadas no imóvel.</li>'
            '<li>Em dias com chuva prevista, priorizar atividades de gabinete, conferência documental e preparação de equipamentos; reavaliar deslocamentos por estradas não pavimentadas.</li>'
            '<li>Programar atividades externas nas horas de menor desconforto térmico, prever água, proteção solar, comunicação e pausas da equipe.</li>'
            '<li>Antes de iniciar, confirmar condições de acesso, drenagem superficial, pontos de alagamento e segurança para operação GNSS.</li>'
            '</ul></div>'
            '<p class="small">As recomendações são orientações de planejamento, não previsão de condição dentro da propriedade. Não foram inferidas interdições, risco de alagamento ou impossibilidade de acesso.</p>'
        ).format(
            fmt_num(_forecast_rain_sum,1) if _forecast_rain_sum is not None else 'N/D',
            fmt_num(max(_temp_max_values),1) if _temp_max_values else 'N/D',
            fmt_num(min(_temp_min_values),1) if _temp_min_values else 'N/D',
            len(_forecast),
            fmt_num(_wet_forecast_day.get('precip_mm'),1) if _wet_forecast_day else 'N/D',
            esc(_wet_forecast_day.get('date','')) if _wet_forecast_day else 'N/D')
    # Evita páginas separadas para gráficos de área, clima, altimetria e declividade.
    area_chart_html = ''
    climate_vector_chart = ''
    annual_chart = ''
    slope_chart = ''
    elevation_hist_chart = ''

    body = '''<html><head><meta charset="utf-8"><style>
    body {{ font-family:Arial; color:#263445; font-size:9.3pt; line-height:1.48; }}
    a {{ color:#1769AA; text-decoration:underline; }}
    .page-break {{ page-break-after:always; }}
    .cover-page {{ min-height:0; display:block; border:1px solid #CBD5DF; }}
    .cover-band {{ background:#17365D; color:#FFFFFF; padding:14px 18px; font-size:9pt; letter-spacing:1px; }}
    .cover-main {{ padding:24px 24px 18px 24px; }}
    .cover-kicker {{ color:#6C8298; font-size:11pt; letter-spacing:2px; font-weight:bold; }}
    .cover-main h1 {{ font-size:25pt; line-height:1.15; margin:12px 0; }}
    .cover-sub {{ color:#52677A; font-size:10pt; letter-spacing:1px; }}
    .cover-rule {{ border-top:3px solid #D5A64A; margin:24px 0; }}
    .cover-main h2 {{ border:0; font-size:19pt; margin:0 0 8px 0; }}
    .cover-kpis {{ margin-top:24px; }}
    .cover-kpis td {{ background:#F0F5F9; border:1px solid #DCE5EC; text-align:center; vertical-align:middle; padding:10px 5px; }}
    .cover-kpis b {{ color:#17365D; font-size:13pt; font-weight:bold; }}
    .cover-kpis p {{ text-align:center; margin:2px 0; color:#657789; font-size:7pt; }}
    .cover-meta {{ margin-top:18px; color:#52677A; line-height:1.55; }}
    .cover-footer {{ margin:20px 24px; border-top:1px solid #CBD5DF; padding-top:8px; color:#68798A; font-size:8pt; }}
    .toc {{ font-size:11pt; line-height:1.8; padding-left:25px; }}
    .toc a {{ color:#17365D; text-decoration:none; }}
    h1 {{ color:#17365D; font-size:18pt; margin:0 0 4px 0; }}
    h2 {{ color:#17365D; font-size:12pt; margin:18px 0 7px 0; padding-bottom:4px; border-bottom:2px solid #A9C3D8; }}
    img {{ max-width:100%; height:auto; }}
    table {{ border-collapse:collapse; width:100%; font-size:7.4pt; margin:6px 0 8px 0; page-break-inside:auto; }}
    td, th {{ border:1px solid #CAD4DE; padding:4px 5px; vertical-align:top; }}
    th {{ background:#E7EFF6; color:#17365D; font-weight:bold; }}
    tr:nth-child(even) td {{ background:#F7F9FB; }} tr {{ page-break-inside:avoid; }}
    .cover {{ background:#17365D; color:white; padding:13px; }}
    .cover small {{ color:#E4EDF5; }}
    h3 {{ color:#31536F; font-size:10pt; margin:12px 0 5px 0; }}
    .kpi td {{ background:#F0F5F9; text-align:center; width:20%; }}
    .kpi strong {{ color:#17365D; font-size:12pt; }}
    .kpi span {{ color:#5B6875; font-size:7.5pt; }}
    .num {{ text-align:right; white-space:nowrap; }}
    .total {{ background:#E7F1E9; font-weight:bold; color:#174D2B; }}
    .budget-detail th {{ background:#174B5A; color:#FFFFFF; padding:7px 6px; }}
    .budget-detail td {{ padding:4px 5px; font-size:6.8pt; }} .budget-detail th {{font-size:7pt; padding:5px 4px;}}
    .budget-summary {{ width:86%; margin-left:auto; font-size:8pt; }}
    .criteria-table {{ font-size:7.1pt; }} .criteria-table td {{ padding:5px 5px; }} .criteria-table th {{ padding:6px 5px; }}
    .budget-summary td:first-child {{ font-weight:bold; }}
    .budget-summary .grand-total td {{ background:#17365D; color:#FFFFFF; font-size:10pt; font-weight:bold; padding:8px; }}
    .budget-kpi td {{ background:#F0F5F9; font-weight:bold; }}
    .warning {{ background:#FFF4E5; padding:8px; border-left:4px solid #D58A22; }}
    .note {{ background:#F1F5F8; padding:8px; border-left:4px solid #6B8EAA; }}
    .small {{ color:#66727E; font-size:7.5pt; }}
    body {{ margin:0; }}
    p {{ margin:5px 0 7px 0; text-align:justify; text-indent:6mm; line-height:1.42; }}
    li {{ text-align:justify; line-height:1.42; margin:3px 0; }}
    .chapter-lead, .table-caption, .small, .cover-sub, .cover-meta, .cover-footer, .cover-kpis p, .toc {{ text-indent:0; }}
    .technical-callout p, .note p, .warning p, .route-panel p, .logistics-note p {{ text-indent:0; }}
    h2 {{ page-break-after:avoid; margin-top:14px; margin-bottom:6px; }}\n    h3 {{ page-break-after:avoid; margin-top:9px; margin-bottom:4px; }}\n    table thead {{ display:table-header-group; }}\n    .page-break {{ page-break-after:always; height:0; margin:0; }}
    h3 {{ page-break-after:avoid; }}
    table {{ page-break-inside:auto; }}
    tr {{ page-break-inside:avoid; page-break-after:auto; }}
    .budget-detail {{ font-size:7.4pt; }}
    .budget-detail td {{ padding:5px 5px; line-height:1.28; }}
    .budget-detail tr:nth-child(even) td {{ background:#F2F6FA; }}
    .budget-detail td:nth-child(2) {{ min-width:150px; }}
    .budget-summary {{ border:1px solid #9FB2C4; width:88%; }}
    .budget-summary td {{ padding:6px 7px; }}
    .budget-intro p, .budget-total-note p {{ text-indent:0; }}
    .budget-assumptions {{ background:#F6F8FA; border:1px solid #D5DEE6; padding:9px 11px; margin:8px 0; }}
    .budget-summary tr:nth-child(odd) td {{ background:#F3F6F9; }}
    .budget-kpi {{ margin-top:10px; }}
    .technical-callout {{ background:#EEF4F8; border-left:4px solid #315F7D; padding:8px 10px; margin:8px 0; }}
    .section-note {{ color:#526273; font-size:8pt; border-top:1px solid #D6DEE6; padding-top:5px; }}
    .table-caption {{ color:#657789; font-size:7.5pt; margin:2px 0 5px 0; }}
    .budget-intro {{ background:#EEF4F6; border:1px solid #B8CBD1; padding:10px 12px; margin:8px 0 12px 0; }}
    .budget-kpis td {{ width:33%; background:#F0F5F7; border:1px solid #C7D5DA; text-align:center; padding:10px 6px; }}
    .budget-kpis b {{ display:block; color:#174B5A; font-size:13pt; }}
    .budget-kpis span {{ display:block; color:#5D7078; font-size:7pt; margin-top:3px; }}
    .budget-section-title {{ color:#174B5A; font-size:11pt; font-weight:bold; margin:13px 0 5px 0; }}
    .budget-total-note {{ background:#EAF2F3; border-left:4px solid #247083; padding:9px 11px; margin:9px 0; }}
    .budget-detail thead {{ display:table-header-group; }} .budget-detail tfoot {{ display:table-footer-group; }} .budget-detail tr {{ page-break-inside:avoid; }} .budget-detail th {{ page-break-after:avoid; }}
    .cover-page {{ min-height:250mm; border:1px solid #C7D2DC; background:#FFFFFF; }}
    .cover-band {{ background:#173653; color:#FFFFFF; padding:16px 20px; font-size:9pt; letter-spacing:1.4px; }}
    .cover-main {{ padding:25px 25px 20px 25px; }}
    .cover-kicker {{ color:#2E7180; font-size:10pt; letter-spacing:2px; }}
    .cover-main h1 {{ color:#173653; font-size:27pt; line-height:1.12; margin:10px 0 8px 0; }}
    .cover-sub {{ color:#52677A; font-size:10pt; line-height:1.45; }}
    .cover-rule {{ border-top:3px solid #D6A65D; margin:17px 0; }}
    .cover-visual {{ border:1px solid #D5DEE6; background:#F7F9FB; padding:5px; margin:12px 0 15px 0; text-align:center; }}
    .cover-visual img {{ width:100%; height:78mm; }}
    .cover-meta {{ background:#F2F6F9; border-left:4px solid #2E7180; padding:9px 12px; margin-top:14px; }}
    h1 {{ color:#173653; }}
    h2 {{ color:#173653; border-bottom:2px solid #2E7180; padding-bottom:6px; margin-top:12px; }}
    h3 {{ color:#2E7180; margin-top:13px; }}
    table {{ font-size:7.8pt; margin:8px 0 11px 0; }}
    td, th {{ padding:6px 6px; }}
    th {{ background:#E9EFF4; color:#173653; }}
    tr:nth-child(even) td {{ background:#F7F9FB; }} tr {{ page-break-inside:avoid; }}
    .budget-detail {{ font-size:7.5pt; }}
    .budget-detail th {{ background:#173653; color:#FFFFFF; }}
    .budget-detail td {{ padding:5px; }}
    .budget-summary .grand-total td {{ background:#173653; color:#FFFFFF; }}
    .bar-track {{ width:100%; height:9px; background:#E9EFF4; border:1px solid #D6E0E8; }}
    .bar-fill {{ height:9px; background:#2E7180; }}
    .budget-intro {{ background:#F0F5F7; border:1px solid #C7D5DA; border-left:5px solid #2E7180; padding:12px 14px; }}
    .budget-total-note {{ background:#F0F5F7; border-left:5px solid #D6A65D; padding:10px 12px; }}
    .chapter-lead {{ color:#52677A; font-size:8.5pt; margin:0 0 10px 0; }}
    .metric-grid td {{ background:#F2F6F9; border:1px solid #D5DEE6; text-align:center; padding:9px 6px; }}
    .metric-grid b {{ color:#173653; font-size:13pt; display:block; }}
    .metric-grid span {{ color:#607487; font-size:7pt; }}
    .source-box {{ background:#F7F9FB; border:1px solid #D5DEE6; padding:8px 10px; }}
    .complexity-kpis {{ margin:8px 0 12px 0; }}
    .complexity-kpis {{ width:100%; table-layout:fixed; margin:10px 0 14px 0; }}
    .complexity-kpis td {{ width:25%; background:#EEF3F7; border:1px solid #D4DEE7; text-align:center; vertical-align:middle; padding:10px 5px; }}
    .complexity-kpis b {{ display:block; color:#173653; font-size:14pt; line-height:1.25; margin-bottom:5px; }}
    .complexity-kpis span {{ display:block; color:#607487; font-size:6.8pt; line-height:1.3; white-space:normal; }}
    .logistics-kpis {{ width:100%; table-layout:fixed; margin:8px 0 12px 0; }}
    .logistics-kpis td {{ width:25%; background:#EEF4F7; border:1px solid #D3DEE6; text-align:center; vertical-align:middle; padding:9px 5px; }}
    .logistics-kpis b {{ display:block; color:#173653; font-size:12pt; margin-bottom:4px; }}
    .logistics-kpis span {{ display:block; color:#607487; font-size:6.6pt; line-height:1.25; }}
    .route-panel {{ background:#F1F6F8; border:1px solid #CFDCE4; border-left:4px solid #2E7180; padding:9px 11px; margin:8px 0 10px 0; }}
    .logistics-note {{ background:#FFF5E8; border-left:4px solid #D49A45; padding:8px 10px; margin:8px 0; }}
    .complexity-table {{ font-size:7.6pt; }}
    .complexity-table td:first-child {{ width:29%; background:#EEF3F7; }}
    .complexity-table td {{ padding:6px; }}
    .small {{ font-size:7.8pt; }}
    /* V6.9 — refinamento editorial e enquadramento para impressão A4 */
    body {{ font-family:Arial, sans-serif; color:#263445; font-size:9pt; line-height:1.38; margin:10mm 11mm; }}
    p {{ text-align:justify; text-indent:5mm; margin:5px 0 7px 0; line-height:1.38; }}
    h1 {{ font-size:17pt; line-height:1.15; margin:0 0 7px 0; }}
    h2 {{ font-size:12.5pt; line-height:1.2; margin:10px 0 8px 0; padding:0 0 5px 0; page-break-after:avoid; }}
    h3 {{ font-size:9.5pt; line-height:1.2; margin:9px 0 5px 0; page-break-after:avoid; }}
    table {{ width:100%; border-collapse:collapse; table-layout:fixed; font-size:7.6pt; margin:6px 0 9px 0; }}
    th, td {{ padding:4px 5px; vertical-align:middle; overflow-wrap:break-word; }}
    th {{ font-size:7.3pt; }}
    tr {{ page-break-inside:avoid; }}
    .page-break {{ page-break-after:always; height:0; margin:0; }}
    .chapter-lead {{ font-size:8.2pt; line-height:1.35; margin:0 0 8px 0; text-indent:0; }}
    .table-caption, .small, .section-note, .cover-sub, .cover-meta, .cover-footer, .cover-kpis p {{ text-indent:0; }}
    .cover-page {{ min-height:0; border:1px solid #C7D2DC; }}
    .cover-main {{ padding:22px 23px 16px 23px; }}
    .cover-main h1 {{ font-size:25pt; line-height:1.12; }}
    .cover-visual img {{ width:100%; height:68mm; }}
    .cover-kpis td {{ padding:9px 4px; }}
    .budget-intro {{ padding:9px 11px; margin:6px 0 9px 0; }}
    .budget-intro p {{ margin:4px 0 2px 0; line-height:1.32; }}
    .budget-reading {{ background:#F4F7F9; border-left:4px solid #2E7180; padding:7px 9px; margin:7px 0 9px 0; font-size:8pt; line-height:1.35; }}
    .budget-reading p {{ text-indent:0; }}
    .budget-detail {{ table-layout:fixed; font-size:7.1pt; }}
    .budget-detail th {{ font-size:6.9pt; padding:5px 3px; }}
    .budget-detail td {{ font-size:6.9pt; padding:4px 3px; line-height:1.2; }}
    .budget-detail td:nth-child(1) {{ width:15%; }}
    .budget-detail td:nth-child(2) {{ width:37%; }}
    .budget-detail td:nth-child(3) {{ width:8%; }}
    .budget-detail td:nth-child(4) {{ width:10%; }}
    .budget-detail td:nth-child(5) {{ width:15%; }}
    .budget-detail td:nth-child(6) {{ width:15%; }}
    .budget-summary {{ width:100%; margin:7px 0 9px 0; }}
    .budget-summary td {{ padding:5px 7px; }}
    .budget-kpi td, .budget-kpis td {{ padding:7px 5px; }}
    .budget-section-title {{ margin:8px 0 5px 0; font-size:10pt; }}
    .budget-total-note, .note, .warning, .technical-callout {{ padding:7px 9px; margin:7px 0; line-height:1.35; }}
    .budget-total-note {{ font-size:8pt; }}
    .budget-total-note p, .note p, .warning p, .technical-callout p {{ text-indent:0; margin:3px 0; }}
    .num {{ white-space:nowrap; text-align:right; }}
    .toc {{ line-height:1.42; font-size:9pt; columns:2; column-gap:18mm; }}
    .source-box {{ padding:7px 9px; }}
    .decision-grid {{ width:100%; table-layout:fixed; margin:10px 0; }}
    .decision-grid td {{ width:25%; background:#EEF3F7; border:1px solid #D4DEE7; text-align:center; padding:11px 5px; }}
    .decision-grid b {{ display:block; color:#173653; font-size:13pt; line-height:1.25; }}
    .decision-grid span {{ display:block; color:#607487; font-size:7pt; margin-top:4px; }}
    .decision-note {{ background:#F0F5F7; border-left:5px solid #2E7180; padding:9px 11px; margin:8px 0; font-size:8pt; }}
    .chart-card {{ border:1px solid #D5DEE6; background:#FFFFFF; padding:8px 10px; margin:9px 0 12px 0; page-break-inside:avoid; }}
    .chart-card h3 {{ margin:2px 0 4px 0; color:#173653; }}
    .chart-card img {{ width:100%; height:auto; }}
    .chart-placeholder {{ margin:0; padding:0; text-align:center; }}
    .budget-detail {{ page-break-inside:auto; }}
    .budget-detail thead {{ display:table-header-group; }}
    .budget-detail tr {{ page-break-inside:avoid; }}
    .budget-detail td:nth-child(2) {{ width:39%; }}
    h2, h3 {{ page-break-after:avoid; }}
    p, li {{ orphans:3; widows:3; }}
    .info-card {{ border:1px solid #D5DEE6; background:#F7F9FB; padding:8px 10px; margin:8px 0; page-break-inside:avoid; }}
    .info-card h3 {{ margin:0 0 5px 0; }}
    table {{ page-break-inside:auto; }}
    tr {{ page-break-inside:avoid; }}
    .chapter-lead {{ page-break-after:avoid; }}
    .complexity-table {{ font-size:7.4pt; }}
    .complexity-table td, .complexity-table th {{ padding:5px 6px; }}
    .small {{ color:#657586; font-size:7.5pt; }}
    .geometry-audit ul {{ margin:3px 0 4px 0; padding-left:18px; }}
    .geometry-audit li {{ margin:2px 0; line-height:1.3; }}
    .warning {{ border-left:4px solid #D69E36; background:#FFF8E8; padding:8px 10px; margin:8px 0; page-break-inside:avoid; }}

    .institution-table {{ font-size:6.8pt; table-layout:fixed; }}
    .institution-table td, .institution-table th {{ padding:4px; line-height:1.22; overflow-wrap:break-word; }}
    .institution-table td:first-child {{ width:22%; }}
    .institution-table td:nth-child(2) {{ width:34%; }}
    .institution-table td:nth-child(3) {{ width:44%; }}
    .institution-table {{ font-size:6.35pt; line-height:1.08; table-layout:fixed; page-break-inside:auto; }}
    .institution-table th, .institution-table td {{ padding:2px 3px; vertical-align:top; overflow-wrap:anywhere; }}
    .institution-table tr {{ page-break-inside:avoid; }}
    .institution-table td:last-child {{ font-size:6.0pt; line-height:1.04; }}
    /* Revisão editorial 1.3.0: hierarquia, legibilidade e contenção de quebras. */
    body {{ color:#263445; font-family:Arial, sans-serif; }}
    h1, h2, h3 {{ font-family:Arial, sans-serif; }}
    h2.section-heading {{ font-size:13pt; line-height:1.2; padding:0 0 6px 0; margin:5px 0 10px 0; }}
    h3 {{ font-size:10pt; line-height:1.25; }}
    p {{ line-height:1.42; }}
    table {{ border-collapse:collapse; }}
    th {{ font-size:7.6pt; line-height:1.2; }}
    td {{ line-height:1.25; }}
    .decision-grid td {{ padding:10px 7px; }}
    .decision-grid b {{ font-size:14pt; }}
    .decision-grid span {{ font-size:7.5pt; line-height:1.3; }}
    .chart-card {{ page-break-inside:avoid; padding:4px 6px; margin:4px 0 6px 0; }}
    .chart-card img {{ display:block; width:100%; max-height:245mm; object-fit:contain; }}
    .budget-chart-panel {{ width:100%; margin:7px 0 9px 0; page-break-inside:avoid; }}
    .budget-chart-panel img {{ display:block; width:100%; height:auto; max-height:none; object-fit:contain; }}
    .chart-placeholder {{ margin:0; padding:0; text-align:center; }}
    .budget-summary .grand-total td {{ font-size:10.5pt; }}
    .section-heading, .chapter-lead, .info-card, .warning, .technical-callout {{ page-break-inside:avoid; }}
    .section-heading {{ margin-top:12px; margin-bottom:7px; }}
    .chapter-lead {{ color:#52677A; font-size:8.5pt; margin:3px 0 7px 0; }}
    .small {{ line-height:1.3; }}
    .criteria-table {{ font-size:7.4pt; }}
    .criteria-table td, .criteria-table th {{ padding:5px 6px; }}
    .decision-note {{ line-height:1.35; }}
    .cover-page {{ page-break-after:always; }}
    .toc {{ page-break-after:always; }}
    .technical-callout, .warning {{ page-break-inside:avoid; }}
    /* GEOORÇAMENTO 2.3.1 — margens controladas exclusivamente pelo QPrinter.
       As regras body margin anteriores acumulavam 10–11 mm adicionais em cada lado. */
    html, body {{ margin:0 !important; padding:0 !important; }}
    body {{ font-size:8.7pt; line-height:1.34; }}
    p {{ margin:4px 0 6px 0; line-height:1.34; }}
    h1 {{ margin:0 0 5px 0; }}
    h2 {{ margin:9px 0 6px 0; padding-bottom:4px; }}
    h3 {{ margin:7px 0 4px 0; }}
    table {{ margin:5px 0 7px 0; }}
    th, td {{ padding:3.5px 4px; }}
    .cover-page {{ min-height:0; margin:0; }}
    .cover-main {{ padding:19px 22px 15px 22px; }}
    .cover-rule {{ margin:14px 0; }}
    .cover-visual {{ margin:8px 0 10px 0; }}
    .chart-card {{ margin:5px 0 7px 0; }}
    .info-card, .warning, .technical-callout {{ margin:6px 0; padding:7px 9px; }}
    .section-heading {{ margin:8px 0 6px 0; }}
    .cover-page, .toc {{ page-break-after:auto; }}
    </style></head><body>
    <div class="cover-page">
      <div class="cover-band">ANÁLISE TERRITORIAL • GEODÉSIA • GEOPROCESSAMENTO</div>
      <div class="cover-main">
        <div class="cover-kicker">RELATÓRIO TÉCNICO</div>
        <h1>ANÁLISE GEOMÉTRICA,<br>GEODÉSICA E OPERACIONAL</h1>
        <p class="cover-sub">ESTUDO PRELIMINAR E ORÇAMENTO DE GEORREFERENCIAMENTO RURAL</p>
        <div class="cover-rule"></div>
        <h2>{name}</h2>
        <p>Camada: {layer} &nbsp; | &nbsp; FID: {fid}</p>
        <p>{loc}</p>
        <table class="cover-kpis" width="100%" cellspacing="5" cellpadding="4"><tr>
          <td width="25%"><p align="center"><b>{area} ha</b></p><p align="center">ÁREA</p></td>
          <td width="25%"><p align="center"><b>{perim} km</b></p><p align="center">PERÍMETRO</p></td>
          <td width="25%"><p align="center"><b>{verts}</b></p><p align="center">VÉRTICES</p></td>
          <td width="25%"><p align="center"><b>{price}</b></p><p align="center">ORÇAMENTO ESTIMADO</p></td>
        </tr></table>
        <p class="cover-meta">Dificuldade operacional indicativa: {level}<br>Origem logística: {origin}<br>Emissão: {date}</p>
      </div>
      <div class="cover-footer">DOCUMENTO PRELIMINAR • VERSÃO {plugin_version} • SUJEITO À CONFERÊNCIA TÉCNICA E COMERCIAL</div>
    </div>
    <h1 class="toc-title">SUMÁRIO</h1>
    <ol class="toc">
      <li><a href="#sec1">Objeto, finalidade e escopo</a></li>
      <li><a href="#sec2">Caracterização geométrica e quadro de segmentos</a></li>
      <li><a href="#sec3">Complexidade e dificuldade operacional</a></li>
      <li><a href="#sec4">Logística, acessibilidade e dados abertos</a></li>
      <li><a href="#sec5">Referências geodésicas do IBGE</a></li>
      <li><a href="#sec6">Solos e caracterização pedológica</a></li>
      <li><a href="#sec7">Relevo, altimetria e declividade</a></li>
      <li><a href="#sec8">Condições climáticas e planejamento de campo</a></li>
      <li><a href="#sec9">Orçamento e composição analítica de custos</a></li>
      <li><a href="#sec10">Referências fundiárias, INCRA/SIGEF/SNCI e VTN municipal</a></li>
      <li><a href="#sec11">Conclusão e providências recomendadas</a></li>
    </ol>
    <p class="small">Os títulos do sumário possuem links internos. Os endereços externos indicados no relatório também são clicáveis no PDF quando suportados pelo visualizador.</p>
    <div class="report-one-page" id="page-sec1"><h2 class="section-heading" id="sec1">1. OBJETO, FINALIDADE E ESCOPO</h2>
    <p>Este relatório consolida a caracterização da feição selecionada no QGIS, a consistência geométrica, as referências geodésicas disponíveis, o contexto físico-ambiental e as condições operacionais relevantes ao planejamento do georreferenciamento rural.</p><p>O estudo organiza evidências para apoiar a definição preliminar de método, equipe, mobilização, prazo e orçamento, distinguindo resultados calculados, consultas a bases públicas e aspectos que dependem de reconhecimento presencial.</p>
    <div class="technical-callout"><b>Escopo e limites:</b> análise preliminar de gabinete, baseada na geometria selecionada, atributos disponíveis e serviços externos consultados. Não constitui levantamento executado, certificação de limites, parecer registral, laudo ambiental ou garantia de aprovação no SIGEF. A execução exige conferência da matrícula e documentos rurais, reconhecimento dos limites e confrontações, definição do método GNSS e responsabilidade técnica.</div>
    <h3>1.1 Síntese para tomada de decisão</h3>
    <table class="decision-grid"><tr><td><b>{area} ha</b><span>Área calculada</span></td><td><b>{perim} km</b><span>Perímetro</span></td><td><b>{verts}</b><span>Vértices</span></td><td><b>{price}</b><span>Preço preliminar</span></td></tr></table>
    <div class="decision-note"><b>Leitura executiva:</b> a classificação de complexidade é heurística; logística, relevo, solos e clima dependem de bases remotas e disponibilidade de serviços. O preço é paramétrico e depende da validação de equipe, prazo, acesso, pernoite, tributos e escopo. Antes de contratar, conferir documentação, limites, condições de acesso e premissas de custo.</div>

    </div><div class="report-one-page" id="page-sec2"><h2 class="section-heading" id="sec2">2. CARACTERIZAÇÃO GEOMÉTRICA</h2>
    <table><tr><th>Indicador</th><th>Resultado</th></tr>
    <tr><td>Área calculada</td><td>{area} ha ({area_m2} m²)</td></tr>
    <tr><td>Perímetro calculado</td><td>{perim} km ({perim_m} m)</td></tr>
    <tr><td>Vértices do anel externo</td><td>{vo}</td></tr>
    <tr><td>Vértices de anéis internos</td><td>{vi}</td></tr>
    <tr><td>Total de vértices</td><td>{verts}</td></tr>
    <tr><td>Comprimento médio dos lados</td><td>{mean} m</td></tr>
    <tr><td>Índice de forma</td><td>{compact}</td></tr>
    <tr><td>CRS de cálculo</td><td>{crs}</td></tr></table>
    <p>A contagem considera os vértices de cada anel sem duplicar o último ponto coincidente com o primeiro. Para cada segmento, o azimute é medido a partir do Norte da quadrícula, no sentido horário, e o rumo é apresentado em notação quadrantal (NE, SE, SW ou NW). As distâncias correspondem ao comprimento planimétrico entre o vértice inicial e o vértice seguinte, no CRS UTM indicado. Os valores são geométricos e não substituem a descrição certificada nem a conferência de campo. O índice de forma compara o perímetro com o de um círculo de mesma área; valores maiores indicam configuração relativamente menos compacta.</p>
            <h3>Documentação dos alinhamentos</h3>
    <div class="technical-callout"><b>Quadro completo de vértices:</b> para evitar duplicação e excesso de páginas, a sequência integral de vértices, coordenadas UTM e geográficas, distâncias, azimutes e rumos é apresentada no <b>Memorial Descritivo independente</b> e na planilha XLSX. Este relatório mantém os indicadores geométricos essenciais para a avaliação do imóvel.</div>
    <p class="small">Critério: distâncias e coordenadas UTM são planimétricas no CRS indicado; azimutes referem-se ao Norte da quadrícula e os rumos são apresentados em notação quadrantal. Os produtos complementares não substituem conferência documental ou de campo.</p>
    {area_reconciliation_html}
    {geometry_audit_html}
    {area_chart_html}
        </div><div class="report-one-page" id="page-sec3"><h2 class="section-heading" id="sec3">3. COMPLEXIDADE E DIFICULDADE OPERACIONAL</h2>
    <p class="chapter-lead">Síntese indicativa para dimensionamento de equipe e prazo. Dados não encontrados não são tratados como condição favorável.</p>
    {independent_indices_html}
    <table class="complexity-kpis"><tr>
      <td><b>{verts}</b><span>VÉRTICES TOTAIS</span></td>
      <td><b>{days}</b><span>DIAS PRODUTIVOS ADOTADOS NO ORÇAMENTO</span></td>
    </tr></table>
    <h3>3.1 Indicadores físicos e de acesso</h3>
    {complexity_table}
    <h3>3.2 Observação operacional</h3>
    <p class="small">A classificação é indicativa. Confirmar em campo vegetação, condições de acesso, porteiras, drenagem, marcos e circulação interna.</p>

    </div><div class="report-one-page" id="page-sec4"><h2 class="section-heading" id="sec4">4. LOGÍSTICA E ACESSIBILIDADE</h2>
    <p class="chapter-lead">Estimativa de deslocamento entre a origem logística e o ponto de destino reconhecido pela rede viária consultada. O resultado não comprova acesso físico ao imóvel.</p>
    <table class="logistics-kpis"><tr>
      <td><b>{route_distance_text}</b><span>ROTA DE IDA</span></td>
      <td><b>{route_duration_text}</b><span>TEMPO ESTIMADO</span></td>
      <td><b>{route_gap_text}</b><span>IMÓVEL ATÉ VIA</span></td>
      <td><b>{vias}</b><span>VIAS IDENTIFICADAS</span></td>
    </tr></table>
    <table><tr><th>Parâmetro</th><th>Resultado</th></tr>
      <tr><td>Origem logística</td><td>{origin}</td></tr>
      <tr><td>Destino aproximado</td><td>{loc}</td></tr>
      <tr><td>Distância rodoviária (ida / volta)</td><td>{route_distance_text} / {route_roundtrip_text}</td></tr>
      <tr><td>Tempo estimado de ida</td><td>{route_duration_text}</td></tr>
      <tr><td>Via mapeada mais próxima</td><td>{access_name_text}</td></tr>
      <tr><td>Classe / superfície</td><td>{access_type_text} / {access_surface_text}</td></tr>
      <tr><td>Distância imóvel–via</td><td>{route_gap_text} — distância geodésica em linha reta, não é trajeto de acesso.</td></tr>
      <tr><td>Serviço de roteamento</td><td>{route_provider_text}</td></tr>
      <tr><td>Estado da consulta</td><td>{route_status_text}</td></tr></table>
    <p class="small"><b>Limite:</b> o percurso calculado termina no trecho de via que a rede roteável reconhece. Não representa entrada, ramal interno, porteira ou autorização de passagem. Confirmar em campo a conexão entre a estrada e o imóvel, a superfície e a trafegabilidade na época da execução.</p>

    </div><div class="report-one-page" id="page-sec5">{bdg_section_html}</div>
    <div class="report-one-page" id="page-sec6"><h2 class="section-heading" id="sec6">6. SOLOS E CARACTERIZAÇÃO PEDOLÓGICA</h2>
    {soil_section}
    </div><div class="report-one-page" id="page-sec7"><h2 class="section-heading" id="sec7">7. RELEVO, ALTIMETRIA E DECLIVIDADE</h2>
    {terrain_section}
    </div><div class="report-one-page" id="page-sec8"><h2 class="section-heading" id="sec8">8. CONDIÇÕES CLIMÁTICAS E PLANEJAMENTO DE CAMPO</h2>
    {weather_section}
    </div><h2 class="section-heading" id="sec9">9. ORÇAMENTO E COMPOSIÇÃO ANALÍTICA DE CUSTOS</h2>
    <div class="budget-intro">
      <b>ESTIMATIVA COMERCIAL PRELIMINAR</b>
      <p>Estimativa paramétrica de preço para execução do escopo descrito. A composição separa mobilização, equipe, equipamentos, produtos técnicos, reserva operacional, despesas gerais, BDI e provisão fiscal. Quantidades e premissas devem ser confirmadas antes da contratação.</p>
    </div>
    <table class="budget-kpis"><tr>
      <td><b>{total}</b><span>PREÇO GLOBAL ESTIMADO</span></td>
      <td><b>{ha}</b><span>VALOR ESTIMADO POR HECTARE</span></td>
      <td><b>{days} dia(s)</b><span>PRAZO PREVISTO DE CAMPO</span></td>
    </tr></table>
    {budget_warning_html}
    {budget_logistics_warning}
    <div class="budget-reading"><b>Nota:</b> preço paramétrico do serviço, não representa VTN ou valor de mercado. Deslocamentos são discriminados separadamente dos dias produtivos.</div>
    <h3 class="budget-section-title">9.1 Composição dos serviços e atividades</h3>
    <p class="table-caption">Quantidades, unidades e preços unitários utilizados na formação do preço global.</p>
    <table class="budget-detail"><thead><tr><th>Etapa</th><th>Atividade / composição</th><th class="num">Qtd.</th><th>Unidade</th><th class="num">Preço unit. (R$)</th><th class="num">Subtotal (R$)</th></tr></thead><tbody>{cost_rows}</tbody></table>
    <h3 class="budget-section-title">9.2 Formação do preço global</h3>
    <table class="budget-summary"><tr><td>Custo direto estimado</td><td class="num">{direct_base}</td></tr>
    <tr><td>Reserva operacional ({reserve_rate}%)</td><td class="num">{reserve}</td></tr>
    <tr><td>Base após reserva técnica</td><td class="num">{direct}</td></tr>
    <tr><td>Despesas gerais ({overhead_rate}%)</td><td class="num">{overhead}</td></tr>
    <tr><td>BDI ({bdi_rate}%)</td><td class="num">{bdi}</td></tr>
    <tr><td>Provisão fiscal estimativa ({tax_rate}%)</td><td class="num">{tax}</td></tr>
    <tr class="grand-total"><td>PREÇO GLOBAL PRELIMINAR</td><td class="num">{total}</td></tr></table>
    <div class="budget-total-note"><b>Formação do preço:</b> custos diretos + reserva operacional + despesas gerais + BDI + provisão fiscal. A provisão fiscal é estimativa e deve ser ajustada ao regime tributário e às retenções efetivas.</div>
    <div class="warning"><b>Conferência obrigatória do prazo:</b> o orçamento preserva os dias de campo informados pelo usuário. Quando a produtividade de referência indicar prazo maior, o cenário alternativo deve ser considerado antes da contratação. A diferença de preço decorre principalmente da duração de campo e dos custos associados; não representa erro automático do cálculo.</div>
    <h3 class="budget-section-title">Cenário contratado × cenário por produtividade</h3>
    <p class="small">O cenário contratado preserva os dias informados. Quando a produtividade indicar prazo maior, o cenário alternativo recalcula os custos com o prazo sugerido, sem alterar silenciosamente a premissa original.</p>
    {scenario_comparison_html}
    <h3 class="budget-section-title">Indicadores essenciais</h3>
    <table class="budget-kpi"><tr><th>Indicador</th><th>Resultado</th></tr>
    <tr><td>Dias de campo adotados</td><td>{days}</td></tr>
    <tr><td>Dias sugeridos pela produtividade</td><td>{suggested_days}</td></tr>
    <tr><td>Equipe considerada</td><td>{team_size} profissionais</td></tr>
    <tr><td>Deslocamento rodoviário ida e volta</td><td>{roundtrip}</td></tr>
    <tr><td>Preço por hectare</td><td>{ha}/ha</td></tr>
    <tr><td>Preço por km de perímetro</td><td>{km}/km</td></tr></table>
    <h3 class="budget-section-title">9.3 Indicadores de custo e participação no preço</h3>
    <p class="chapter-lead">Leitura financeira complementar. Os percentuais representam a participação de cada componente no preço global estimado; não devem ser interpretados isoladamente como lucro líquido ou carga tributária efetiva.</p>
    <div class="budget-chart-panel">{budget_chart_html}</div>
    <p class="small">Gráficos baseados na aba “Composição de custos” da planilha XLSX. BDI e provisão fiscal não equivalem automaticamente a lucro líquido ou tributos efetivos.</p>

    <h2>9.4 REFERÊNCIAS MONETÁRIAS E VALIDAÇÃO DO PREÇO</h2>
    <p class="chapter-lead">Comparação paramétrica do orçamento deste imóvel com referências documentais de serviços geodésicos/cartográficos e de topografia. Os valores abaixo têm escopos, datas-base e condições de execução diferentes; servem para crítica de consistência e não para substituição automática da composição analítica.</p>
    {monetary_reference_section}
    <h2 class="section-heading" id="sec10">10. REFERÊNCIAS FUNDIÁRIAS, INCRA / SIGEF / SNCI E VTN MUNICIPAL</h2>
    {incra_section}
    <h3>10.3 Valor da Terra Nua — referência fiscal municipal</h3>
    {vtn_section}
    <div class="note"><b>Interpretação:</b> o VTN declarado à Receita Federal é referência fiscal por classe de aptidão/uso. Não equivale a preço de mercado, valor de transação ou avaliação individual do imóvel. A inexistência de declaração em municípios vizinhos não autoriza imputar valores nem calcular média artificial.</div>

    <h2 class="section-heading" id="sec11">11. CONCLUSÃO E PROVIDÊNCIAS RECOMENDADAS</h2>
    <div class="technical-callout"><b>Síntese:</b> orçamento preliminar baseado na geometria selecionada e nas premissas operacionais informadas. Confirmar documentos, acesso, prazo, equipe e tributos antes da contratação.</div>
    <p>Imóvel com {area} ha, perímetro de {perim} km e {verts} vértices. Complexidade: {level}. Campo: {days} dia(s) produtivo(s), conforme informado pelo usuário. Serviço estimado: {price}.</p>
    <h3>Conferências antes da contratação</h3>
    <ul><li>Validar matrícula, CCIR/CIB/ITR e correspondência da geometria.</li>
    <li>Confirmar acesso físico, produtividade e condições de campo.</li>
    <li>Confirmar equipe, diárias, equipamentos, tributos e escopo técnico.</li></ul>
    <p class="small">Mapa-base e dados cartográficos: © OpenStreetMap contributors. Altimetria: Copernicus DEM GLO-90 via Open-Meteo. Meteorologia: Open-Meteo. Documento gerado automaticamente pelo GEOORÇAMENTO. Plugin {plugin_version} | Núcleo V10.3. Identificador da execução: {run_id}. Relatório preliminar para planejamento e orçamento; conferir dados de entrada, cálculos e premissas antes de uso contratual.</p>
    </body></html>'''.format(
        plugin_version=esc(PLUGIN_VERSION),
        name=esc(info.get('name')), layer=esc(info.get('layer')), fid=esc(info.get('fid')),
        loc=esc(location), origin=esc(origin), date=datetime.now().strftime('%d/%m/%Y %H:%M'),
        area=fmt_num(m['area_ha'], 4), area_m2=fmt_num(m['area_m2'], 2),
        perim=fmt_num(m['perim_km'], 3), perim_m=fmt_num(m['perim_m'], 2),
        verts=m['vertices_total'], vo=m['outer_vertices'], vi=m['inner_vertices'],
        mean=fmt_num(m['mean_seg_m']), median=fmt_num(m.get('median_seg_m',0)),
        p25=fmt_num(m.get('p25_seg_m',0)), p75=fmt_num(m.get('p75_seg_m',0)),
        segstd=fmt_num(m.get('std_seg_m',0)), segcv=fmt_num(m.get('cv_seg_pct',0)),
        vmin=fmt_num(m['min_seg_m']), vmax=fmt_num(m['max_seg_m']), compact=fmt_num(m['compactness'], 3),
        crs=esc(m['utm'].authid()), level=esc(level), score=score,
        reasons=reasons_html, route=esc(route_txt), radius=C['raio_osm_m'],
        complexity_table=complexity_table, complexity_interpretation=complexity_interpretation_html,
        independent_indices_html=independent_indices_html, geometry_level=esc(indices['geometry_level']),
        route_distance_text=esc(route_distance_text), route_duration_text=esc(route_duration_text),
        route_gap_text=esc(route_gap_text), route_roundtrip_text=esc(route_roundtrip_text),
        route_speed_text=esc(route_speed_text), access_name_text=access_name_text,
        access_type_text=access_type_text, access_surface_text=access_surface_text,
        route_provider_text=esc(route_provider),
        route_status_text=esc(route.get('status', 'Não calculada') if isinstance(route, dict) else 'Não calculada'),
        access_status=esc(access_status), search_radius_text=esc(search_radius_text), snap_text=esc(snap_text),
        road_rows=road_rows, road_data_note=esc(road_data_note),
        terrain_section=terrain_section, soil_section=soil_section, vtn_section=vtn_section, weather_section=weather_section, vertex_rows=vertex_rows, sketch_html=sketch_html, area_reconciliation_html=area_reconciliation_html, geometry_audit_html=geometry_audit_html, area_chart_html=area_chart_html,
        budget_warning_html=budget_warning_html, budget_logistics_warning=budget_logistics_warning, scenario_comparison_html=scenario_comparison_html,
        monetary_reference_section=monetary_reference_section,
        bdg_section_html=bdg_section_html, budget_chart_html=budget_chart_html, bdg_rows=bdg_rows, bdg_radius=(bdg.get('radius_km',50) if bdg else 50), bdg_count=(bdg.get('count',len(bdg.get('stations',[]))) if bdg else 0), bdg_search_note=esc(bdg.get('search_note','') if bdg else 'Consulta não concluída.'), incra_section=incra_section,
        vias=(osm['vias_total'] if osm else 'Indisponível'),
        basemap=esc(basemap_status), cost_rows=rows,
        direct=money(budget['direct']), direct_base=money(budget['direct_before_reserve']),
        reserve=money(budget['reserve']), overhead=money(budget['overhead']),
        bdi=money(budget['bdi']), tax=money(budget['tax']),
        reserve_rate=fmt_num(budget.get('reserve_rate',0.05)*100,0),
        overhead_rate=fmt_num(C['despesas_gerais']*100,0), bdi_rate=fmt_num(C['bdi']*100,0),
        tax_rate=fmt_num(budget.get('tax_rate',C['tributos'])*100,0),
        price_chart_html=price_chart_html, stage_chart_html=stage_chart_html,
        total=money(budget['total']), ha=money(budget['price_ha']),
        km=money(budget['price_perim_km']), direct_ha=money(budget['direct_before_reserve']/m['area_ha'] if m.get('area_ha') else 0),
        direct_km=money(budget['direct_before_reserve']/m['perim_km'] if m.get('perim_km') else 0), days=budget['days'], suggested_days=budget.get('suggested_days',budget['days']),
        transit_days=budget.get('transit_days',0), away_days=budget.get('total_away_days',budget['days']),
        team_size=budget.get('team_size',3), lodging_days=budget.get('lodging_person_days',0),
        overnight_label=('pernoite incluído' if budget.get('overnight') else 'sem pernoite'),
        allocation_count=budget.get('allocation_count',BASE_IMOVEIS), social_rate=fmt_num(budget.get('social_charges_rate',C['encargos'])*100,1),
        labor_base=money(budget.get('labor_base',0)), fuel_cost=money(budget.get('fuel_cost_total',0)), fuel_rate=money(budget.get('fuel_cost_per_km',C['combustivel_km'])),
        roundtrip_hours=fmt_num(2*budget.get('route_hours_oneway',0),2),
        roundtrip=(fmt_num(budget.get('route_roundtrip_km'),2)+' km' if route and budget.get('route_roundtrip_km') is not None else 'N/D — rota não calculada'),
        direct_pct=fmt_num(budget['direct']/budget['total']*100 if budget['total'] else 0,2),
        overhead_pct=fmt_num(budget['overhead']/budget['total']*100 if budget['total'] else 0,2),
        bdi_pct=fmt_num(budget['bdi']/budget['total']*100 if budget['total'] else 0,2),
        tax_pct=fmt_num(budget['tax']/budget['total']*100 if budget['total'] else 0,2),
        prod=fmt_num(C['produtividade_km_dia']), factor=fmt_num(budget['factor']),
        api_notes=api_html, price=money(budget['total']), base_imoveis=BASE_IMOVEIS, run_id=esc(os.path.basename(path).replace('_relatorio_tecnico.pdf','')), pending_actions_html=pending_actions_html)
    # Recursos gráficos com URL absoluta em esquema memory: para evitar imagens
    # ausentes no PDF quando o QTextDocument resolve caminhos relativos.
    # Acrescenta a seção de hospedagem sem depender de placeholder HTML no template legado.
    marker = '<h2 class="section-heading" id="sec5">'
    if marker in body:
        body = body.replace(marker, lodging_section + marker, 1)
    else:
        body += lodging_section
    doc.setBaseUrl(QUrl('memory:/'))
    for _chart_key, _chart_image in chart_images.items():
        _chart_url = QUrl('memory:/chart_{}.png'.format(_chart_key))
        doc.addResource(QTextDocument.ImageResource, _chart_url, _chart_image)
    doc.setHtml(body)
    # Inserção nativa de imagens em tamanho físico. Corrige o comportamento do parser
    # HTML do Qt que reduzia os gráficos para miniaturas apesar dos atributos width/height.
    from qgis.PyQt.QtGui import QTextImageFormat
    _inserted_charts = []
    _chart_block_property = QTextFormat.UserProperty + 37
    for _chart_index, (_chart_key, _chart_image) in enumerate(chart_images.items()):
        _token = '[[CHART:{}]]'.format(_chart_key)
        _cursor = doc.find(_token)
        if _cursor.isNull():
            continue
        _cursor.removeSelectedText()
        _fmt = QTextImageFormat()
        _fmt.setName('memory:/chart_{}.png'.format(_chart_key))
        # QTextDocument trabalha em unidades lógicas (aprox. CSS px a 96 dpi),
        # não em pontos tipográficos. 500 reduzia a imagem a cerca de 2/3 da
        # largura útil; 660 ocupa quase toda a coluna A4 sem cortar margens.
        _target_width = 700.0
        _target_height = _target_width * float(_chart_image.height()) / max(1.0, float(_chart_image.width()))
        _fmt.setWidth(_target_width)
        _fmt.setHeight(_target_height)
        _bf = _cursor.blockFormat()
        _bf.setAlignment(Qt.AlignHCenter)
        _bf.setProperty(_chart_block_property, True)
        # Agrupa dois gráficos por página A4. Evita páginas quase vazias
        # causadas por gráficos horizontais que ocupam pouca altura.
        # Não forçar quebra antes do gráfico: ele flui junto da seção orçamentária e
        # só migra para a página seguinte se não houver espaço físico suficiente.
        _cursor.setBlockFormat(_bf)
        _cursor.insertImage(_fmt)
        _inserted_charts.append(_chart_key)
    if len(_inserted_charts) != len(chart_images):
        _missing_charts = sorted(set(chart_images) - set(_inserted_charts))
        raise RuntimeError('Não foi possível inserir todos os gráficos no relatório: {}'.format(', '.join(_missing_charts)))

    # A quebra é aplicada antes do primeiro e de cada terceiro gráfico.
    # Dois gráficos horizontais compartilham a página, com espaço para títulos,
    # legendas e notas; o capítulo seguinte mantém sua própria quebra.
    # QTextDocument/QPrinter interpreta CSS page-break de forma parcial. Aplicamos
    # quebras diretamente aos blocos Qt, que são respeitadas pelo motor de impressão.
    block = doc.begin()
    while block.isValid():
        block_text = block.text().strip()
        is_toc = block_text.upper() == 'SUMÁRIO'
        is_chapter = bool(re.match(r'^\d{1,2}\.\s+', block_text)) and block_text.upper() == block_text
        if is_toc or is_chapter:
            block_format = block.blockFormat()
            previous = block.previous()
            previous_has_break_after = False
            while previous.isValid():
                previous_format = previous.blockFormat()
                if previous_format.pageBreakPolicy() == QTextFormat.PageBreak_AlwaysAfter:
                    previous_has_break_after = True
                    break
                if previous.text().strip() or bool(previous_format.property(_chart_block_property)):
                    break
                previous = previous.previous()
            # Sumário e cada capítulo principal iniciam em página própria.
            # O conteúdo interno pode continuar em páginas subsequentes se exceder
            # a área útil; o próximo capítulo sempre começa em nova página.
            if (is_toc or is_chapter) and not previous_has_break_after:
                block_format.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
            block_format.setNonBreakableLines(True)
            # Evita que o título fique sozinho no rodapé: mantém o bloco seguinte
            # (lead/parágrafo/tabela) junto ao título sempre que o Qt permitir.
            try:
                block_format.setProperty(QTextFormat.BlockKeepWithNext, True)
            except Exception:
                pass
            cursor = QTextCursor(block)
            cursor.setBlockFormat(block_format)
        block = block.next()
    doc.print_(printer)



def create_memory_layers(m, info):
    crs=m['utm'].authid()
    poly=QgsVectorLayer('MultiPolygon?crs='+crs,'Imovel analisado','memory')
    pr=poly.dataProvider(); pr.addAttributes([QgsField('imovel',QVariant.String)]); poly.updateFields()
    ft=QgsFeature(poly.fields()); g=QgsGeometry(m['geom_utm']);
    if not g.isMultipart(): g.convertToMultiType()
    ft.setGeometry(g); ft['imovel']=info['name']; pr.addFeatures([ft]); poly.updateExtents()
    poly.setRenderer(QgsSingleSymbolRenderer(QgsFillSymbol.createSimple({'color':'255,184,64,65','outline_color':'180,65,30,255','outline_width':'0.8'})))
    pts=QgsVectorLayer('Point?crs='+crs,'Vertices numerados','memory'); pp=pts.dataProvider(); pp.addAttributes([QgsField('id',QVariant.Int)]); pts.updateFields()
    for v in m['vertex_rows']:
        f=QgsFeature(pts.fields()); f.setGeometry(QgsGeometry.fromPointXY(QgsPointXY(v['x'],v['y']))); f['id']=v['vertice']; pp.addFeatures([f])
    pts.updateExtents()
    dense = len(m.get('vertex_rows', [])) > 100
    marker_size = '1.8' if dense else ('2.1' if len(m.get('vertex_rows', [])) > 50 else '2.5')
    pts.setRenderer(QgsSingleSymbolRenderer(QgsMarkerSymbol.createSimple({'name':'circle','color':'190,35,35,255','outline_color':'255,255,255,255','outline_width':'0.45','size':marker_size})))
    pal=QgsPalLayerSettings(); pal.fieldName='id'; pal.enabled=True
    try:
        pal.placement = QgsPalLayerSettings.OrderedPositionsAroundPoint
        pal.dist = 1.0 if dense else 1.3
        pal.priority = 10
        pal.displayAll = False
    except Exception:
        pass
    tf=QgsTextFormat(); label_pt=6.0 if dense else (6.8 if len(m.get('vertex_rows', [])) > 50 else 7.5)
    tf.setFont(QFont('Arial',int(round(label_pt)),QFont.Bold)); tf.setSize(label_pt); tf.setColor(QColor('#202020'))
    halo=QgsTextBufferSettings(); halo.setEnabled(True); halo.setSize(1.15); halo.setColor(QColor('#FFFFFF')); halo.setOpacity(0.98)
    halo.setSize(0.9 if dense else 1.1)
    tf.setBuffer(halo); pal.setFormat(tf); pts.setLabeling(QgsVectorLayerSimpleLabeling(pal)); pts.setLabelsEnabled(True)
    return poly,pts


def add_basemap():
    satellite = QgsRasterLayer(SATELLITE_TILE_URL, 'Esri World Imagery (satellite)', 'wms')
    if satellite.isValid():
        return satellite, 'Imagem de satelite Esri World Imagery'
    # Sem mapa-base substituto: se a imagem Esri falhar, informar e exportar sem imagem.
    return None, 'Imagem Esri World Imagery indisponível; planta sem mapa-base'


def _font_pt(family, point_size, weight=None):
    """Cria QFont aceitando tamanhos fracionarios no PyQGIS/Qt 6."""
    font = QFont(family)
    font.setPointSizeF(float(point_size))
    if weight is not None:
        font.setWeight(weight)
    return font

def create_map(layer, feature, m, pdf_path, png_path, info, budget, level, terrain=None):
    project=QgsProject.instance(); layout=QgsPrintLayout(project); layout.initializeDefaults(); layout.setName('Analise_'+str(info['fid'])+'_'+datetime.now().strftime('%H%M%S'))
    page=layout.pageCollection().pages()[0]; page.setPageSize('A4',QgsLayoutItemPage.Landscape)
    poly,pts=create_memory_layers(m,info); base,basemap_status=add_basemap()
    title=QgsLayoutItemLabel(layout); title.setText('PLANTA TOPOGRÁFICA — '+info['name']); title.setFont(QFont('Arial',12,QFont.Bold)); title.setFontColor(QColor('#17365D')); title.attemptMove(QgsLayoutPoint(8, 4)); title.attemptResize(QgsLayoutSize(281, 10)); layout.addLayoutItem(title)
    subtitle=QgsLayoutItemLabel(layout); subtitle.setText('Area: {} ha  |  Perimetro: {} km  |  Vertices: {}  |  Complexidade: {}  |  Campo: {} dia(s)  |  Altitude media: {}  |  Declividade amostral: {}  |  Orcamento: {}'.format(fmt_num(m['area_ha'],3),fmt_num(m['perim_km'],3),m['vertices_total'],level,budget['days'],(fmt_num(terrain['elev_mean_m'])+' m' if terrain and terrain.get('elev_mean_m') is not None else 'N/D'),(fmt_num(terrain['slope_mean_pct'])+'%' if terrain and terrain.get('slope_mean_pct') is not None else 'N/D'),money(budget['total']))); subtitle.setFont(_font_pt('Arial', 6.5)); subtitle.attemptMove(QgsLayoutPoint(8, 15)); subtitle.attemptResize(QgsLayoutSize(281, 7)); layout.addLayoutItem(subtitle)
    grid_note=QgsLayoutItemLabel(layout)
    grid_note.setText('PLANTA TOPOGRÁFICA | GRADE RETANGULAR UTM — coordenadas planas em metros | {}'.format(m['utm'].authid()))
    grid_note.setFont(_font_pt('Arial', 6.5, QFont.Bold)); grid_note.setFontColor(QColor('#536577'))
    grid_note.attemptMove(QgsLayoutPoint(8, 185)); grid_note.attemptResize(QgsLayoutSize(281, 5))
    layout.addLayoutItem(grid_note)
    mapitem=QgsLayoutItemMap(layout); layout.addLayoutItem(mapitem); mapitem.attemptMove(QgsLayoutPoint(9, 25)); mapitem.attemptResize(QgsLayoutSize(279, 154)); mapitem.setCrs(m['utm'])
    # Enquadramento centralizado, com ajuste à proporção da moldura do mapa.
    # Garante margem em todos os lados e evita cortar imóveis alongados.
    bbox = m['geom_utm'].boundingBox()
    if bbox.width() <= 0 or bbox.height() <= 0:
        raise RuntimeError('Extensao do poligono invalida para gerar mapa.')
    frame_w, frame_h = 279.0, 154.0  # dimensoes A4 paisagem
    aspect = frame_w / frame_h
    cx, cy = bbox.center().x(), bbox.center().y()
    margin = 1.28
    width = max(bbox.width(), bbox.height() * aspect) * margin
    height = max(bbox.height(), bbox.width() / aspect) * margin
    extent = QgsRectangle(cx - width/2.0, cy - height/2.0,
                          cx + width/2.0, cy + height/2.0)
    mapitem.setExtent(extent)
    # Grade retangular UTM: linhas internas discretas e coordenadas somente nas laterais.
    grid = QgsLayoutItemMapGrid('Grade UTM', mapitem)
    grid.setEnabled(True)
    grid.setCrs(m['utm'])
    # Intervalo adaptativo: garante espacamento fisico minimo entre anotacoes.
    # Evita que coordenadas UTM se sobreponham quando a extensao do mapa
    # ocupa uma area pequena na pagina ou quando o imovel e muito alongado.
    def _nice_grid_step(raw):
        if raw <= 0:
            return 1000.0
        power = 10.0 ** math.floor(math.log10(raw))
        scaled = raw / power
        factor = 1.0 if scaled <= 1.0 else (2.0 if scaled <= 2.0 else (5.0 if scaled <= 5.0 else 10.0))
        return factor * power
    extent_now = mapitem.extent()
    # Espaçamento mínimo físico conservador: evita rótulos UTM sobrepostos
    # em imóveis extensos, alongados ou com enquadramento reduzido.
    min_gap_x_mm, min_gap_y_mm = 75.0, 55.0
    raw_x = extent_now.width() * min_gap_x_mm / frame_w
    raw_y = extent_now.height() * min_gap_y_mm / frame_h
    grid_interval_x = _nice_grid_step(raw_x)
    grid_interval_y = _nice_grid_step(raw_y)
    grid.setIntervalX(grid_interval_x)
    grid.setIntervalY(grid_interval_y)
    grid_interval = max(grid_interval_x, grid_interval_y)
    grid.setStyle(QgsLayoutItemMapGrid.Solid)
    grid.setLineSymbol(QgsLineSymbol.createSimple({'line_color':'75,95,115,105','line_width':'0.16','line_style':'solid'}))
    grid.setFrameStyle(QgsLayoutItemMapGrid.ExteriorTicks)
    grid.setFrameWidth(1.4)
    grid.setFramePenColor(QColor('#536577'))
    grid.setAnnotationEnabled(True)
    grid.setAnnotationFormat(QgsLayoutItemMapGrid.Decimal)
    grid.setAnnotationPrecision(0)
    _grid_font = QFont('Arial')
    _grid_font.setPointSizeF(7.2)
    grid.setAnnotationFont(_grid_font)
    grid.setAnnotationFontColor(QColor('#34495E'))
    # Coordenadas UTM: E (Este) nas bordas horizontais; N (Norte) nas bordas laterais.
    # A grade propriamente dita permanece ortogonal: meridianos UTM verticais e paralelos horizontais.
    for side in (QgsLayoutItemMapGrid.Left, QgsLayoutItemMapGrid.Right):
        grid.setAnnotationDisplay(QgsLayoutItemMapGrid.ShowAll, side)
        grid.setAnnotationPosition(QgsLayoutItemMapGrid.OutsideMapFrame, side)
        grid.setAnnotationDirection(QgsLayoutItemMapGrid.Vertical, side)
    for side in (QgsLayoutItemMapGrid.Top, QgsLayoutItemMapGrid.Bottom):
        grid.setAnnotationDisplay(QgsLayoutItemMapGrid.ShowAll, side)
        grid.setAnnotationPosition(QgsLayoutItemMapGrid.OutsideMapFrame, side)
        grid.setAnnotationDirection(QgsLayoutItemMapGrid.Horizontal, side)
    mapitem.grids().addGrid(grid)
    layers=[pts,poly]
    if base: layers.append(base)
    mapitem.setLayers(layers); mapitem.setKeepLayerSet(True); mapitem.setBackgroundColor(QColor('#F4F6F8')); mapitem.setBackgroundEnabled(True)

    # Tabela completa de vértices: entregue no Memorial Descritivo e no XLSX.
    # Todos os vértices permanecem na camada; o mecanismo PAL prioriza posições
    # alternativas e evita sobreposição de rótulos. O memorial/XLSX preservam a lista integral.

    frame=QgsLayoutItemLabel(layout); frame.setText('N\n↑'); frame.setFont(QFont('Arial',9,QFont.Bold)); frame.setFontColor(QColor('#17365D')); frame.setHAlign(Qt.AlignCenter); frame.attemptMove(QgsLayoutPoint(275, 27)); frame.attemptResize(QgsLayoutSize(12, 16)); layout.addLayoutItem(frame)
    scalebar=QgsLayoutItemScaleBar(layout); scalebar.setStyle('Single Box'); scalebar.setLinkedMap(mapitem); scalebar.setUnits(QgsUnitTypes.DistanceKilometers); scalebar.setUnitsPerSegment(1); scalebar.setNumberOfSegments(3); scalebar.setNumberOfSegmentsLeft(0); scalebar.setNumberOfSubdivisions(4); scalebar.setUnitLabel('km'); scalebar.setFont(QFont('Arial',6)); scalebar.applyDefaultSize(); scalebar.attemptMove(QgsLayoutPoint(12, 169)); layout.addLayoutItem(scalebar)
    # Legenda cartografica manual, vinculada a simbologia das camadas exibidas.
    legend_bg=QgsLayoutItemShape(layout); legend_bg.setShapeType(QgsLayoutItemShape.Rectangle)
    legend_bg.setSymbol(QgsFillSymbol.createSimple({'color':'255,255,255,235','outline_color':'70,80,90,220','outline_width':'0.25'}))
    legend_bg.attemptMove(QgsLayoutPoint(235, 145)); legend_bg.attemptResize(QgsLayoutSize(52, 31)); layout.addLayoutItem(legend_bg)
    legend_title=QgsLayoutItemLabel(layout); legend_title.setText('LEGENDA'); legend_title.setFont(_font_pt('Arial', 5.5, QFont.Bold)); legend_title.setFontColor(QColor('#17365D')); legend_title.attemptMove(QgsLayoutPoint(238, 146)); legend_title.attemptResize(QgsLayoutSize(46, 4)); layout.addLayoutItem(legend_title)
    parcel_symbol=QgsLayoutItemShape(layout); parcel_symbol.setShapeType(QgsLayoutItemShape.Rectangle)
    parcel_symbol.setSymbol(QgsFillSymbol.createSimple({'color':'255,184,64,100','outline_color':'180,65,30,255','outline_width':'0.45'}))
    parcel_symbol.attemptMove(QgsLayoutPoint(239, 153)); parcel_symbol.attemptResize(QgsLayoutSize(5, 3)); layout.addLayoutItem(parcel_symbol)
    parcel_label=QgsLayoutItemLabel(layout); parcel_label.setText('Limite do imovel'); parcel_label.setFont(QFont('Arial',5)); parcel_label.attemptMove(QgsLayoutPoint(246, 152)); parcel_label.attemptResize(QgsLayoutSize(38, 4)); layout.addLayoutItem(parcel_label)
    vertex_symbol=QgsLayoutItemShape(layout); vertex_symbol.setShapeType(QgsLayoutItemShape.Ellipse)
    vertex_symbol.setSymbol(QgsFillSymbol.createSimple({'color':'190,35,35,255','outline_color':'255,255,255,255','outline_width':'0.3'}))
    vertex_symbol.attemptMove(QgsLayoutPoint(240, 160)); vertex_symbol.attemptResize(QgsLayoutSize(2.5, 2.5)); layout.addLayoutItem(vertex_symbol)
    vertex_label=QgsLayoutItemLabel(layout); vertex_label.setText('Vertices numerados'); vertex_label.setFont(QFont('Arial',5)); vertex_label.attemptMove(QgsLayoutPoint(246, 159)); vertex_label.attemptResize(QgsLayoutSize(38, 4)); layout.addLayoutItem(vertex_label)
    base_label=QgsLayoutItemLabel(layout); base_label.setText('Mapa-base / imagem'); base_label.setFont(QFont('Arial',5)); base_label.attemptMove(QgsLayoutPoint(238, 166)); base_label.attemptResize(QgsLayoutSize(46, 4)); layout.addLayoutItem(base_label)
    mapitem.setFrameEnabled(True)
    footer=QgsLayoutItemLabel(layout)
    footer.setText('SIRGAS 2000 / {}  |  Camada: {}  |  Grade UTM: E {} m / N {} m\nImagem-base: {}  |  Coordenadas planas em metros  |  Escala gráfica em quilômetros'.format(m['utm'].authid(),layer.name(),grid_interval_x,grid_interval_y,basemap_status))
    footer.setFont(_font_pt('Arial', 5.5)); footer.setFontColor(QColor('#4B5563'))
    footer.attemptMove(QgsLayoutPoint(8, 192)); footer.attemptResize(QgsLayoutSize(281, 10)); layout.addLayoutItem(footer)
    project.layoutManager().addLayout(layout)
    exp=QgsLayoutExporter(layout)
    ps=QgsLayoutExporter.PdfExportSettings(); ps.dpi=300
    ims=QgsLayoutExporter.ImageExportSettings(); ims.dpi=100  # PNG compacto para visualização; PDF em A4 e 300 dpi.
    try:
        result_pdf=exp.exportToPdf(pdf_path,ps)
        if result_pdf!=QgsLayoutExporter.Success or not os.path.isfile(pdf_path) or os.path.getsize(pdf_path)==0:
            raise RuntimeError('Falha ao exportar mapa PDF. Código: {}'.format(result_pdf))
        result_png=exp.exportToImage(png_path,ims)
        if result_png!=QgsLayoutExporter.Success or not os.path.isfile(png_path) or os.path.getsize(png_path)==0:
            raise RuntimeError('Falha ao exportar mapa PNG. Código: {}'.format(result_png))
        # Reduz dimensões excessivas e recomprime PNG sem alterar proporção.
        # Limite de 2400 px mantém o arquivo leve para compartilhamento.
        try:
            original_bytes = os.path.getsize(png_path)
            image = QImage(png_path)
            if not image.isNull():
                max_side = 2400
                if max(image.width(), image.height()) > max_side:
                    image = image.scaled(QSize(max_side, max_side), Qt.KeepAspectRatio,
                                         Qt.SmoothTransformation)
                optimized_path = png_path + '.optimized.png'
                if image.save(optimized_path, 'PNG', 6):
                    os.replace(optimized_path, png_path)
                elif os.path.exists(optimized_path):
                    os.remove(optimized_path)
                _diag_log('PNG OTIMIZADO | {}x{} | {:.2f} MB -> {:.2f} MB'.format(
                    image.width(), image.height(), original_bytes/1048576,
                    os.path.getsize(png_path)/1048576))
            else:
                _diag_log('AVISO PNG | imagem exportada, mas não pôde ser recodificada; arquivo original preservado.')
        except Exception as png_opt_exc:
            _diag_log('AVISO PNG | otimização não aplicada; arquivo original preservado: {}'.format(png_opt_exc))
    except Exception:
        project.layoutManager().removeLayout(layout)
        for partial in (pdf_path,png_path):
            try:
                if os.path.exists(partial): os.remove(partial)
            except Exception: pass
        raise
    return basemap_status,layout


def run_analysis():
    project=QgsProject.instance()
    try:
        layer=iface.activeLayer()
    except NameError:
        QMessageBox.critical(None,'GEOORÇAMENTO','Execute o script no Console Python do QGIS, onde a interface iface está disponível.')
        return
    if layer is None or not layer.isValid() or QgsWkbTypes.geometryType(layer.wkbType())!=QgsWkbTypes.PolygonGeometry:
        QMessageBox.warning(None,'GEOORÇAMENTO','Ative uma camada poligonal e selecione uma feicao antes de executar.'); return
    feat=get_selected_feature(layer)
    if feat is None:
        return
    geom=feat.geometry()
    if geom is None or geom.isEmpty():
        raise RuntimeError('A feição selecionada não possui geometria.')
    if not layer.crs().isValid():
        raise RuntimeError('O CRS da camada não é válido. Defina o sistema de referência antes da análise.')
    if not geom.boundingBox().isFinite():
        raise RuntimeError('A geometria possui extensão inválida ou coordenadas não finitas.')
    if not geom.isGeosValid():
        ans=QMessageBox.question(None,'Geometria invalida','A geometria tem inconsistencias. Tentar corrigir com makeValid() apenas para esta analise?',QMessageBox.Yes|QMessageBox.No)
        if ans!=QMessageBox.Yes: return
        geom=geom.makeValid()
        if geom.isEmpty() or QgsWkbTypes.geometryType(geom.wkbType())!=QgsWkbTypes.PolygonGeometry: raise RuntimeError('A correcao nao resultou em geometria poligonal valida.')
    params=ask_parameters()
    if not params: return
    outdir=choose_output()
    if not outdir:
        return
    outdir=os.path.abspath(os.path.expanduser(outdir))
    global _DIAG_LOG_PATH
    _DIAG_LOG_PATH = os.path.join(outdir, 'geoorcamento_diagnostico.log')
    try:
        _core_sha256 = hashlib.sha256(Path(__file__).read_bytes()).hexdigest()[:16]
    except Exception:
        _core_sha256 = 'indisponivel'
    _diag_log('VERSAO PLUGIN={} | CORE={} | PACOTE={} | VERSION_FILE={} | CORE_SHA256={}'.format(
        PLUGIN_VERSION, os.path.realpath(__file__), os.path.realpath(os.path.dirname(__file__)),
        os.path.realpath(os.path.join(os.path.dirname(__file__), 'VERSION.txt')), _core_sha256))
    _diag_log('INICIO | QGIS {} | camada={} | feicao={} | CRS_CAMADA={} | CRS_PROJETO={}'.format(Qgis.QGIS_VERSION, layer.name(), feat.id(), layer.crs().authid(), project.crs().authid()))
    if PLUGIN_VERSION != '2.3.15':
        _diag_log('ALERTA VERSAO | O núcleo carregado declara {}; esperado 2.3.15. Verifique cópias duplicadas do complemento e reinicie o QGIS.'.format(PLUGIN_VERSION), Qgis.Warning)
    if not os.path.isdir(outdir) or not os.access(outdir,os.W_OK):
        raise RuntimeError('A pasta de saída não existe ou não permite gravação: {}'.format(outdir))
    probe=os.path.join(outdir,'.qgis_georef_write_test')
    try:
        with open(probe,'w',encoding='utf-8') as test_file:
            test_file.write('ok')
        os.remove(probe)
    except Exception as exc:
        raise RuntimeError('Não foi possível gravar na pasta de saída: {}'.format(exc))
    progress = QProgressDialog('Preparando análise territorial...', 'Cancelar', 0, 8)
    progress.setWindowTitle('GEOORÇAMENTO')
    progress.setWindowModality(Qt.WindowModal)
    progress.setMinimumDuration(0)
    progress.setValue(0)
    _safe_process_events()
    def stage(value, message):
        _diag_log('ETAPA {}/8 | {}'.format(value, message))
        progress.setValue(value)
        progress.setLabelText(message)
        _safe_process_events()
        if progress.wasCanceled():
            raise RuntimeError('Análise cancelada pelo usuário.')
    m=metrics(geom,layer.crs())
    info={'name':get_name(layer,feat),'layer':layer.name(),'fid':feat.id()}
    # Recupera area cadastral apenas como atributo informado na camada; nao presume oficialidade.
    for _field_name in ('area_hecta','area_ha','area_hectares','area'):
        if _field_name in feat.fields().names():
            try:
                _raw_area = feat[_field_name]
                _raw_area = float(_raw_area) if _raw_area not in (None, '') else None
                if _raw_area is not None and math.isfinite(_raw_area) and _raw_area > 0:
                    # Campos genericos "area" podem estar em m2; apenas nomes explicitamente em ha sao aceitos.
                    if _field_name != 'area':
                        info['area_attribute_ha'] = _raw_area
                        info['area_attribute_field'] = _field_name
                    break
            except Exception:
                pass
    
    if not math.isfinite(m.get('area_ha',0)) or m.get('area_ha',0)<=0 or not math.isfinite(m.get('perim_km',0)) or m.get('perim_km',0)<=0:
        raise RuntimeError('Área ou perímetro calculado inválido. Confira a geometria e o CRS de origem.')
    stage(1, 'Consultando localização e acessibilidade...')
    location='Nao identificada'; route=None; osm=None; api_notes=[]
    origin_name='Capital mais proxima (identificacao automatica)'
    # User-Agent estável entre execuções; contato opcional não é exposto nas consultas.
    try: location=reverse_geocode(m['lon'],m['lat'])
    except Exception as e: api_notes.append('Nominatim reverso: '+str(e))
    try:
        if params['origin']:
            org=geocode(params['origin'])
            origin_name=org[2]+' (origem manual informada)'
            org_lon, org_lat=org[0],org[1]
        else:
            capital=nearest_brazil_capital(m['lon'],m['lat'])
            origin_name=capital['name']+' (capital mais proxima; {:.1f} km em linha reta)'.format(capital['distance_km'])
            org_lon, org_lat=capital['lon'],capital['lat']
        access = nearest_mapped_access(m['lon'], m['lat'])
        route = osrm_route((org_lon,org_lat),(access['lon'],access['lat']))
        route.update({
            'access_name': access.get('name'),
            'access_highway': access.get('highway'),
            'access_surface': access.get('surface'),
            'access_tracktype': access.get('tracktype'),
            'access_distance_km': access.get('distance_km'),
            'access_status': access.get('status'),
            'access_search_radius_m': access.get('search_radius_m'),
            'access_snap_distance_m': access.get('snap_distance_m'),
            'access_osm_id': access.get('osm_id'),
            'access_warning': access.get('snap_warning')
        })
    except Exception as e:
        if 'access' in locals() and isinstance(access, dict):
            route = {
                'dist_km': None, 'dur_h': None,
                'access_name': access.get('name'),
                'access_highway': access.get('highway'),
                'access_surface': access.get('surface'),
                'access_tracktype': access.get('tracktype'),
                'access_distance_km': access.get('distance_km'),
                'access_status': access.get('status'),
                'access_search_radius_m': access.get('search_radius_m'),
                'access_snap_distance_m': access.get('snap_distance_m'),
                'access_osm_id': access.get('osm_id'),
                'access_warning': access.get('snap_warning'),
                'provider': access.get('provider'),
                'status': 'Via identificada; rota rodoviária indisponível'
            }
        else:
            route = None
        api_notes.append('Rota rodoviária não calculada: '+str(e)+'. A distância em linha reta até a via mapeada, quando disponível, é mantida separadamente. Acessibilidade física permanece não confirmada.')
    hotels = None
    try:
        hotels = find_nearby_lodging(m['lon'], m['lat'], radius_m=50000, limit=5)
        _diag_log('HOSPEDAGENS | {} resultado(s) | raio={} m'.format(len(hotels.get('items', [])), hotels.get('radius_m')))
    except Exception as hotel_exc:
        api_notes.append('Hospedagens OpenStreetMap/Overpass: ' + str(hotel_exc))
        hotels = {'items': [], 'radius_m': 50000, 'status': 'error',
                  'queried_at': datetime.now().astimezone().isoformat(timespec='seconds')}
    # A consulta Overpass já realizada para localizar a via também fornece a
    # contagem/classificação das vias. Reutilizar o resultado evita uma segunda
    # requisição redundante e reduz falhas/tempo de espera.
    if 'access' in locals() and isinstance(access, dict):
        osm={'vias_total':access.get('vias_total',0),
             'vias_por_tipo':access.get('vias_por_tipo',{}),
             'raio_m':access.get('search_radius_m',50000),
             'provider':'OpenStreetMap / Overpass API'}
    else:
        osm=None
    stage(3, 'Analisando relevo, altimetria e dados ambientais...')
    terrain = None; weather = None; soil = None; vtn = None
    try:
        terrain = sample_terrain_open_meteo(m, m['geom_utm'], max_grid=7)
    except Exception as e:
        api_notes.append('Open-Meteo Elevation/Copernicus DEM: '+str(e))

    stage(4, 'Consultando solos e pedologia...')
    try:
        soil = query_soil_ibge(m['lat'], m['lon'], m.get('geom_utm'), m.get('utm'), max_samples=5)
    except Exception as e:
        api_notes.append('IBGE/PronaSolos pedologia: '+str(e))
        soil = soil or {}
    # A interseção com camada vetorial local é independente da disponibilidade da API do IBGE.
    try:
        if not isinstance(soil, dict):
            soil = {}
        soil['project_spatial_overlay'] = analyze_project_pedology_overlay(project, m['geom_utm'], m['utm'])
        _diag_log('PEDOLOGIA LOCAL | {} camada(s) com interseção'.format(len(soil['project_spatial_overlay'])))
    except Exception as overlay_exc:
        api_notes.append('Interseção pedológica local: '+str(overlay_exc))
    try:
        local_dem = sample_project_dem(project, m['geom_utm'], m['utm'])
        if local_dem:
            terrain = terrain or {}
            terrain['local_dem_stats'] = local_dem
            _diag_log('MDE LOCAL | camada={} | amostras={}'.format(local_dem['layer'], local_dem['count']))
    except Exception as e:
        api_notes.append('MDE raster local: '+str(e))
    stage(5, 'Consultando VTN e referências municipais...')
    try:
        nearby_context = vtn_nearby_context(m['lat'], m['lon'], location, radius_m=150000)
        official_vtn = fetch_vtn_official(2026)
        nearby_names = {normalize_name(x['municipality']) for x in nearby_context.get('nearby_municipalities',[])}
        current_name = normalize_name(nearby_context.get('municipality'))
        matches = [r for r in official_vtn['rows']
                   if normalize_name(r['municipality']) in nearby_names
                   or (current_name and normalize_name(r['municipality'])==current_name)]
        # Evita nomes homonimos de outros estados sempre que a UF for identificavel.
        if nearby_context.get('state'):
            state = normalize_name(nearby_context['state']).lower()
            uf_map = {'maranhao':'MA','amazonas':'AM','para':'PA','tocantins':'TO','piaui':'PI',
                      'bahia':'BA','goias':'GO','mato grosso':'MT','mato grosso do sul':'MS',
                      'rondonia':'RO','acre':'AC','amapa':'AP','ceara':'CE','pernambuco':'PE',
                      'minas gerais':'MG','sao paulo':'SP','parana':'PR','santa catarina':'SC',
                      'rio grande do sul':'RS','rio de janeiro':'RJ','espirito santo':'ES',
                      'paraiba':'PB','rio grande do norte':'RN','sergipe':'SE','alagoas':'AL',
                      'roraima':'RR','goias':'GO'}
            target_uf = next((v for k,v in sorted(uf_map.items(),key=lambda x:-len(x[0])) if k in state),None)
            if target_uf:
                matches = [r for r in matches if r['uf']==target_uf]
        distance_lookup = {normalize_name(x['municipality']):x.get('distance_km')
                           for x in nearby_context.get('nearby_municipalities',[])}
        matches.sort(key=lambda r: distance_lookup.get(normalize_name(r['municipality']), 1e9))
        vtn = dict(official_vtn)
        vtn.update({'nearby':nearby_context,'matched_rows':matches,
                    'note':('Nenhum dos municipios proximos identificados consta na tabela oficial do exercicio.'
                            if not matches else '')})
    except Exception as e:
        vtn = {'year':2026,'matched_rows':[],'note':str(e)}
        api_notes.append('VTN Receita Federal/municipios vizinhos: '+str(e))

    stage(6, 'Processando clima, precipitação, temperatura e umidade...')
    try:
        weather = get_weather_open_meteo(m['lat'], m['lon'])
    except Exception as e:
        api_notes.append('Open-Meteo clima: '+str(e))
    stage(7, 'Consultando estações geodésicas e cruzamentos locais INCRA/SIGEF/SNCI...')
    bdg = None
    try:
        bdg = ibge_bdg_nearby(m['lat'], m['lon'], radius_km=50, max_radius_km=800)
    except Exception as e:
        api_notes.append('IBGE BDG/RBMC/RN: '+str(e))
    try:
        incra_hits = incra_local_intersections(project, geom, layer.crs())
    except Exception as e:
        incra_hits = []
        api_notes.append('Cruzamento local INCRA/SIGEF/SNCI: '+str(e))

    # Consultas remotas autenticadas removidas: não solicitar login, senha,
    # chave ou token. O cruzamento fundiário é feito somente com camadas locais.
    official_fundiary = {
        'status': 'disabled', 'sncr': [], 'sigef': [], 'queries': [],
        'warnings': ['Consultas remotas autenticadas desativadas nesta versão; '
                     'foram utilizados somente os dados e as camadas disponíveis no projeto QGIS.']
    }
    _diag_log('CONSULTAS REMOTAS INCRA | desativadas | sem login, senha, chave ou token')

    api_notes = concise_api_notes(api_notes)
    audit=m.get('geometry_audit') or {}
    _diag_log('AUDITORIA GEOMETRICA | valida={} | duplicados={} | curtos={} | longos={} | colineares={}'.format(
        audit.get('valid'),len(audit.get('duplicate_vertices',[])),len(audit.get('short_segments',[])),
        len(audit.get('long_segments',[])),len(audit.get('collinear_vertices',[]))))
    score,level,reasons=assess_difficulty(m,osm,terrain)
    # Dias produtivos adotados exatamente conforme informado pelo usuario.
    # A produtividade gera apenas uma recomendacao comparativa, nunca altera o valor informado.
    days=int(params['field_days'])
    suggested_days=max(1,int(math.ceil((m['perim_km']/params['prod'])*(1+min(.6,score*.08)))))
    budget=estimate_budget(m,route,score,days,params['local'],params.get('overnight',False))
    budget['suggested_days']=suggested_days
    budget['days_user_confirmed']=True
    budget['field_days_note']='Quantidade informada pelo usuario; nao recalculada automaticamente.'
    # Usa produtividade informada no calculo e registra fator de complexidade.
    C['produtividade_km_dia']=params['prod']
    safe=re.sub(r'[^A-Za-z0-9_-]+','_',info['name']).strip('_')[:48] or 'Imovel'
    stamp=datetime.now().strftime('%Y%m%d_%H%M%S'); base=os.path.join(outdir,safe+'_'+stamp)
    xlsx=base+'_analise_orcamento.xlsx'; report=base+'_relatorio_tecnico.pdf'; memorial=base+'_memorial_descritivo.pdf'; map_pdf=base+'_Planta_Topografica_mapa_qgis.pdf'; map_png=base+'_Planta_Topografica_mapa_qgis.png'
    stage(8, 'Exportando mapa, planilha e relatório...')
    _diag_log('INICIO MAPA | exportacao cartografica')
    basemap_status,layout=create_map(layer,feat,m,map_pdf,map_png,info,budget,level,terrain)
    _diag_log('FIM MAPA | PDF={} | PNG={}'.format(os.path.getsize(map_pdf) if os.path.exists(map_pdf) else 0, os.path.getsize(map_png) if os.path.exists(map_png) else 0))
    _diag_log('INICIO XLSX')
    make_xlsx(xlsx,info,m,route,osm,terrain,weather,score,level,reasons,budget,origin_name,location,api_notes,basemap_status,bdg,incra_hits,soil,vtn)
    _diag_log('FIM XLSX')
    if not os.path.isfile(xlsx) or os.path.getsize(xlsx)==0:
        raise RuntimeError('A planilha XLSX não foi criada corretamente.')
    report_error = None
    try:
        _diag_log('INICIO PDF RELATORIO | official_fundiary_tipo={} | status={}'.format(type(official_fundiary).__name__, (official_fundiary or {}).get('status','indisponivel')))
        make_report_pdf(report,info,m,route,osm,terrain,weather,score,level,reasons,budget,origin_name,location,api_notes,basemap_status,bdg,incra_hits,soil,vtn,hotels,official_fundiary=official_fundiary)
        _diag_log('FIM PDF RELATORIO')
        if not os.path.isfile(report) or os.path.getsize(report)==0:
            raise RuntimeError('O relatório PDF não foi criado corretamente.')
    except Exception as report_exc:
        report_error = '{}\n{}'.format(report_exc, traceback.format_exc())
        api_notes.append('Falha na geração do relatório técnico PDF: {}'.format(report_exc))
        _diag_log('ERRO PDF RELATORIO | {}'.format(report_error), Qgis.Critical)
    memorial_error = None
    try:
        _diag_log('INICIO MEMORIAL DESCRITIVO')
        make_memorial_pdf(memorial, info, m)
        if not os.path.isfile(memorial) or os.path.getsize(memorial) < 1000:
            raise RuntimeError('O memorial descritivo não foi criado corretamente (arquivo ausente ou menor que 1 KB).')
        with open(memorial, 'rb') as _mf:
            if _mf.read(5) != b'%PDF-':
                raise RuntimeError('O memorial gerado não possui assinatura PDF válida.')
        _diag_log('MEMORIAL PDF VALIDADO | bytes={} | caminho={}'.format(os.path.getsize(memorial), memorial))
        _diag_log('FIM MEMORIAL DESCRITIVO')
    except Exception as memorial_exc:
        memorial_error = str(memorial_exc)
        api_notes.append('Falha na geração do memorial descritivo: {}'.format(memorial_error))
        _diag_log('ERRO MEMORIAL DESCRITIVO | {}'.format(traceback.format_exc()), Qgis.Critical)
    msg=('ANALISE CONCLUIDA — GEOORÇAMENTO | PLUGIN {} (núcleo V10.3)\n\nImovel: {}\nArea: {} ha\nPerimetro: {} km\nVertices: {}\nComplexidade: {}\nDias estimados: {}\nPreco preliminar: {}\nAltitude: {}\nDeclividade media amostral: {}\nPrevisao meteo: {} dia(s)\nEstacoes IBGE encontradas: {}\nIntersecoes em camadas INCRA/SIGEF/SNCI: {}\n\nARQUIVOS:\n{}\n{}\n{}\n{}\n{}\n\nMapa-base: {}'.format(PLUGIN_VERSION,info['name'],fmt_num(m['area_ha'],3),fmt_num(m['perim_km'],3),m['vertices_total'],level,days,money(budget['total']),
        (fmt_num(terrain['elev_mean_m'])+' m' if terrain and terrain.get('elev_mean_m') is not None else 'indisponivel'),
        (fmt_num(terrain['slope_mean_pct'])+'%' if terrain and terrain.get('slope_mean_pct') is not None else 'indisponivel'),
        (weather['forecast_days'] if weather else 0),len((bdg or {}).get('stations',[])),len(incra_hits),xlsx,(report if report_error is None else 'NAO GERADO: consultar Painel de Mensagens do QGIS'),(memorial if memorial_error is None else 'NAO GERADO: '+memorial_error),map_pdf,map_png,basemap_status))
    msg+='\n\nLog de diagnostico: '+str(_DIAG_LOG_PATH or 'indisponivel')
    if api_notes: msg+='\n\nAvisos das APIs/GERACAO:\n- '+'\n- '.join(api_notes)
    progress.setValue(8)
    progress.close()
    _diag_log('CONCLUIDO | XLSX={} | PDF={}'.format(xlsx, report if report_error is None else 'FALHOU'))
    QMessageBox.information(None,'GEOORÇAMENTO',msg)


def launch():
    try:
        deps = optional_dependency_status()
        if not deps.get('openpyxl', {}).get('available'):
            QMessageBox.critical(None, 'Dependência ausente',
                'A biblioteca openpyxl é necessária para gerar a planilha XLSX.\n'
                'Instale-a no ambiente Python utilizado pelo QGIS e reinicie o aplicativo.\n'
                'Não instale em outro Python do Windows.')
            return
        if not deps.get('matplotlib', {}).get('available'):
            QgsMessageLog.logMessage(
                'Matplotlib não encontrado. O relatório continuará usando gráficos QPainter; '
                'nenhuma funcionalidade essencial será interrompida.',
                'GEOORÇAMENTO', Qgis.Info)
        run_analysis()
    except Exception as exc:
        QMessageBox.critical(None,'Erro no GEOORÇAMENTO','{}\n\n{}'.format(exc,traceback.format_exc()))


# Chamado pelo invólucro do plugin QGIS; não executar automaticamente na importação.

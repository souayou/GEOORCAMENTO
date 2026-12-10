# -*- coding: utf-8 -*-
"""GEOORÇAMENTO — plugin QGIS para análise e orçamento rural."""

def classFactory(iface):
    from .plugin import GeoOrcamentoPlugin
    return GeoOrcamentoPlugin(iface)

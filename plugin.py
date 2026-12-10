# -*- coding: utf-8 -*-
"""Integração do GEOORÇAMENTO com a interface do QGIS."""
import os
import traceback

from qgis.PyQt.QtGui import QIcon
from qgis.PyQt.QtWidgets import QAction, QMessageBox
from qgis.core import Qgis, QgsMessageLog

from . import analisador_core

PLUGIN_NAME = 'GEOORÇAMENTO'


class GeoOrcamentoPlugin:
    def __init__(self, iface):
        self.iface = iface
        self.action = None
        self.toolbar = None
        self._running = False

    def initGui(self):
        QgsMessageLog.logMessage(
            'Plugin {} carregado de {}'.format(
                analisador_core.PLUGIN_VERSION, os.path.realpath(analisador_core.__file__)),
            PLUGIN_NAME, Qgis.Info)
        icon_path = os.path.join(os.path.dirname(__file__), 'icons', 'icon.svg')
        self.action = QAction(QIcon(icon_path), PLUGIN_NAME, self.iface.mainWindow())
        self.action.setObjectName('GeoOrcamentoAction')
        self.action.setToolTip('Analisar imóvel | GEOORÇAMENTO {} | gerar relatório, planilha e Planta Topográfica'.format(analisador_core.PLUGIN_VERSION))
        self.action.triggered.connect(self.run)
        self.iface.addPluginToVectorMenu('&GEOORÇAMENTO', self.action)
        self.toolbar = self.iface.addToolBar(PLUGIN_NAME)
        self.toolbar.setObjectName('GeoOrcamentoToolbar')
        self.toolbar.addAction(self.action)

    def run(self):
        if self._running:
            QMessageBox.information(self.iface.mainWindow(), PLUGIN_NAME,
                                    'A análise já está em execução.')
            return
        self._running = True
        try:
            QgsMessageLog.logMessage(
                'Execução com plugin {} | núcleo {}'.format(
                    analisador_core.PLUGIN_VERSION, os.path.realpath(analisador_core.__file__)),
                PLUGIN_NAME, Qgis.Info)
            # O núcleo legado usa iface.activeLayer(); injeta a interface oficial do QGIS.
            analisador_core.iface = self.iface
            analisador_core.launch()
        except Exception as exc:
            details = traceback.format_exc()
            QgsMessageLog.logMessage(details, PLUGIN_NAME, Qgis.Critical)
            QMessageBox.critical(
                self.iface.mainWindow(), PLUGIN_NAME,
                'Ocorreu um erro durante a execução.\n\n{}\n\n'
                'O detalhamento foi registrado no Painel de Mensagens do QGIS.'.format(exc)
            )
        finally:
            self._running = False

    def unload(self):
        if self.action is not None:
            try:
                self.iface.removePluginVectorMenu('&GEOORÇAMENTO', self.action)
            except Exception:
                pass
            try:
                self.iface.removeToolBarIcon(self.action)
            except Exception:
                pass
            self.action = None
        if self.toolbar is not None:
            try:
                self.iface.mainWindow().removeToolBar(self.toolbar)
                self.toolbar.deleteLater()
            except Exception:
                pass
            self.toolbar = None
        self._running = False

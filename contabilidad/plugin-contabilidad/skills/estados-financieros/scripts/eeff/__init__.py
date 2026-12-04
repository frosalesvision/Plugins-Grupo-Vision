# -*- coding: utf-8 -*-
"""Núcleo de estados financieros (eeff).

Arma el estado de flujo de efectivo (método indirecto) y el estado de cambios
en el patrimonio a partir de dos balanzas de comprobación (cierre anterior y
actual) y un perfil de empresa en JSON.

Pensado para vivir solo: no depende de Claude, del plugin ni de ninguna
empresa en particular (todo lo propio de la empresa está en el perfil). Lo
usa el skill `estados-financieros` y lo podría usar mañana una aplicación web.
Única dependencia externa: openpyxl.
"""
__version__ = "0.3.0"

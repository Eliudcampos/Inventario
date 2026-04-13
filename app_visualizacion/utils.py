# -*- coding: utf-8 -*-
"""
utils.py
========
Utilidades compartidas entre la aplicación principal y los scripts auxiliares.
Actualmente contiene la normalización de procesadores.
"""

import re


def normalizar_procesador(valor):
    """
    Estandariza el nombre del procesador para evitar que el mismo CPU
    quede registrado de formas distintas.

    Reglas aplicadas:
      1. Elimina espacios extra.
      2. Normaliza marca: Intel / AMD / Apple.
      3. Normaliza familia: Core i3/i5/i7/i9, Celeron, Pentium Gold/Silver,
         Xeon, Core 2 Duo/Quad, Core m, Core Ultra, Ryzen, Phenom, A-series,
         M1/M2.
      4. Capitalización estándar en el modelo (mayúsculas donde corresponde).
      5. Devuelve None si el valor está vacío o es "no especificado".

    Ejemplos de salida:
      Intel Core i5-12500
      Intel Core i7-9750H
      Intel Core i3-12100
      Intel Celeron N4120
      Intel Pentium Gold G7400
      Intel Xeon W5-2455X
      Intel Core 2 Duo E7500
      Intel Core m7-6Y75
      AMD Ryzen 7 7445HS
      AMD Ryzen 9 4900
      AMD A8 PRO-7600B
      AMD Phenom II X4 B93
      Apple M1
    """
    if valor is None:
        return None
    v = str(valor).strip()
    if not v or v.upper() in ('NO ESPECIFICADO', 'NO ESPECIFICADA', 'N/A', ''):
        return None

    # Colapsar espacios múltiples
    v = re.sub(r'\s+', ' ', v)
    vu = v.upper()

    # ── Apple ──────────────────────────────────────────────────────────
    m = re.match(r'^(APPLE\s+)?(M\d)$', vu)
    if m:
        return f'Apple {m.group(2)}'

    # ── AMD ────────────────────────────────────────────────────────────
    if vu.startswith('AMD'):
        resto = v[3:].strip()
        ru    = resto.upper()

        # AMD Ryzen X modelo
        mr = re.match(r'RYZEN\s+(\d+)\s*[-\u2013]?\s*(.+)', ru)
        if mr:
            serie  = mr.group(1)
            modelo = re.sub(r'^[-\u2013]\s*', '', mr.group(2).strip().upper())
            return f'AMD Ryzen {serie} {modelo}'

        # AMD A-series  (A8 PRO-7600B, A10, …)
        ma = re.match(r'(A\d+)\s*(PRO[-\u2013]?\S*|\S+)', ru)
        if ma:
            return f'AMD {ma.group(1)} {ma.group(2).strip().upper()}'

        # AMD Phenom II X4 B93
        mph = re.match(r'PHENOM\s+(II\s+)?(\S+)\s+(\S+)', ru)
        if mph:
            p2 = 'II ' if mph.group(1) else ''
            return f'AMD Phenom {p2}{mph.group(2)} {mph.group(3)}'

        # Fallback AMD
        partes = resto.split()
        return 'AMD ' + ' '.join(p.capitalize() for p in partes)

    # ── Intel ──────────────────────────────────────────────────────────
    resto = v[5:].strip() if vu.startswith('INTEL') else v.strip()
    ru    = resto.upper()

    # Core 2 Duo / Core 2 Quad
    mc2 = re.match(r'(?:CORE\s+)?2\s*(DUO|QUAD)\s+(\S+)', ru)
    if mc2:
        return f'Intel Core 2 {mc2.group(1).capitalize()} {mc2.group(2).upper()}'

    # Core m (preservar capitalización original del sufijo, ej: 6Y75)
    mcm = re.match(r'(?:CORE\s+)?M(\d+[-\u2013]\S+)', ru)
    if mcm:
        mcm_orig = re.match(r'(?:core\s+)?m(\d+[-\u2013]\S+)', resto, re.IGNORECASE)
        if mcm_orig:
            mod   = re.sub(r'\u2013', '-', mcm_orig.group(1))
            nser  = re.match(r'(\d+)', mod).group(1)
            sufij = mod[len(nser):]
            return f'Intel Core m{nser}{sufij}'
        return f'Intel Core m{re.sub(chr(0x2013), "-", mcm.group(1))}'

    # Core Ultra
    mcu = re.match(r'(?:CORE\s+)?ULTRA\s+(\S+)\s+(\S+)', ru)
    if mcu:
        return f'Intel Core Ultra {mcu.group(1)} {mcu.group(2).upper()}'

    # Core i3 / i5 / i7 / i9
    mci = re.match(r'(?:CORE\s+)?(I\d)\s*[-\u2013]?\s*(\S+)', ru)
    if mci:
        serie  = mci.group(1).lower()
        modelo = re.sub(r'^[-\u2013]+', '', mci.group(2).upper())
        return f'Intel Core {serie}-{modelo}'

    # Celeron
    mcel = re.match(r'CELERON\s+(\S+)', ru)
    if mcel:
        return f'Intel Celeron {mcel.group(1).upper()}'

    # Pentium Gold / Silver
    mpen = re.match(r'PENTIUM\s+(GOLD\s+|SILVER\s+)?(\S+)', ru)
    if mpen:
        tipo   = (mpen.group(1).strip().capitalize() + ' ') if mpen.group(1) else ''
        modelo = mpen.group(2).upper()
        return f'Intel Pentium {tipo}{modelo}'

    # Xeon
    mxeon = re.match(r'XEON\s+(.*)', ru)
    if mxeon:
        return f'Intel Xeon {mxeon.group(1).strip().upper()}'

    # Fallback Intel
    partes = resto.split()
    return 'Intel ' + ' '.join(p.capitalize() for p in partes)


# ── Orden de prioridad para ordenar unidades de almacenamiento ─────────
_ORDEN_TIPO = {'NVME': 0, 'SSD': 1, 'EMMC': 2, 'HDD': 3, 'OTRO': 9}

# Aliases de tipo → tipo canónico
_ALIAS_TIPO = {
    # SSD
    'SSD': 'SSD', 'SOLIDO': 'SSD', 'SÓLIDO': 'SSD',
    'SOLID STATE': 'SSD', 'SOLID': 'SSD',
    # NVMe
    'NVME': 'NVMe', 'NVM': 'NVMe', 'M.2': 'NVMe', 'M2': 'NVMe',
    'PCIE': 'NVMe',
    # HDD
    'HDD': 'HDD', 'DISCO DURO': 'HDD', 'DISCO': 'HDD',
    'HARD DISK': 'HDD', 'HARD DRIVE': 'HDD', 'MECANICO': 'HDD',
    'MECÁNICO': 'HDD', 'HD': 'HDD',
    # eMMC
    'EMMC': 'eMMC', 'EMMC': 'eMMC',
}


def _normalizar_capacidad(texto):
    """
    Extrae y normaliza una capacidad de almacenamiento.
    Ejemplos: '500 gb' → '500GB', '1 tb' → '1TB', '1024mb' → '1024MB'
    Devuelve el string normalizado o None si no reconoce.
    """
    m = re.search(r'(\d+(?:[.,]\d+)?)\s*(TB|GB|MB)', texto.upper())
    if not m:
        return None
    numero = m.group(1).replace(',', '.')
    # Quitar decimales innecesarios (.0)
    if numero.endswith('.0'):
        numero = numero[:-2]
    unidad = m.group(2)
    return f'{numero}{unidad}'


def _parsear_unidad(texto):
    """
    Intenta extraer (tipo_canonico, capacidad_normalizada) de un fragmento
    como 'SSD 500GB', '500gb ssd', 'disco duro 1tb', etc.
    Devuelve (tipo, capacidad) o None si no reconoce.
    """
    t = texto.strip().upper()

    # Detectar tipo
    tipo_canon = None
    for alias, canon in sorted(_ALIAS_TIPO.items(), key=lambda x: -len(x[0])):
        if alias in t:
            tipo_canon = canon
            # Eliminar el alias del texto para buscar la capacidad
            t = t.replace(alias, ' ', 1)
            break

    # Detectar capacidad
    capacidad = _normalizar_capacidad(t)

    if tipo_canon and capacidad:
        return (tipo_canon, capacidad)
    if capacidad and not tipo_canon:
        # Solo capacidad sin tipo → asumir SSD si no hay contexto
        return ('SSD', capacidad)
    if tipo_canon and not capacidad:
        # Tipo sin capacidad → descartar
        return None
    return None


def normalizar_almacenamiento(valor):
    """
    Estandariza el campo de almacenamiento al formato 'TIPO CAPACIDADunidad'.
    Soporta múltiples unidades separadas por ',', '+', '/', ' y ', ' and '.

    Formato de salida:
      SSD 500GB
      SSD 1TB
      HDD 1TB
      NVMe 512GB
      eMMC 64GB
      SSD 1TB, HDD 1TB       ← varias unidades: SSD/NVMe primero, HDD al final

    Ejemplos de entrada reconocidos:
      'ssd 500 gb'            → 'SSD 500GB'
      '500gb ssd'             → 'SSD 500GB'
      '1tb hdd'               → 'HDD 1TB'
      'SSD 1TB + HDD 1TB'    → 'SSD 1TB, HDD 1TB'
      'hdd 240gb / ssd 128gb' → 'SSD 128GB, HDD 240GB'
      'disco duro 500gb'      → 'HDD 500GB'
      'solido 256gb'          → 'SSD 256GB'
      'm.2 512gb'             → 'NVMe 512GB'
    """
    if valor is None:
        return None
    v = str(valor).strip()
    if not v or v.upper() in ('NO ESPECIFICADO', 'NO ESPECIFICADA', 'N/A', ''):
        return None

    # Separar múltiples unidades por: coma, +, /, 'y', 'and'
    partes = re.split(r'[,+/]|\by\b|\band\b', v, flags=re.IGNORECASE)

    unidades = []
    for parte in partes:
        parte = parte.strip()
        if not parte:
            continue
        resultado = _parsear_unidad(parte)
        if resultado:
            unidades.append(resultado)

    if not unidades:
        # No se pudo parsear → devolver original limpio
        return v

    # Ordenar: NVMe primero, luego SSD, eMMC, HDD
    unidades.sort(key=lambda x: _ORDEN_TIPO.get(x[0].upper(), 9))

    # Eliminar duplicados exactos manteniendo orden
    vistos = set()
    resultado_final = []
    for tipo, cap in unidades:
        clave = f'{tipo} {cap}'
        if clave not in vistos:
            vistos.add(clave)
            resultado_final.append(clave)

    return ', '.join(resultado_final)



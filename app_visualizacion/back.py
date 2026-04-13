import psycopg2
from psycopg2 import sql
import logging
import time
import os
from functools import wraps
from utils import normalizar_procesador, normalizar_almacenamiento

logger = logging.getLogger(__name__)

def retry_on_connection_error(max_retries=3, delay=2):
    """
    Decorador para reintentar operaciones en caso de error de conexión
    """
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            last_exception = None
            for attempt in range(max_retries):
                try:
                    return func(*args, **kwargs)
                except (psycopg2.OperationalError, psycopg2.InterfaceError) as e:
                    last_exception = e
                    logger.warning(f"Error de conexión en {func.__name__} (intento {attempt + 1}/{max_retries}): {e}")
                    if attempt < max_retries - 1:
                        time.sleep(delay)
                        logger.info(f"Reintentando operación {func.__name__}...")
                    else:
                        logger.error(f"Falló {func.__name__} después de {max_retries} intentos")
                        raise
                except Exception as e:
                    # Otros errores no se reintentan
                    logger.error(f"Error no recuperable en {func.__name__}: {e}")
                    raise

            if last_exception:
                raise last_exception
        return wrapper
    return decorator

class InventarioDB:
    """Clase para gestionar la base de datos del inventario con conexiones directas"""

    def __init__(self, db_config):
        """
        Inicializa la clase con configuración de BD

        Args:
            db_config: Dict con user, password, host, dbname, port
        """
        self.db_config = db_config
        # NOTA: Las tablas deben crearse previamente con setup_database.py
        # No se crean aquí para evitar bloqueos en el inicio de la aplicación

        # Caché para datos que no cambian frecuentemente
        self._cache_secretarias = None
        self._cache_software = None

        # Corregir secuencias al iniciar para evitar conflictos de PRIMARY KEY
        self._sincronizar_secuencias()

    def _get_connection(self):
        """Crea una nueva conexión a la base de datos"""
        try:
            os.environ.setdefault('PGCLIENTENCODING', 'UTF8')

            conn = psycopg2.connect(
                user=self.db_config['user'],
                password=self.db_config['password'],
                host=self.db_config['host'],
                port=self.db_config['port'],
                database=self.db_config['dbname'],
                options="-c client_encoding=UTF8",
                sslmode='require',
                keepalives=1,
                keepalives_idle=30,
                keepalives_interval=10,
                keepalives_count=5,
                connect_timeout=15
            )

            conn.set_client_encoding('UTF8')
            return conn

        except Exception as e:
            logger.error(f"Error al crear conexión: {e}")
            raise

    def _close_connection(self, conn):
        """Cierra una conexión"""
        try:
            if conn:
                conn.close()
        except Exception as e:
            logger.error(f"Error al cerrar conexión: {e}")

    def _sincronizar_secuencias(self):
        """
        Corrige las secuencias SERIAL de las tablas para que apunten al siguiente
        ID libre. Esto evita errores de PRIMARY KEY duplicada cuando los datos
        fueron insertados manualmente especificando el ID.
        """
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()

            tablas = ['equipos', 'secretarias', 'software']
            for tabla in tablas:
                try:
                    cursor.execute(f"SELECT setval(pg_get_serial_sequence('{tabla}', 'id'), COALESCE(MAX(id), 0) + 1, false) FROM {tabla}")
                    logger.info(f"✓ Secuencia de '{tabla}' sincronizada")
                except Exception as e:
                    logger.warning(f"No se pudo sincronizar secuencia de '{tabla}': {e}")

            conn.commit()
        except Exception as e:
            logger.warning(f"Error al sincronizar secuencias (no crítico): {e}")
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    # ──────────────────────────────────────────────────────────────────
    # VALIDACIONES DE DUPLICADOS
    # ──────────────────────────────────────────────────────────────────

    def verificar_duplicados(self, placa=None, serial=None, mac=None, excluir_id=None):
        """
        Verifica si ya existen equipos con los valores dados.

        - placa  : solo se alerta si el equipo existente pertenece a la Alcaldía
                   (pertenece_alcaldia = 'Alcaldia').
        - serial : único globalmente (cualquier equipo).
        - mac    : única globalmente (cualquier equipo).
        - excluir_id : ID del equipo actual (para ediciones, se ignora ese registro).

        Devuelve una lista de dicts con los conflictos encontrados:
          [{'campo': ..., 'valor': ..., 'equipo_info': ...}, ...]
        """
        conflictos = []
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()

            # ── Placa (solo Alcaldía) ──────────────────────────────────
            if placa is not None:
                query = """
                    SELECT e.id,
                           COALESCE(e.placa::text, 'Sin placa'),
                           e.responsable,
                           s.nombre
                    FROM equipos e
                    LEFT JOIN secretarias s ON e.secretaria_id = s.id
                    WHERE e.placa = %s
                      AND LOWER(e.pertenece_alcaldia) = 'alcaldia'
                """
                params = [placa]
                if excluir_id:
                    query += " AND e.id != %s"
                    params.append(excluir_id)
                cursor.execute(query, params)
                for row in cursor.fetchall():
                    conflictos.append({
                        'campo': 'Placa',
                        'valor': str(placa),
                        'equipo_info': (
                            f"Placa {row[1]} — Responsable: {row[2] or 'N/A'}"
                            f" — Secretaría: {row[3] or 'N/A'} (ID: {row[0]})"
                        )
                    })

            # ── Serial (global) ────────────────────────────────────────
            if serial:
                query = """
                    SELECT e.id,
                           COALESCE(e.placa::text, 'Sin placa'),
                           e.responsable,
                           s.nombre,
                           e.serial
                    FROM equipos e
                    LEFT JOIN secretarias s ON e.secretaria_id = s.id
                    WHERE UPPER(TRIM(e.serial)) = UPPER(TRIM(%s))
                """
                params = [serial]
                if excluir_id:
                    query += " AND e.id != %s"
                    params.append(excluir_id)
                cursor.execute(query, params)
                for row in cursor.fetchall():
                    conflictos.append({
                        'campo': 'Serial',
                        'valor': serial,
                        'equipo_info': (
                            f"Serial {row[4]} — Placa: {row[1]}"
                            f" — Responsable: {row[2] or 'N/A'}"
                            f" — Secretaría: {row[3] or 'N/A'} (ID: {row[0]})"
                        )
                    })

            # ── MAC (global) ───────────────────────────────────────────
            if mac:
                query = """
                    SELECT e.id,
                           COALESCE(e.placa::text, 'Sin placa'),
                           e.responsable,
                           s.nombre,
                           e.mac
                    FROM equipos e
                    LEFT JOIN secretarias s ON e.secretaria_id = s.id
                    WHERE UPPER(TRIM(e.mac)) = UPPER(TRIM(%s))
                """
                params = [mac]
                if excluir_id:
                    query += " AND e.id != %s"
                    params.append(excluir_id)
                cursor.execute(query, params)
                for row in cursor.fetchall():
                    conflictos.append({
                        'campo': 'MAC',
                        'valor': mac,
                        'equipo_info': (
                            f"MAC {row[4]} — Placa: {row[1]}"
                            f" — Responsable: {row[2] or 'N/A'}"
                            f" — Secretaría: {row[3] or 'N/A'} (ID: {row[0]})"
                        )
                    })

        except Exception as e:
            logger.error(f"Error al verificar duplicados: {e}")
            raise
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

        return conflictos

    # CRUD - Equipos
    @retry_on_connection_error(max_retries=3, delay=2)
    def agregar_equipo(self, datos):
        """Agrega un nuevo equipo al inventario con reintentos automáticos"""
        conn = self._get_connection(); cursor = conn.cursor()
        try:
            # Validar formato MAC si está presente
            if datos.get('mac'):
                if not self._validar_mac(datos['mac']):
                    raise ValueError("Formato de dirección MAC inválido. Use formato: XX:XX:XX:XX:XX:XX")

            # Normalizar procesador
            if datos.get('procesador'):
                datos['procesador'] = normalizar_procesador(datos['procesador'])

            # Normalizar almacenamiento
            if datos.get('capacidad_almacenamiento'):
                datos['capacidad_almacenamiento'] = normalizar_almacenamiento(
                    datos['capacidad_almacenamiento'])

            # Si gráfica está vacía, usar "Integrada"
            if not datos.get('grafica'):
                datos['grafica'] = 'Integrada'

            # Insertar equipo
            cursor.execute("""
                INSERT INTO equipos 
                (placa, nombre_equipo, responsable, usuario, tipo, marca, procesador, ram, 
                capacidad_almacenamiento, grafica, mac, serial, capacidades, usabilidad, 
                fecha_fabricacion, sistema_operativo, secretaria_id, ubicacion, oficina, piso,
                conectividad, antivirus, windows_licenciado, version_office, office_licenciado, dominio, 
                estado_fisico, tiene_placa, pertenece_alcaldia, pertenece_a, tipo_usuario, uso_equipo, criticidad, observaciones)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                RETURNING id
            """, (
                datos.get('placa'),
                datos.get('nombre_equipo'),
                datos['responsable'],
                datos.get('usuario'),
                datos['tipo'],
                datos.get('marca'),
                datos.get('procesador'),
                datos.get('ram'),
                datos.get('capacidad_almacenamiento'),
                datos.get('grafica', 'Integrada'),
                datos.get('mac'),
                datos.get('serial'),
                datos.get('capacidades'),
                datos.get('usabilidad'),
                datos.get('fecha_fabricacion'),
                datos.get('sistema_operativo'),
                datos.get('secretaria_id'),
                datos.get('ubicacion'),
                datos.get('oficina'),
                datos.get('piso'),
                datos.get('conectividad'),
                datos.get('antivirus'),
                datos.get('windows_licenciado'),
                datos.get('version_office'),
                datos.get('office_licenciado'),
                datos.get('dominio'),
                datos.get('estado_fisico'),
                datos.get('tiene_placa'),
                datos.get('pertenece_alcaldia'),
                datos.get('pertenece_a'),
                datos.get('tipo_usuario'),
                datos.get('uso_equipo'),
                datos.get('criticidad'),
                datos.get('observaciones')
            ))

            equipo_id = cursor.fetchone()[0]

            # Asociar software
            if 'software_ids' in datos and datos['software_ids']:
                logger.info(f"Asociando {len(datos['software_ids'])} programas de software al equipo {equipo_id}")
                for software_id in datos['software_ids']:
                    logger.debug(f"Insertando software_id {software_id} para equipo_id {equipo_id}")
                    cursor.execute(
                        "INSERT INTO equipos_software (equipo_id, software_id) VALUES (%s, %s)",
                        (equipo_id, software_id)
                    )
            else:
                logger.info(f"No hay software para asociar al equipo {equipo_id}")

            conn.commit()
            logger.info(f"✓ Equipo agregado con ID: {equipo_id}")
            return equipo_id


        except Exception as e:
            if conn:
                conn.rollback()
            logger.error(f"Error al agregar equipo: {e}")
            raise
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    @retry_on_connection_error(max_retries=3, delay=2)
    def obtener_equipos(self):
        """Obtiene todos los equipos con sus datos relacionados con reintentos automáticos"""
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()

            # OPTIMIZACIÓN: Una sola consulta con agregación de software
            cursor.execute("""
                SELECT 
                    e.id,
                    COALESCE(e.placa::text, 'Sin placa') as placa,
                    e.nombre_equipo,
                    e.responsable,
                    e.usuario,
                    e.tipo,
                    e.marca,
                    e.procesador,
                    e.ram,
                    e.capacidad_almacenamiento,
                    e.grafica,
                    e.mac,
                    e.serial,
                    e.capacidades,
                    e.usabilidad,
                    e.fecha_fabricacion,
                    e.sistema_operativo,
                    s.nombre as secretaria,
                    e.ubicacion,
                    e.oficina,
                    e.piso,
                    e.conectividad,
                    e.antivirus,
                    e.windows_licenciado,
                    e.version_office,
                    e.office_licenciado,
                    e.dominio,
                    e.estado_fisico,
                    e.tiene_placa,
                    e.pertenece_alcaldia,
                    e.pertenece_a,
                    e.tipo_usuario,
                    e.uso_equipo,
                    e.criticidad,
                    e.observaciones,
                    e.fecha_registro,
                    COALESCE(
                        ARRAY_AGG(sw.nombre ORDER BY sw.nombre) FILTER (WHERE sw.nombre IS NOT NULL),
                        ARRAY[]::text[]
                    ) as software_list
                FROM equipos e
                LEFT JOIN secretarias s ON e.secretaria_id = s.id
                LEFT JOIN equipos_software es ON e.id = es.equipo_id
                LEFT JOIN software sw ON es.software_id = sw.id
                GROUP BY e.id, s.nombre
                ORDER BY 
                    CASE WHEN e.placa IS NULL THEN 1 ELSE 0 END,
                    e.placa
            """)

            equipos = []
            for row in cursor.fetchall():
                equipo = {
                    'id': row[0],
                    'placa': row[1],
                    'nombre_equipo': row[2],
                    'responsable': row[3],
                    'usuario': row[4],
                    'tipo': row[5],
                    'marca': row[6],
                    'procesador': row[7],
                    'ram': row[8],
                    'capacidad_almacenamiento': row[9],
                    'grafica': row[10],
                    'mac': row[11],
                    'serial': row[12],
                    'capacidades': row[13],
                    'usabilidad': row[14],
                    'fecha_fabricacion': row[15],
                    'sistema_operativo': row[16],
                    'secretaria': row[17],
                    'ubicacion': row[18],
                    'oficina': row[19],
                    'piso': row[20],
                    'conectividad': row[21],
                    'antivirus': row[22],
                    'windows_licenciado': row[23],
                    'version_office': row[24],
                    'office_licenciado': row[25],
                    'dominio': row[26],
                    'estado_fisico': row[27],
                    'tiene_placa': row[28],
                    'pertenece_alcaldia': row[29],
                    'pertenece_a': row[30],
                    'tipo_usuario': row[31],
                    'uso_equipo': row[32],
                    'criticidad': row[33],
                    'observaciones': row[34],
                    'fecha_registro': row[35],
                    'software': row[36] if row[36] else []  # Software ya viene agregado
                }

                equipos.append(equipo)

            logger.info(f"✓ {len(equipos)} equipos obtenidos en una sola consulta")
            return equipos

        except Exception as e:
            logger.error(f"Error al obtener equipos: {e}")
            raise
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    @retry_on_connection_error(max_retries=3, delay=2)
    def actualizar_equipo(self, equipo_id, datos):
        """Actualiza un equipo existente con reintentos automáticos"""
        conn = self._get_connection(); cursor = conn.cursor()
        try:
            # Validar formato MAC si está presente
            if datos.get('mac'):
                if not self._validar_mac(datos['mac']):
                    raise ValueError("Formato de dirección MAC inválido. Use formato: XX:XX:XX:XX:XX:XX")

            # Normalizar procesador
            if datos.get('procesador'):
                datos['procesador'] = normalizar_procesador(datos['procesador'])

            # Normalizar almacenamiento
            if datos.get('capacidad_almacenamiento'):
                datos['capacidad_almacenamiento'] = normalizar_almacenamiento(
                    datos['capacidad_almacenamiento'])

            # Si gráfica está vacía, usar "Integrada"
            if not datos.get('grafica'):
                datos['grafica'] = 'Integrada'

            cursor.execute("""
                UPDATE equipos SET
                    placa = %s,
                    nombre_equipo = %s,
                    responsable = %s,
                    usuario = %s,
                    tipo = %s,
                    marca = %s,
                    procesador = %s,
                    ram = %s,
                    capacidad_almacenamiento = %s,
                    grafica = %s,
                    mac = %s,
                    serial = %s,
                    capacidades = %s,
                    usabilidad = %s,
                    fecha_fabricacion = %s,
                    sistema_operativo = %s,
                    secretaria_id = %s,
                    ubicacion = %s,
                    oficina = %s,
                    piso = %s,
                    conectividad = %s,
                    antivirus = %s,
                    windows_licenciado = %s,
                    version_office = %s,
                    office_licenciado = %s,
                    dominio = %s,
                    estado_fisico = %s,
                    tiene_placa = %s,
                    pertenece_alcaldia = %s,
                    pertenece_a = %s,
                    tipo_usuario = %s,
                    uso_equipo = %s,
                    criticidad = %s,
                    observaciones = %s
                WHERE id = %s
            """, (
                datos.get('placa'),
                datos.get('nombre_equipo'),
                datos['responsable'],
                datos.get('usuario'),
                datos['tipo'],
                datos.get('marca'),
                datos.get('procesador'),
                datos.get('ram'),
                datos.get('capacidad_almacenamiento'),
                datos.get('grafica', 'Integrada'),
                datos.get('mac'),
                datos.get('serial'),
                datos.get('capacidades'),
                datos.get('usabilidad'),
                datos.get('fecha_fabricacion'),
                datos.get('sistema_operativo'),
                datos.get('secretaria_id'),
                datos.get('ubicacion'),
                datos.get('oficina'),
                datos.get('piso'),
                datos.get('conectividad'),
                datos.get('antivirus'),
                datos.get('windows_licenciado'),
                datos.get('version_office'),
                datos.get('office_licenciado'),
                datos.get('dominio'),
                datos.get('estado_fisico'),
                datos.get('tiene_placa'),
                datos.get('pertenece_alcaldia'),
                datos.get('pertenece_a'),
                datos.get('tipo_usuario'),
                datos.get('uso_equipo'),
                datos.get('criticidad'),
                datos.get('observaciones'),
                equipo_id
            ))

            # Actualizar software
            cursor.execute("DELETE FROM equipos_software WHERE equipo_id = %s", (equipo_id,))

            if 'software_ids' in datos and datos['software_ids']:
                for software_id in datos['software_ids']:
                    cursor.execute(
                        "INSERT INTO equipos_software (equipo_id, software_id) VALUES (%s, %s)",
                        (equipo_id, software_id)
                    )

            conn.commit()
            logger.info(f"✓ Equipo {equipo_id} actualizado")

        except Exception as e:
            conn.rollback()
            logger.error(f"Error al actualizar equipo: {e}")
            raise
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    @retry_on_connection_error(max_retries=3, delay=2)
    def eliminar_equipo(self, equipo_id):
        """Elimina un equipo del inventario con reintentos automáticos"""
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()
            cursor.execute("DELETE FROM equipos WHERE id = %s", (equipo_id,))
            conn.commit()
            logger.info(f"✓ Equipo {equipo_id} eliminado")

        except Exception as e:
            if conn:
                conn.rollback()
            logger.error(f"Error al eliminar equipo: {e}")
            raise
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    # Métodos auxiliares
    def obtener_procesadores_unicos(self):
        """
        Devuelve la lista de procesadores distintos ya registrados en la BD,
        ordenados alfabéticamente. Se usa para poblar el autocompletado del formulario.
        """
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()
            cursor.execute("""
                SELECT DISTINCT procesador
                FROM equipos
                WHERE procesador IS NOT NULL AND TRIM(procesador) <> ''
                ORDER BY procesador
            """)
            resultado = [row[0] for row in cursor.fetchall()]
            logger.info(f"✓ {len(resultado)} procesadores únicos obtenidos")
            return resultado
        except Exception as e:
            logger.error(f"Error al obtener procesadores únicos: {e}")
            return []
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    def obtener_secretarias(self, forzar_recarga=False):
        """Obtiene la lista de secretarías con caché opcional"""
        if self._cache_secretarias is not None and not forzar_recarga:
            return self._cache_secretarias

        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()
            cursor.execute("SELECT id, nombre FROM secretarias ORDER BY nombre")
            self._cache_secretarias = cursor.fetchall()
            logger.info(f"✓ {len(self._cache_secretarias)} secretarías cargadas en caché")
            return self._cache_secretarias
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    def obtener_software(self, forzar_recarga=False):
        """Obtiene la lista de software disponible con caché opcional"""
        if self._cache_software is not None and not forzar_recarga:
            return self._cache_software

        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()
            cursor.execute("SELECT id, nombre FROM software ORDER BY nombre")
            self._cache_software = cursor.fetchall()
            logger.info(f"✓ {len(self._cache_software)} programas cargados en caché")
            return self._cache_software
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    def agregar_software(self, nombre):
        """Agrega un nuevo software a la lista e invalida el caché"""
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()
            cursor.execute(
                "INSERT INTO software (nombre) VALUES (%s) ON CONFLICT (nombre) DO NOTHING RETURNING id",
                (nombre,)
            )
            result = cursor.fetchone()
            conn.commit()

            # Invalidar caché
            self._cache_software = None

            if result:
                logger.info(f"✓ Software '{nombre}' agregado - caché invalidado")
                return result[0]
            else:
                # Ya existe
                cursor.execute("SELECT id FROM software WHERE nombre = %s", (nombre,))
                return cursor.fetchone()[0]

        except Exception as e:
            if conn:
                conn.rollback()
            logger.error(f"Error al agregar software: {e}")
            raise
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    def obtener_software_equipo(self, equipo_id):
        """Obtiene los IDs de software de un equipo específico"""
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()
            cursor.execute(
                "SELECT software_id FROM equipos_software WHERE equipo_id = %s",
                (equipo_id,)
            )
            return [row[0] for row in cursor.fetchall()]
        finally:
            if cursor:
                cursor.close()
            if conn:
                self._close_connection(conn)

    # ──────────────────────────────────────────────────────────────────
    # PLANTILLAS DE EQUIPO
    # ──────────────────────────────────────────────────────────────────

    def obtener_plantillas(self):
        """Devuelve todas las plantillas ordenadas por nombre"""
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()
            cursor.execute("""
                SELECT id, nombre, tipo, marca, procesador, ram,
                       capacidad_almacenamiento, grafica,
                       sistema_operativo,
                       fecha_fabricacion
                FROM plantillas_equipo
                ORDER BY nombre
            """)
            cols = [d[0] for d in cursor.description]
            return [dict(zip(cols, row)) for row in cursor.fetchall()]
        finally:
            if cursor: cursor.close()
            if conn: self._close_connection(conn)

    def crear_plantilla(self, datos):
        """Crea una nueva plantilla con los campos fijos de especificaciones técnicas"""
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()
            cursor.execute("""
                INSERT INTO plantillas_equipo
                    (nombre, tipo, marca, procesador, ram,
                     capacidad_almacenamiento, grafica,
                     sistema_operativo,
                     fecha_fabricacion)
                VALUES
                    (%(nombre)s, %(tipo)s, %(marca)s, %(procesador)s, %(ram)s,
                     %(capacidad_almacenamiento)s, %(grafica)s,
                     %(sistema_operativo)s,
                     %(fecha_fabricacion)s)
                RETURNING id
            """, datos)
            new_id = cursor.fetchone()[0]
            conn.commit()
            logger.info(f"✓ Plantilla '{datos['nombre']}' creada con id={new_id}")
            return new_id
        except Exception as e:
            if conn: conn.rollback()
            logger.error(f"Error al crear plantilla: {e}")
            raise
        finally:
            if cursor: cursor.close()
            if conn: self._close_connection(conn)

    def eliminar_plantilla(self, plantilla_id):
        """Elimina una plantilla por ID"""
        conn = None
        cursor = None
        try:
            conn = self._get_connection()
            cursor = conn.cursor()
            cursor.execute("DELETE FROM plantillas_equipo WHERE id = %s", (plantilla_id,))
            conn.commit()
            logger.info(f"✓ Plantilla id={plantilla_id} eliminada")
        except Exception as e:
            if conn: conn.rollback()
            logger.error(f"Error al eliminar plantilla: {e}")
            raise
        finally:
            if cursor: cursor.close()
            if conn: self._close_connection(conn)

    def _validar_mac(self, mac):
        """Valida el formato de una dirección MAC"""
        import re
        # Formato: XX:XX:XX:XX:XX:XX (donde X es un dígito hexadecimal)
        patron = r'^([0-9A-Fa-f]{2}[:-]){5}([0-9A-Fa-f]{2})$'
        return re.match(patron, mac) is not None


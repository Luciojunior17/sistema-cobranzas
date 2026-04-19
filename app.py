from flask import Flask, render_template, request, redirect, url_for, flash, send_file
from flask_sqlalchemy import SQLAlchemy
from flask_login import (
    LoginManager, UserMixin, login_user, login_required,
    logout_user, current_user
)
from flask_migrate import Migrate
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.utils import secure_filename
from datetime import datetime, date
from calendar import monthrange
from io import BytesIO
from collections import defaultdict
from urllib.parse import quote
import os
import shutil
import secrets

from openpyxl import Workbook
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

app = Flask(__name__)
app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1, x_host=1)

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")
UPLOAD_DIR = os.path.join(STATIC_DIR, "uploads")
BACKUP_DIR = os.path.join(BASE_DIR, "backups")
DB_PATH = os.path.join(BASE_DIR, "sistema_cobranzas.db")

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(BACKUP_DIR, exist_ok=True)

ALLOWED_IMAGE_EXTENSIONS = {"png", "jpg", "jpeg", "webp"}

app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", "dev-secret-change-this")

database_url = os.getenv("DATABASE_URL", "").strip()
if database_url:
    if database_url.startswith("postgres://"):
        database_url = database_url.replace("postgres://", "postgresql+psycopg://", 1)
    elif database_url.startswith("postgresql://"):
        database_url = database_url.replace("postgresql://", "postgresql+psycopg://", 1)
    app.config["SQLALCHEMY_DATABASE_URI"] = database_url
else:
    app.config["SQLALCHEMY_DATABASE_URI"] = f"sqlite:///{DB_PATH}"

app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db = SQLAlchemy(app)
migrate = Migrate(app, db)

login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = "login"
login_manager.login_message = "Debes iniciar sesión para acceder."
login_manager.login_message_category = "warning"


# =========================
# MODELOS
# =========================

class Usuario(UserMixin, db.Model):
    __tablename__ = "usuarios"

    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(120), nullable=False)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    rol = db.Column(db.String(20), nullable=False, default="operador")  # admin / operador / consulta
    activo = db.Column(db.Boolean, nullable=False, default=True)
    reset_token = db.Column(db.String(120), unique=True)
    creado_en = db.Column(db.DateTime, default=datetime.utcnow)

    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)

    def es_admin(self):
        return self.rol == "admin"

    def puede_editar(self):
        return self.rol in ["admin", "operador"]


class Cliente(db.Model):
    __tablename__ = "clientes"

    id = db.Column(db.Integer, primary_key=True)
    nombre_razon_social = db.Column(db.String(200), nullable=False)
    ruc = db.Column(db.String(50), nullable=False, unique=True)
    telefono = db.Column(db.String(50))
    email = db.Column(db.String(120))
    direccion = db.Column(db.String(255))
    valor_mensual = db.Column(db.Float, nullable=False, default=0)
    dia_vencimiento = db.Column(db.Integer, nullable=False, default=10)
    estado = db.Column(db.String(20), nullable=False, default="activo")
    observaciones = db.Column(db.Text)
    creado_en = db.Column(db.DateTime, default=datetime.utcnow)

    mensualidades = db.relationship("Mensualidad", backref="cliente", lazy=True, cascade="all, delete-orphan")
    extras = db.relationship("ServicioExtra", backref="cliente", lazy=True, cascade="all, delete-orphan")


class Mensualidad(db.Model):
    __tablename__ = "mensualidades"

    id = db.Column(db.Integer, primary_key=True)
    cliente_id = db.Column(db.Integer, db.ForeignKey("clientes.id"), nullable=False)
    competencia = db.Column(db.String(7), nullable=False)  # YYYY-MM
    valor = db.Column(db.Float, nullable=False, default=0)
    fecha_vencimiento = db.Column(db.Date, nullable=False)
    estado = db.Column(db.String(20), nullable=False, default="pendiente")  # pendiente / pagado / atrasado
    fecha_pago = db.Column(db.Date)
    forma_pago = db.Column(db.String(50))
    observacion = db.Column(db.Text)
    creado_en = db.Column(db.DateTime, default=datetime.utcnow)

    __table_args__ = (
        db.UniqueConstraint("cliente_id", "competencia", name="uq_cliente_competencia"),
    )


class ServicioExtra(db.Model):
    __tablename__ = "servicios_extra"

    id = db.Column(db.Integer, primary_key=True)
    cliente_id = db.Column(db.Integer, db.ForeignKey("clientes.id"), nullable=False)
    descripcion = db.Column(db.String(255), nullable=False)
    fecha_servicio = db.Column(db.Date, nullable=False, default=date.today)
    fecha_vencimiento = db.Column(db.Date, nullable=False, default=date.today)
    valor = db.Column(db.Float, nullable=False, default=0)
    estado = db.Column(db.String(20), nullable=False, default="pendiente")
    fecha_pago = db.Column(db.Date)
    forma_pago = db.Column(db.String(50))
    observacion = db.Column(db.Text)
    creado_en = db.Column(db.DateTime, default=datetime.utcnow)


class Configuracion(db.Model):
    __tablename__ = "configuracion"

    id = db.Column(db.Integer, primary_key=True)
    nombre_estudio = db.Column(db.String(150), nullable=False, default="Estudio Contable")
    mensaje_whatsapp = db.Column(
        db.Text,
        nullable=False,
        default="Hola, {cliente}. Le recordamos su pago pendiente por Gs. {valor}, con vencimiento {vencimiento}."
    )
    logo_filename = db.Column(db.String(255))


class Auditoria(db.Model):
    __tablename__ = "auditoria"

    id = db.Column(db.Integer, primary_key=True)
    usuario_nombre = db.Column(db.String(120))
    accion = db.Column(db.String(255), nullable=False)
    detalle = db.Column(db.Text)
    fecha = db.Column(db.DateTime, default=datetime.utcnow)


class Notificacion(db.Model):
    __tablename__ = "notificaciones"

    id = db.Column(db.Integer, primary_key=True)
    titulo = db.Column(db.String(150), nullable=False)
    mensaje = db.Column(db.Text, nullable=False)
    leida = db.Column(db.Boolean, nullable=False, default=False)
    creada_en = db.Column(db.DateTime, default=datetime.utcnow)


@login_manager.user_loader
def load_user(user_id):
    return Usuario.query.get(int(user_id))


# =========================
# AUXILIARES
# =========================

def allowed_image(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_IMAGE_EXTENSIONS


def parse_date(date_str, default=None):
    try:
        return datetime.strptime(date_str, "%Y-%m-%d").date()
    except Exception:
        return default


def formato_gs(valor):
    return f"{valor:,.0f}".replace(",", ".")


def generar_link_whatsapp(telefono, mensaje):
    if not telefono:
        return None
    numero = "".join(ch for ch in telefono if ch.isdigit())
    if not numero:
        return None
    return f"https://wa.me/{numero}?text={quote(mensaje)}"


def obtener_fecha_vencimiento(anio: int, mes: int, dia: int) -> date:
    ultimo_dia = monthrange(anio, mes)[1]
    dia_ajustado = min(dia, ultimo_dia)
    return date(anio, mes, dia_ajustado)


def actualizar_estados_vencidos():
    hoy = date.today()

    mensualidades = Mensualidad.query.filter(
        Mensualidad.estado == "pendiente",
        Mensualidad.fecha_vencimiento < hoy
    ).all()

    for item in mensualidades:
        item.estado = "atrasado"

    extras = ServicioExtra.query.filter(
        ServicioExtra.estado == "pendiente",
        ServicioExtra.fecha_vencimiento < hoy
    ).all()

    for item in extras:
        item.estado = "atrasado"

    db.session.commit()


def require_admin():
    if not current_user.is_authenticated or not current_user.es_admin():
        flash("No tienes permiso para acceder a esta sección.", "danger")
        return False
    return True


def require_edit_permission():
    if not current_user.is_authenticated or not current_user.puede_editar():
        flash("No tienes permiso para modificar registros.", "danger")
        return False
    return True


def registrar_auditoria(accion, detalle=""):
    try:
        nombre_usuario = current_user.nombre if current_user.is_authenticated else "Sistema"
        registro = Auditoria(
            usuario_nombre=nombre_usuario,
            accion=accion,
            detalle=detalle
        )
        db.session.add(registro)
        db.session.commit()
    except Exception:
        db.session.rollback()


def crear_notificacion(titulo, mensaje):
    try:
        existente = Notificacion.query.filter_by(
            titulo=titulo,
            mensaje=mensaje,
            leida=False
        ).first()

        if not existente:
            notif = Notificacion(titulo=titulo, mensaje=mensaje)
            db.session.add(notif)
            db.session.commit()
    except Exception:
        db.session.rollback()


def generar_token_reset():
    return secrets.token_urlsafe(32)


def generar_backup_archivo():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_name = f"backup_{timestamp}.db"
    backup_path = os.path.join(BACKUP_DIR, backup_name)

    db.session.commit()
    if os.path.exists(DB_PATH):
        shutil.copy2(DB_PATH, backup_path)

    return backup_path


def crear_usuarios_iniciales():
    admin = Usuario.query.filter_by(email="admin@admin.com").first()
    if not admin:
        admin = Usuario(nombre="Administrador", email="admin@admin.com", rol="admin", activo=True)
        admin.set_password("123456")
        db.session.add(admin)

    lari = Usuario.query.filter_by(email="lari@admin.com").first()
    if not lari:
        lari = Usuario(nombre="Lari", email="lari@admin.com", rol="admin", activo=True)
        lari.set_password("123456")
        db.session.add(lari)

    config = Configuracion.query.first()
    if not config:
        config = Configuracion(
            nombre_estudio="Estudio Contable Lari",
            mensaje_whatsapp="Hola, {cliente}. Le recordamos su pago pendiente por Gs. {valor}, con vencimiento {vencimiento}."
        )
        db.session.add(config)

    db.session.commit()


@app.context_processor
def inject_globals():
    config = Configuracion.query.first()
    unread_notifications = Notificacion.query.filter_by(leida=False).count() if current_user.is_authenticated else 0
    return {
        "config_global": config,
        "unread_notifications": unread_notifications
    }


# =========================
# ROTAS GERAIS
# =========================

@app.route("/")
def index():
    if current_user.is_authenticated:
        return redirect(url_for("dashboard"))
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        email = request.form.get("email", "").strip()
        password = request.form.get("password", "").strip()

        usuario = Usuario.query.filter_by(email=email).first()

        if usuario and usuario.activo and usuario.check_password(password):
            login_user(usuario)
            flash("Inicio de sesión exitoso.", "success")
            return redirect(url_for("dashboard"))

        flash("Correo o contraseña incorrectos.", "danger")

    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    flash("Sesión cerrada correctamente.", "info")
    return redirect(url_for("login"))


@app.route("/cambiar-clave", methods=["GET", "POST"])
@login_required
def cambiar_clave():
    if request.method == "POST":
        actual = request.form.get("clave_actual", "").strip()
        nueva = request.form.get("clave_nueva", "").strip()
        confirmar = request.form.get("confirmar_clave", "").strip()

        if not current_user.check_password(actual):
            flash("La contraseña actual no es correcta.", "danger")
            return redirect(url_for("cambiar_clave"))

        if len(nueva) < 6:
            flash("La nueva contraseña debe tener al menos 6 caracteres.", "danger")
            return redirect(url_for("cambiar_clave"))

        if nueva != confirmar:
            flash("La confirmación no coincide.", "danger")
            return redirect(url_for("cambiar_clave"))

        usuario = Usuario.query.get(current_user.id)
        usuario.set_password(nueva)
        db.session.commit()
        registrar_auditoria("Cambió contraseña", f"Usuario: {usuario.email}")
        flash("Contraseña actualizada correctamente.", "success")
        return redirect(url_for("dashboard"))

    return render_template("cambiar_clave.html")


@app.route("/dashboard")
@login_required
def dashboard():
    actualizar_estados_vencidos()

    hoy = date.today()
    competencia_actual = hoy.strftime("%Y-%m")

    vencen_hoy_mensualidades = Mensualidad.query.filter(
        Mensualidad.fecha_vencimiento == hoy,
        Mensualidad.estado.in_(["pendiente", "atrasado"])
    ).all()

    vencen_hoy_extras = ServicioExtra.query.filter(
        ServicioExtra.fecha_vencimiento == hoy,
        ServicioExtra.estado.in_(["pendiente", "atrasado"])
    ).all()

    if vencen_hoy_mensualidades:
        crear_notificacion(
            "Mensualidades con vencimiento hoy",
            f"Hay {len(vencen_hoy_mensualidades)} mensualidades con vencimiento hoy."
        )

    if vencen_hoy_extras:
        crear_notificacion(
            "Servicios extra con vencimiento hoy",
            f"Hay {len(vencen_hoy_extras)} servicios extra con vencimiento hoy."
        )

    total_clientes_activos = Cliente.query.filter_by(estado="activo").count()

    mensualidades_mes = Mensualidad.query.filter(
        Mensualidad.competencia == competencia_actual
    ).all()

    extras_mes = ServicioExtra.query.filter(
        db.extract("year", ServicioExtra.fecha_servicio) == hoy.year,
        db.extract("month", ServicioExtra.fecha_servicio) == hoy.month
    ).all()

    total_mensualidades_pendientes = sum(m.valor for m in mensualidades_mes if m.estado in ["pendiente", "atrasado"])
    total_mensualidades_pagadas = sum(m.valor for m in mensualidades_mes if m.estado == "pagado")
    total_extras_pendientes = sum(e.valor for e in extras_mes if e.estado in ["pendiente", "atrasado"])
    total_extras_pagados = sum(e.valor for e in extras_mes if e.estado == "pagado")

    total_pendiente = total_mensualidades_pendientes + total_extras_pendientes
    total_pagado = total_mensualidades_pagadas + total_extras_pagados

    proximos_vencimientos = Mensualidad.query.filter(
        Mensualidad.estado.in_(["pendiente", "atrasado"])
    ).order_by(Mensualidad.fecha_vencimiento.asc()).limit(8).all()

    extras_por_vencer = ServicioExtra.query.filter(
        ServicioExtra.estado.in_(["pendiente", "atrasado"])
    ).order_by(ServicioExtra.fecha_vencimiento.asc()).limit(8).all()

    return render_template(
        "dashboard.html",
        competencia_actual=competencia_actual,
        total_clientes_activos=total_clientes_activos,
        total_pendiente=total_pendiente,
        total_pagado=total_pagado,
        total_mensualidades_pendientes=total_mensualidades_pendientes,
        total_mensualidades_pagadas=total_mensualidades_pagadas,
        total_extras_pendientes=total_extras_pendientes,
        total_extras_pagados=total_extras_pagados,
        vencimientos_hoy=vencen_hoy_mensualidades,
        extras_hoy=vencen_hoy_extras,
        proximos_vencimientos=proximos_vencimientos,
        extras_por_vencer=extras_por_vencer
    )


@app.route("/backup")
@login_required
def backup():
    try:
        backup_path = generar_backup_archivo()
        registrar_auditoria("Generó backup manual", backup_path)
        return send_file(
            backup_path,
            as_attachment=True,
            download_name=os.path.basename(backup_path)
        )
    except Exception as e:
        flash(f"Error al generar backup: {e}", "danger")
        return redirect(url_for("dashboard"))


# =========================
# BUSCA / NOTIF / AUDITORIA
# =========================

@app.route("/buscar")
@login_required
def buscar():
    q = request.args.get("q", "").strip()

    clientes = []
    mensualidades = []
    extras = []

    if q:
        clientes = Cliente.query.filter(
            db.or_(
                Cliente.nombre_razon_social.ilike(f"%{q}%"),
                Cliente.ruc.ilike(f"%{q}%"),
                Cliente.telefono.ilike(f"%{q}%")
            )
        ).limit(20).all()

        mensualidades = Mensualidad.query.join(Cliente).filter(
            db.or_(
                Cliente.nombre_razon_social.ilike(f"%{q}%"),
                Mensualidad.competencia.ilike(f"%{q}%"),
                Mensualidad.estado.ilike(f"%{q}%")
            )
        ).limit(20).all()

        extras = ServicioExtra.query.join(Cliente).filter(
            db.or_(
                Cliente.nombre_razon_social.ilike(f"%{q}%"),
                ServicioExtra.descripcion.ilike(f"%{q}%"),
                ServicioExtra.estado.ilike(f"%{q}%")
            )
        ).limit(20).all()

    return render_template(
        "buscar.html",
        q=q,
        clientes=clientes,
        mensualidades=mensualidades,
        extras=extras
    )


@app.route("/notificaciones")
@login_required
def notificaciones():
    lista = Notificacion.query.order_by(Notificacion.creada_en.desc()).all()
    return render_template("notificaciones.html", notificaciones=lista)


@app.route("/notificaciones/leida/<int:notificacion_id>", methods=["POST"])
@login_required
def marcar_notificacion_leida(notificacion_id):
    notif = Notificacion.query.get_or_404(notificacion_id)
    notif.leida = True
    db.session.commit()
    return redirect(url_for("notificaciones"))


@app.route("/auditoria")
@login_required
def auditoria():
    if not require_admin():
        return redirect(url_for("dashboard"))

    registros = Auditoria.query.order_by(Auditoria.fecha.desc()).limit(300).all()
    return render_template("auditoria.html", registros=registros)


# =========================
# USUARIOS
# =========================

@app.route("/usuarios")
@login_required
def usuarios():
    if not require_admin():
        return redirect(url_for("dashboard"))

    lista = Usuario.query.order_by(Usuario.nombre.asc()).all()
    return render_template("usuarios.html", usuarios=lista)


@app.route("/usuarios/nuevo", methods=["GET", "POST"])
@login_required
def nuevo_usuario():
    if not require_admin():
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        try:
            nombre = request.form.get("nombre", "").strip()
            email = request.form.get("email", "").strip()
            clave = request.form.get("clave", "").strip()
            rol = request.form.get("rol", "operador").strip()
            activo = request.form.get("activo") == "on"

            if not nombre or not email or not clave:
                flash("Nombre, correo y contraseña son obligatorios.", "danger")
                return redirect(url_for("nuevo_usuario"))

            existente = Usuario.query.filter_by(email=email).first()
            if existente:
                flash("Ya existe un usuario con ese correo.", "danger")
                return redirect(url_for("nuevo_usuario"))

            usuario = Usuario(
                nombre=nombre,
                email=email,
                rol=rol,
                activo=activo
            )
            usuario.set_password(clave)
            db.session.add(usuario)
            db.session.commit()
            registrar_auditoria("Creó usuario", f"Usuario: {usuario.email}")

            flash("Usuario creado correctamente.", "success")
            return redirect(url_for("usuarios"))
        except Exception as e:
            db.session.rollback()
            flash(f"Error al crear usuario: {e}", "danger")

    return render_template("usuario_form.html", usuario=None)


@app.route("/usuarios/editar/<int:usuario_id>", methods=["GET", "POST"])
@login_required
def editar_usuario(usuario_id):
    if not require_admin():
        return redirect(url_for("dashboard"))

    usuario = Usuario.query.get_or_404(usuario_id)

    if request.method == "POST":
        try:
            usuario.nombre = request.form.get("nombre", "").strip()
            usuario.email = request.form.get("email", "").strip()
            usuario.rol = request.form.get("rol", "operador").strip()
            usuario.activo = request.form.get("activo") == "on"

            nueva_clave = request.form.get("clave", "").strip()
            if nueva_clave:
                usuario.set_password(nueva_clave)

            db.session.commit()
            registrar_auditoria("Editó usuario", f"Usuario: {usuario.email}")
            flash("Usuario actualizado correctamente.", "success")
            return redirect(url_for("usuarios"))
        except Exception as e:
            db.session.rollback()
            flash(f"Error al actualizar usuario: {e}", "danger")

    return render_template("usuario_form.html", usuario=usuario)


@app.route("/usuarios/reset/<int:usuario_id>", methods=["POST"])
@login_required
def reset_usuario(usuario_id):
    if not require_admin():
        return redirect(url_for("dashboard"))

    usuario = Usuario.query.get_or_404(usuario_id)
    usuario.reset_token = generar_token_reset()
    db.session.commit()

    registrar_auditoria("Generó reset de contraseña", f"Usuario: {usuario.email}")
    flash("Token de recuperación generado correctamente.", "success")
    return redirect(url_for("usuarios"))


@app.route("/reset-password/<token>", methods=["GET", "POST"])
def reset_password(token):
    usuario = Usuario.query.filter_by(reset_token=token).first_or_404()

    if request.method == "POST":
        nueva = request.form.get("nueva_clave", "").strip()
        confirmar = request.form.get("confirmar_clave", "").strip()

        if len(nueva) < 6:
            flash("La nueva contraseña debe tener al menos 6 caracteres.", "danger")
            return redirect(request.url)

        if nueva != confirmar:
            flash("La confirmación no coincide.", "danger")
            return redirect(request.url)

        usuario.set_password(nueva)
        usuario.reset_token = None
        db.session.commit()
        registrar_auditoria("Reseteó contraseña", f"Usuario: {usuario.email}")

        flash("Contraseña restablecida correctamente.", "success")
        return redirect(url_for("login"))

    return render_template("reset_password.html", usuario=usuario)


# =========================
# CONFIGURACION
# =========================

@app.route("/configuracion", methods=["GET", "POST"])
@login_required
def configuracion():
    if not require_admin():
        return redirect(url_for("dashboard"))

    config = Configuracion.query.first()

    if request.method == "POST":
        try:
            config.nombre_estudio = request.form.get("nombre_estudio", "").strip()
            config.mensaje_whatsapp = request.form.get("mensaje_whatsapp", "").strip()

            logo = request.files.get("logo")
            if logo and logo.filename:
                if allowed_image(logo.filename):
                    filename = secure_filename(logo.filename)
                    filename = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{filename}"
                    save_path = os.path.join(UPLOAD_DIR, filename)
                    logo.save(save_path)
                    config.logo_filename = filename
                else:
                    flash("Formato de logo no permitido. Usa PNG, JPG, JPEG o WEBP.", "danger")
                    return redirect(url_for("configuracion"))

            db.session.commit()
            registrar_auditoria("Actualizó configuración", config.nombre_estudio)
            flash("Configuración actualizada correctamente.", "success")
            return redirect(url_for("configuracion"))
        except Exception as e:
            db.session.rollback()
            flash(f"Error al guardar configuración: {e}", "danger")

    return render_template("configuracion.html", config=config)


# =========================
# CLIENTES
# =========================

@app.route("/clientes")
@login_required
def clientes():
    busqueda = request.args.get("q", "").strip()

    query = Cliente.query
    if busqueda:
        query = query.filter(
            db.or_(
                Cliente.nombre_razon_social.ilike(f"%{busqueda}%"),
                Cliente.ruc.ilike(f"%{busqueda}%")
            )
        )

    clientes_lista = query.order_by(Cliente.nombre_razon_social.asc()).all()
    return render_template("clientes.html", clientes=clientes_lista, busqueda=busqueda)


@app.route("/clientes/nuevo", methods=["GET", "POST"])
@login_required
def nuevo_cliente():
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        nombre_razon_social = request.form.get("nombre_razon_social", "").strip()
        ruc = request.form.get("ruc", "").strip()

        if not nombre_razon_social or not ruc:
            flash("Nombre/Razón Social y RUC son obligatorios.", "danger")
            return redirect(url_for("nuevo_cliente"))

        existente = Cliente.query.filter_by(ruc=ruc).first()
        if existente:
            flash("Ya existe un cliente con ese RUC.", "danger")
            return redirect(url_for("nuevo_cliente"))

        try:
            cliente = Cliente(
                nombre_razon_social=nombre_razon_social,
                ruc=ruc,
                telefono=request.form.get("telefono", "").strip(),
                email=request.form.get("email", "").strip(),
                direccion=request.form.get("direccion", "").strip(),
                valor_mensual=float(request.form.get("valor_mensual", "0").strip()),
                dia_vencimiento=int(request.form.get("dia_vencimiento", "10").strip()),
                estado=request.form.get("estado", "activo").strip(),
                observaciones=request.form.get("observaciones", "").strip()
            )
            db.session.add(cliente)
            db.session.commit()
            registrar_auditoria("Creó cliente", f"Cliente: {cliente.nombre_razon_social} - RUC: {cliente.ruc}")

            flash("Cliente creado correctamente.", "success")
            return redirect(url_for("clientes"))
        except Exception as e:
            db.session.rollback()
            flash(f"Error al crear cliente: {e}", "danger")

    return render_template("cliente_form.html", cliente=None)


@app.route("/clientes/editar/<int:cliente_id>", methods=["GET", "POST"])
@login_required
def editar_cliente(cliente_id):
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    cliente = Cliente.query.get_or_404(cliente_id)

    if request.method == "POST":
        nuevo_ruc = request.form.get("ruc", "").strip()

        if nuevo_ruc != cliente.ruc:
            existente = Cliente.query.filter_by(ruc=nuevo_ruc).first()
            if existente:
                flash("Ya existe otro cliente con ese RUC.", "danger")
                return redirect(url_for("editar_cliente", cliente_id=cliente.id))

        try:
            cliente.nombre_razon_social = request.form.get("nombre_razon_social", "").strip()
            cliente.ruc = nuevo_ruc
            cliente.telefono = request.form.get("telefono", "").strip()
            cliente.email = request.form.get("email", "").strip()
            cliente.direccion = request.form.get("direccion", "").strip()
            cliente.valor_mensual = float(request.form.get("valor_mensual", "0").strip())
            cliente.dia_vencimiento = int(request.form.get("dia_vencimiento", "10").strip())
            cliente.estado = request.form.get("estado", "activo").strip()
            cliente.observaciones = request.form.get("observaciones", "").strip()

            db.session.commit()
            registrar_auditoria("Editó cliente", f"Cliente: {cliente.nombre_razon_social}")
            flash("Cliente actualizado correctamente.", "success")
            return redirect(url_for("clientes"))
        except Exception as e:
            db.session.rollback()
            flash(f"Error al actualizar cliente: {e}", "danger")

    return render_template("cliente_form.html", cliente=cliente)


@app.route("/clientes/detalle/<int:cliente_id>")
@login_required
def detalle_cliente(cliente_id):
    actualizar_estados_vencidos()
    cliente = Cliente.query.get_or_404(cliente_id)

    mensualidades = Mensualidad.query.filter_by(cliente_id=cliente.id).order_by(Mensualidad.competencia.desc()).all()
    extras = ServicioExtra.query.filter_by(cliente_id=cliente.id).order_by(ServicioExtra.fecha_servicio.desc()).all()

    total_pendiente_mensualidades = sum(m.valor for m in mensualidades if m.estado in ["pendiente", "atrasado"])
    total_pendiente_extras = sum(e.valor for e in extras if e.estado in ["pendiente", "atrasado"])
    total_pagado_mensualidades = sum(m.valor for m in mensualidades if m.estado == "pagado")
    total_pagado_extras = sum(e.valor for e in extras if e.estado == "pagado")

    return render_template(
        "cliente_detalle.html",
        cliente=cliente,
        mensualidades=mensualidades,
        extras=extras,
        total_pendiente_mensualidades=total_pendiente_mensualidades,
        total_pendiente_extras=total_pendiente_extras,
        total_pagado_mensualidades=total_pagado_mensualidades,
        total_pagado_extras=total_pagado_extras
    )


@app.route("/clientes/eliminar/<int:cliente_id>", methods=["POST"])
@login_required
def eliminar_cliente(cliente_id):
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    cliente = Cliente.query.get_or_404(cliente_id)
    try:
        nombre = cliente.nombre_razon_social
        db.session.delete(cliente)
        db.session.commit()
        registrar_auditoria("Eliminó cliente", f"Cliente: {nombre}")
        flash("Cliente eliminado correctamente.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Error al eliminar cliente: {e}", "danger")
    return redirect(url_for("clientes"))


# =========================
# MENSUALIDADES
# =========================

@app.route("/mensualidades")
@login_required
def mensualidades():
    actualizar_estados_vencidos()

    competencia = request.args.get("competencia", date.today().strftime("%Y-%m"))
    estado = request.args.get("estado", "").strip()
    cliente_id = request.args.get("cliente_id", "").strip()

    query = Mensualidad.query.join(Cliente).filter(Mensualidad.competencia == competencia)

    if estado:
        query = query.filter(Mensualidad.estado == estado)

    if cliente_id:
        query = query.filter(Mensualidad.cliente_id == int(cliente_id))

    lista = query.order_by(Mensualidad.fecha_vencimiento.asc()).all()
    total = sum(item.valor for item in lista)

    clientes_lista = Cliente.query.order_by(Cliente.nombre_razon_social.asc()).all()
    total_pagado = sum(item.valor for item in lista if item.estado == "pagado")
    total_pendiente = sum(item.valor for item in lista if item.estado in ["pendiente", "atrasado"])

    return render_template(
        "mensualidades.html",
        mensualidades=lista,
        competencia=competencia,
        estado=estado,
        total=total,
        clientes=clientes_lista,
        cliente_id=cliente_id,
        total_pagado=total_pagado,
        total_pendiente=total_pendiente
    )


@app.route("/mensualidades/generar", methods=["POST"])
@login_required
def generar_mensualidades():
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    competencia = request.form.get("competencia", "").strip()

    if not competencia or len(competencia) != 7:
        flash("Competencia inválida. Usa el formato YYYY-MM.", "danger")
        return redirect(url_for("mensualidades"))

    try:
        anio, mes = map(int, competencia.split("-"))
    except ValueError:
        flash("Competencia inválida.", "danger")
        return redirect(url_for("mensualidades"))

    clientes_activos = Cliente.query.filter_by(estado="activo").all()
    creadas = 0
    omitidas = 0

    for cliente in clientes_activos:
        existente = Mensualidad.query.filter_by(cliente_id=cliente.id, competencia=competencia).first()
        if existente:
            omitidas += 1
            continue

        fecha_vencimiento = obtener_fecha_vencimiento(anio, mes, cliente.dia_vencimiento)
        mensualidad = Mensualidad(
            cliente_id=cliente.id,
            competencia=competencia,
            valor=cliente.valor_mensual,
            fecha_vencimiento=fecha_vencimiento,
            estado="pendiente"
        )
        db.session.add(mensualidad)
        creadas += 1

    db.session.commit()
    registrar_auditoria("Generó mensualidades", f"Competencia: {competencia}, creadas: {creadas}")
    flash(f"Mensualidades generadas: {creadas}. Omitidas: {omitidas}.", "success")
    return redirect(url_for("mensualidades", competencia=competencia))

@app.route("/mensualidades/eliminar/<int:mensualidad_id>", methods=["POST"])
@login_required
def eliminar_mensualidad(mensualidad_id):
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    mensualidad = Mensualidad.query.get_or_404(mensualidad_id)
    competencia = mensualidad.competencia

    try:
        detalle = f"{mensualidad.cliente.nombre_razon_social} - {mensualidad.competencia}"
        db.session.delete(mensualidad)
        db.session.commit()
        registrar_auditoria("Eliminó mensualidad", detalle)
        flash("Mensualidad eliminada correctamente.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Error al eliminar mensualidad: {e}", "danger")

    return redirect(url_for("mensualidades", competencia=competencia))


@app.route("/mensualidades/pagar/<int:mensualidad_id>", methods=["POST"])
@login_required
def pagar_mensualidad(mensualidad_id):
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    mensualidad = Mensualidad.query.get_or_404(mensualidad_id)
    try:
        mensualidad.estado = "pagado"
        mensualidad.fecha_pago = date.today()
        mensualidad.forma_pago = request.form.get("forma_pago", "Efectivo").strip()
        mensualidad.observacion = request.form.get("observacion", "").strip()
        db.session.commit()
        registrar_auditoria("Registró pago de mensualidad", f"Mensualidad ID: {mensualidad.id}")
        flash("Mensualidad marcada como pagada.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Error al registrar pago: {e}", "danger")
    return redirect(url_for("mensualidades", competencia=mensualidad.competencia))


@app.route("/mensualidades/revertir/<int:mensualidad_id>", methods=["POST"])
@login_required
def revertir_mensualidad(mensualidad_id):
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    mensualidad = Mensualidad.query.get_or_404(mensualidad_id)
    try:
        mensualidad.estado = "pendiente"
        mensualidad.fecha_pago = None
        mensualidad.forma_pago = None
        db.session.commit()
        registrar_auditoria("Revirtió pago de mensualidad", f"Mensualidad ID: {mensualidad.id}")
        flash("Pago revertido correctamente.", "warning")
    except Exception as e:
        db.session.rollback()
        flash(f"Error al revertir pago: {e}", "danger")
    return redirect(url_for("mensualidades", competencia=mensualidad.competencia))


@app.route("/mensualidades/excel")
@login_required
def exportar_mensualidades_excel():
    competencia = request.args.get("competencia", date.today().strftime("%Y-%m"))

    lista = Mensualidad.query.join(Cliente).filter(
        Mensualidad.competencia == competencia
    ).order_by(Cliente.nombre_razon_social.asc()).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Mensualidades"

    ws.append(["Cliente", "RUC", "Competencia", "Vencimiento", "Valor", "Estado", "Fecha pago", "Forma pago"])

    for item in lista:
        ws.append([
            item.cliente.nombre_razon_social,
            item.cliente.ruc,
            item.competencia,
            item.fecha_vencimiento.strftime("%d/%m/%Y"),
            item.valor,
            item.estado,
            item.fecha_pago.strftime("%d/%m/%Y") if item.fecha_pago else "",
            item.forma_pago or ""
        ])

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"mensualidades_{competencia}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/mensualidades/pdf/<int:mensualidad_id>")
@login_required
def pdf_mensualidad(mensualidad_id):
    item = Mensualidad.query.get_or_404(mensualidad_id)

    buffer = BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=A4)
    _, height = A4

    y = height - 50
    pdf.setFont("Helvetica-Bold", 16)
    pdf.drawString(50, y, "Comprobante de Cobranza")
    y -= 40

    pdf.setFont("Helvetica", 11)
    lineas = [
        f"Cliente: {item.cliente.nombre_razon_social}",
        f"RUC: {item.cliente.ruc}",
        f"Competencia: {item.competencia}",
        f"Fecha de vencimiento: {item.fecha_vencimiento.strftime('%d/%m/%Y')}",
        f"Valor: Gs. {formato_gs(item.valor)}",
        f"Estado: {item.estado}",
        f"Fecha de pago: {item.fecha_pago.strftime('%d/%m/%Y') if item.fecha_pago else '-'}",
        f"Forma de pago: {item.forma_pago or '-'}",
        f"Observación: {item.observacion or '-'}",
    ]

    for linha in lineas:
        pdf.drawString(50, y, linha)
        y -= 22

    pdf.showPage()
    pdf.save()

    buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name=f"mensualidad_{item.id}.pdf", mimetype="application/pdf")


@app.route("/mensualidades/whatsapp/<int:mensualidad_id>")
@login_required
def whatsapp_mensualidad(mensualidad_id):
    item = Mensualidad.query.get_or_404(mensualidad_id)
    config = Configuracion.query.first()

    modelo = config.mensaje_whatsapp if config else "Hola, {cliente}. Le recordamos su pago pendiente por Gs. {valor}, con vencimiento {vencimiento}."

    mensaje = modelo.format(
        cliente=item.cliente.nombre_razon_social,
        valor=formato_gs(item.valor),
        vencimiento=item.fecha_vencimiento.strftime("%d/%m/%Y")
    )

    link = generar_link_whatsapp(item.cliente.telefono, mensaje)
    if not link:
        flash("El cliente no tiene teléfono válido para WhatsApp.", "danger")
        return redirect(url_for("mensualidades", competencia=item.competencia))

    return redirect(link)


# =========================
# SERVICIOS EXTRA
# =========================

@app.route("/extras")
@login_required
def extras():
    actualizar_estados_vencidos()

    mes = request.args.get("mes", date.today().strftime("%Y-%m"))
    estado = request.args.get("estado", "").strip()
    cliente_id = request.args.get("cliente_id", "").strip()

    try:
        anio, mes_num = map(int, mes.split("-"))
    except ValueError:
        anio = date.today().year
        mes_num = date.today().month
        mes = date.today().strftime("%Y-%m")

    query = ServicioExtra.query.join(Cliente).filter(
        db.extract("year", ServicioExtra.fecha_servicio) == anio,
        db.extract("month", ServicioExtra.fecha_servicio) == mes_num
    )

    if estado:
        query = query.filter(ServicioExtra.estado == estado)

    if cliente_id:
        query = query.filter(ServicioExtra.cliente_id == int(cliente_id))

    lista = query.order_by(ServicioExtra.fecha_vencimiento.asc()).all()
    total = sum(item.valor for item in lista)

    clientes_lista = Cliente.query.order_by(Cliente.nombre_razon_social.asc()).all()
    total_pagado = sum(item.valor for item in lista if item.estado == "pagado")
    total_pendiente = sum(item.valor for item in lista if item.estado in ["pendiente", "atrasado"])

    return render_template(
        "extras.html",
        extras=lista,
        mes=mes,
        estado=estado,
        total=total,
        clientes=clientes_lista,
        cliente_id=cliente_id,
        total_pagado=total_pagado,
        total_pendiente=total_pendiente
    )


@app.route("/extras/nuevo", methods=["GET", "POST"])
@login_required
def nuevo_extra():
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    clientes_lista = Cliente.query.filter_by(estado="activo").order_by(Cliente.nombre_razon_social.asc()).all()

    if request.method == "POST":
        try:
            cliente_id = int(request.form.get("cliente_id"))
            descripcion = request.form.get("descripcion", "").strip()
            fecha_servicio = parse_date(request.form.get("fecha_servicio", "").strip(), date.today())
            fecha_vencimiento = parse_date(request.form.get("fecha_vencimiento", "").strip(), fecha_servicio)
            valor = float(request.form.get("valor", "0").strip())
            estado = request.form.get("estado", "pendiente").strip()
            observacion = request.form.get("observacion", "").strip()

            if not descripcion:
                flash("La descripción es obligatoria.", "danger")
                return redirect(url_for("nuevo_extra"))

            extra = ServicioExtra(
                cliente_id=cliente_id,
                descripcion=descripcion,
                fecha_servicio=fecha_servicio,
                fecha_vencimiento=fecha_vencimiento,
                valor=valor,
                estado=estado,
                observacion=observacion
            )

            if estado == "pagado":
                extra.fecha_pago = date.today()

            db.session.add(extra)
            db.session.commit()
            registrar_auditoria("Creó servicio extra", f"Cliente ID: {extra.cliente_id} - {extra.descripcion}")

            flash("Servicio extra creado correctamente.", "success")
            return redirect(url_for("extras", mes=fecha_servicio.strftime("%Y-%m")))
        except Exception as e:
            db.session.rollback()
            flash(f"Error al crear servicio extra: {e}", "danger")

    return render_template("extra_form.html", extra=None, clientes=clientes_lista)


@app.route("/extras/editar/<int:extra_id>", methods=["GET", "POST"])
@login_required
def editar_extra(extra_id):
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    extra = ServicioExtra.query.get_or_404(extra_id)
    clientes_lista = Cliente.query.filter_by(estado="activo").order_by(Cliente.nombre_razon_social.asc()).all()

    if request.method == "POST":
        try:
            extra.cliente_id = int(request.form.get("cliente_id"))
            extra.descripcion = request.form.get("descripcion", "").strip()
            extra.fecha_servicio = parse_date(request.form.get("fecha_servicio", "").strip(), extra.fecha_servicio)
            extra.fecha_vencimiento = parse_date(request.form.get("fecha_vencimiento", "").strip(), extra.fecha_vencimiento)
            extra.valor = float(request.form.get("valor", "0").strip())
            nuevo_estado = request.form.get("estado", "pendiente").strip()
            extra.observacion = request.form.get("observacion", "").strip()

            extra.estado = nuevo_estado

            if nuevo_estado == "pagado" and not extra.fecha_pago:
                extra.fecha_pago = date.today()

            if nuevo_estado != "pagado":
                extra.fecha_pago = None
                extra.forma_pago = None

            db.session.commit()
            registrar_auditoria("Editó servicio extra", f"Extra ID: {extra.id}")
            flash("Servicio extra actualizado correctamente.", "success")
            return redirect(url_for("extras", mes=extra.fecha_servicio.strftime("%Y-%m")))
        except Exception as e:
            db.session.rollback()
            flash(f"Error al actualizar servicio extra: {e}", "danger")

    return render_template("extra_form.html", extra=extra, clientes=clientes_lista)


@app.route("/extras/pagar/<int:extra_id>", methods=["POST"])
@login_required
def pagar_extra(extra_id):
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    extra = ServicioExtra.query.get_or_404(extra_id)
    try:
        extra.estado = "pagado"
        extra.fecha_pago = date.today()
        extra.forma_pago = request.form.get("forma_pago", "Efectivo").strip()
        extra.observacion = request.form.get("observacion", extra.observacion or "").strip()
        db.session.commit()
        registrar_auditoria("Registró pago de servicio extra", f"Extra ID: {extra.id}")
        flash("Servicio extra marcado como pagado.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Error al registrar pago: {e}", "danger")
    return redirect(url_for("extras", mes=extra.fecha_servicio.strftime("%Y-%m")))


@app.route("/extras/revertir/<int:extra_id>", methods=["POST"])
@login_required
def revertir_extra(extra_id):
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    extra = ServicioExtra.query.get_or_404(extra_id)
    try:
        extra.estado = "pendiente"
        extra.fecha_pago = None
        extra.forma_pago = None
        db.session.commit()
        registrar_auditoria("Revirtió pago de servicio extra", f"Extra ID: {extra.id}")
        flash("Pago revertido correctamente.", "warning")
    except Exception as e:
        db.session.rollback()
        flash(f"Error al revertir pago: {e}", "danger")
    return redirect(url_for("extras", mes=extra.fecha_servicio.strftime("%Y-%m")))


@app.route("/extras/eliminar/<int:extra_id>", methods=["POST"])
@login_required
def eliminar_extra(extra_id):
    if not require_edit_permission():
        return redirect(url_for("dashboard"))

    extra = ServicioExtra.query.get_or_404(extra_id)
    mes = extra.fecha_servicio.strftime("%Y-%m")
    try:
        desc = extra.descripcion
        db.session.delete(extra)
        db.session.commit()
        registrar_auditoria("Eliminó servicio extra", desc)
        flash("Servicio extra eliminado correctamente.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Error al eliminar servicio extra: {e}", "danger")
    return redirect(url_for("extras", mes=mes))


@app.route("/extras/excel")
@login_required
def exportar_extras_excel():
    mes = request.args.get("mes", date.today().strftime("%Y-%m"))

    try:
        anio, mes_num = map(int, mes.split("-"))
    except ValueError:
        anio = date.today().year
        mes_num = date.today().month
        mes = date.today().strftime("%Y-%m")

    lista = ServicioExtra.query.join(Cliente).filter(
        db.extract("year", ServicioExtra.fecha_servicio) == anio,
        db.extract("month", ServicioExtra.fecha_servicio) == mes_num
    ).order_by(Cliente.nombre_razon_social.asc()).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Servicios Extra"

    ws.append(["Cliente", "RUC", "Descripción", "Fecha servicio", "Vencimiento", "Valor", "Estado", "Fecha pago", "Forma pago"])

    for item in lista:
        ws.append([
            item.cliente.nombre_razon_social,
            item.cliente.ruc,
            item.descripcion,
            item.fecha_servicio.strftime("%d/%m/%Y"),
            item.fecha_vencimiento.strftime("%d/%m/%Y"),
            item.valor,
            item.estado,
            item.fecha_pago.strftime("%d/%m/%Y") if item.fecha_pago else "",
            item.forma_pago or ""
        ])

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"extras_{mes}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/extras/pdf/<int:extra_id>")
@login_required
def pdf_extra(extra_id):
    item = ServicioExtra.query.get_or_404(extra_id)

    buffer = BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=A4)
    _, height = A4

    y = height - 50
    pdf.setFont("Helvetica-Bold", 16)
    pdf.drawString(50, y, "Comprobante de Servicio Extra")
    y -= 40

    pdf.setFont("Helvetica", 11)
    lineas = [
        f"Cliente: {item.cliente.nombre_razon_social}",
        f"RUC: {item.cliente.ruc}",
        f"Descripción: {item.descripcion}",
        f"Fecha del servicio: {item.fecha_servicio.strftime('%d/%m/%Y')}",
        f"Fecha de vencimiento: {item.fecha_vencimiento.strftime('%d/%m/%Y')}",
        f"Valor: Gs. {formato_gs(item.valor)}",
        f"Estado: {item.estado}",
        f"Fecha de pago: {item.fecha_pago.strftime('%d/%m/%Y') if item.fecha_pago else '-'}",
        f"Forma de pago: {item.forma_pago or '-'}",
        f"Observación: {item.observacion or '-'}",
    ]

    for linha in lineas:
        pdf.drawString(50, y, linha)
        y -= 22

    pdf.showPage()
    pdf.save()

    buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name=f"extra_{item.id}.pdf", mimetype="application/pdf")


@app.route("/extras/whatsapp/<int:extra_id>")
@login_required
def whatsapp_extra(extra_id):
    item = ServicioExtra.query.get_or_404(extra_id)
    config = Configuracion.query.first()

    modelo = config.mensaje_whatsapp if config else "Hola, {cliente}. Le recordamos su pago pendiente por Gs. {valor}, con vencimiento {vencimiento}."

    mensaje = modelo.format(
        cliente=item.cliente.nombre_razon_social,
        valor=formato_gs(item.valor),
        vencimiento=item.fecha_vencimiento.strftime("%d/%m/%Y")
    ) + f" Servicio: {item.descripcion}."

    link = generar_link_whatsapp(item.cliente.telefono, mensaje)
    if not link:
        flash("El cliente no tiene teléfono válido para WhatsApp.", "danger")
        return redirect(url_for("extras", mes=item.fecha_servicio.strftime("%Y-%m")))

    return redirect(link)


# =========================
# REPORTES
# =========================

@app.route("/reportes", methods=["GET"])
@login_required
def reportes():
    fecha_inicio = request.args.get("fecha_inicio", "").strip()
    fecha_fin = request.args.get("fecha_fin", "").strip()

    hoy = date.today()
    inicio = parse_date(fecha_inicio, date(hoy.year, hoy.month, 1))
    fin = parse_date(fecha_fin, hoy)

    mensualidades_pagadas = Mensualidad.query.filter(
        Mensualidad.estado == "pagado",
        Mensualidad.fecha_pago >= inicio,
        Mensualidad.fecha_pago <= fin
    ).all()

    extras_pagados = ServicioExtra.query.filter(
        ServicioExtra.estado == "pagado",
        ServicioExtra.fecha_pago >= inicio,
        ServicioExtra.fecha_pago <= fin
    ).all()

    total_mensualidades = sum(item.valor for item in mensualidades_pagadas)
    total_extras = sum(item.valor for item in extras_pagados)
    total_general = total_mensualidades + total_extras

    cobranzas_por_dia = defaultdict(float)

    for item in mensualidades_pagadas:
        clave = item.fecha_pago.strftime("%d/%m/%Y")
        cobranzas_por_dia[clave] += item.valor

    for item in extras_pagados:
        clave = item.fecha_pago.strftime("%d/%m/%Y")
        cobranzas_por_dia[clave] += item.valor

    etiquetas = list(cobranzas_por_dia.keys())
    valores = list(cobranzas_por_dia.values())

    return render_template(
        "reportes.html",
        fecha_inicio=inicio.strftime("%Y-%m-%d"),
        fecha_fin=fin.strftime("%Y-%m-%d"),
        mensualidades_pagadas=mensualidades_pagadas,
        extras_pagados=extras_pagados,
        total_mensualidades=total_mensualidades,
        total_extras=total_extras,
        total_general=total_general,
        chart_labels=etiquetas,
        chart_values=valores
    )


# =========================
# INICIO
# =========================

with app.app_context():
    db.create_all()
    crear_usuarios_iniciales()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.getenv("PORT", 5000)), debug=True)
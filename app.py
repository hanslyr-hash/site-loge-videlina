# -*- coding: utf-8 -*-

from enum import member
from enum import member
import os
import resend
import uuid
from PIL import Image, ImageOps
import httpx
import qrcode
import secrets
import hashlib

from PIL import Image, ImageOps

from datetime import date, datetime, timedelta

from functools import wraps
from pathlib import Path

from io import BytesIO

import psycopg
from psycopg.rows import dict_row
from psycopg.errors import UniqueViolation

from dotenv import load_dotenv
from supabase import create_client

from flask import (
    Flask,
    Response,
    flash,
    g,
    redirect,
    render_template,
    request,
    send_from_directory,
    session,
    abort,
    url_for,
    make_response,
    send_file,
)

from werkzeug.security import (
    check_password_hash,
    generate_password_hash,
)

from werkzeug.utils import secure_filename

# =========================================================
# EXPORTATION EXCEL
# =========================================================

from openpyxl import Workbook
from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side,
)
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as ExcelImage


# =========================================================
# EXPORTATION PDF
# =========================================================

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)

from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    Image as PDFImage,
)
from xml.sax.saxutils import escape

# =========================================================
# CONFIGURATION
# =========================================================

load_dotenv()

resend.api_key = os.getenv("RESEND_API_KEY")

ROOT = Path(__file__).resolve().parent

app = Flask(__name__)


app.config.update(
    SECRET_KEY=os.getenv(
        "VIDELINA_SECRET_KEY",
        "change-this-secret-before-production"
    ),

    LIBRARY_FOLDER=ROOT / "private_library",

    NEWS_IMAGE_FOLDER=ROOT / "static" / "news",

    ACTIVITIES_IMAGE_FOLDER=ROOT / "static" / "activities",

    ACTIONS_IMAGE_FOLDER=ROOT / "static" / "actions",

    MAX_CONTENT_LENGTH=20 * 1024 * 1024,
)


# =========================================================
# CONSTANTES
# =========================================================

ALLOWED_LIBRARY_EXTENSIONS = {
    "pdf",
    "epub",
}

ALLOWED_NEWS_IMAGE_EXTENSIONS = {
    "jpg",
    "jpeg",
    "png",
    "webp",
}

ALLOWED_ACTIVITY_IMAGE_EXTENSIONS = {
    "jpg",
    "jpeg",
    "png",
    "webp",
}

ALLOWED_ACTION_IMAGE_EXTENSIONS = {
    "jpg",
    "jpeg",
    "png",
    "webp",
}

ALLOWED_GRADES = (
    "Apprenti",
    "Compagnon",
    "Maître",
    "Maître Secret",
    "Grand Elu, Parfait et Sublime Maçon",
    "Chevalier Rose-Croix",
    "CKS",
    "SGIG 33e",
    "PVM",
)


ALLOWED_ROLES = (
    "Membre",
    "Officier",
    "Administrateur",
)


GRADE_LEVELS = {
    "Apprenti": 1,
    "Compagnon": 2,
    "Maître": 3,
    "Maître Secret": 4,
    "Grand Elu, Parfait et Sublime Maçon": 5,
    "Chevalier Rose-Croix": 6,
    "CKS": 7,
    "SGIG 33e": 8,
    "PVM": 9,
}


SUPABASE_LIBRARY_BUCKET = "library"


# =========================================================
# SUPABASE
# =========================================================

SUPABASE_URL = os.getenv("SUPABASE_URL")

SUPABASE_SERVICE_KEY = os.getenv(
    "SUPABASE_SERVICE_KEY"
)

supabase = None


if SUPABASE_URL and SUPABASE_SERVICE_KEY:

    supabase = create_client(
        SUPABASE_URL,
        SUPABASE_SERVICE_KEY,
    )


# =========================================================
# CONNEXION POSTGRESQL
# =========================================================

def db():

    if "db" not in g:

        database_url = os.getenv(
            "DATABASE_URL"
        )

        print(
            "🔎 DATABASE_URL présente :",
            bool(database_url)
        )

        if database_url:
            print(
                "🔎 CIBLE DATABASE_URL :",
                database_url.split("@")[-1]
            )

            g.db = psycopg.connect(
                database_url,
                row_factory=dict_row,
            )

        else:

            g.db = psycopg.connect(
                host=os.getenv(
                    "DB_HOST",
                    "localhost",
                ),

                port=os.getenv(
                    "DB_PORT",
                    "5432",
                ),

                dbname=os.getenv(
                    "DB_NAME",
                    "videlina-db",
                ),

                user=os.getenv(
                    "DB_USER",
                    "postgres",
                ),

                password=os.getenv(
                    "DB_PASSWORD",
                ),
                
                row_factory=dict_row,
            )

    return g.db


@app.teardown_appcontext
def close_db(_error=None):

    database = g.pop(
        "db",
        None,
    )

    if database is not None:
        database.close()


# =========================================================
# INITIALISATION DE LA BASE
# =========================================================

@app.before_request
def initialise():

    database = db()

    # -----------------------------------------------------
    # MEMBRES
    # -----------------------------------------------------

    database.execute(
        """
        CREATE TABLE IF NOT EXISTS members (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            name TEXT NOT NULL,
            email TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'Membre',
            status TEXT NOT NULL DEFAULT 'Actif',
            grade TEXT NOT NULL DEFAULT 'Apprenti'
        )
        """
    )

    database.execute(
        """
        ALTER TABLE members
        ADD COLUMN IF NOT EXISTS grade
        TEXT NOT NULL DEFAULT 'Apprenti'
        """
    )

        # -----------------------------------------------------
    # SÉCURITÉ — RÉINITIALISATION DU MOT DE PASSE
    # -----------------------------------------------------

    database.execute(
        """
        ALTER TABLE members
        ADD COLUMN IF NOT EXISTS must_change_password
        BOOLEAN NOT NULL DEFAULT FALSE
        """
    )

    # =========================================================
    # MIGRATION — DONNÉES MEMBRES
    # =========================================================

    database.execute(
    """
    ALTER TABLE members
    ADD COLUMN IF NOT EXISTS photo_filename TEXT
    """
    )

    database.execute(
    """
    ALTER TABLE members
    ADD COLUMN IF NOT EXISTS date_initiation DATE
    """
    )

    database.execute(
    """
    ALTER TABLE members
    ADD COLUMN IF NOT EXISTS date_augmentation DATE
    """
    )

    database.execute(
    """
    ALTER TABLE members
    ADD COLUMN IF NOT EXISTS date_elevation DATE
    """
    )

        # =====================================================
    # MIGRATION — DOSSIER INDIVIDUEL DES MEMBRES
    # =====================================================

    member_columns = {

        # IDENTITÉ CIVILE
        "date_naissance": "DATE",
        "lieu_naissance": "TEXT",
        "sexe": "TEXT",
        "nationalite": "TEXT",
        "etat_civil": "TEXT",

        # COORDONNÉES
        "adresse": "TEXT",
        "commune": "TEXT",
        "departement": "TEXT",
        "telephone": "TEXT",
        "telephone_secondaire": "TEXT",

        # SITUATION PROFESSIONNELLE
        "profession": "TEXT",
        "employeur": "TEXT",
        "fonction_professionnelle": "TEXT",
        "adresse_professionnelle": "TEXT",
        "telephone_professionnel": "TEXT",

        # PARCOURS MAÇONNIQUE
        "loge_initiation": "TEXT",
        "loge_origine": "TEXT",
        "date_affiliation": "DATE",

        # RESPONSABILITÉS MAÇONNIQUES
        "fonctions_actuelles": "TEXT",
        "anciennes_fonctions": "TEXT",

        # INFORMATIONS ADMINISTRATIVES
        "date_inscription": "DATE",
        "contact_urgence_nom": "TEXT",
        "contact_urgence_telephone": "TEXT",
        "contact_urgence_relation": "TEXT",
    }

    for column_name, column_type in member_columns.items():

        database.execute(
            f"""
            ALTER TABLE members
            ADD COLUMN IF NOT EXISTS {column_name} {column_type}
            """
        )

    # -----------------------------------------------------
    # RÉUNIONS
    # -----------------------------------------------------

    database.execute(
        """
        CREATE TABLE IF NOT EXISTS meetings (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            title TEXT NOT NULL,
            meeting_date TEXT NOT NULL,
            location TEXT NOT NULL,
            notes TEXT
        )
        """
    )


    # -----------------------------------------------------
    # DOCUMENTS
    # -----------------------------------------------------

    database.execute(
        """
        CREATE TABLE IF NOT EXISTS documents (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            title TEXT NOT NULL,
            category TEXT NOT NULL,
            reference TEXT NOT NULL
        )
        """
    )


    # -----------------------------------------------------
    # BIBLIOTHÈQUE
    # -----------------------------------------------------

    database.execute(
        """
        CREATE TABLE IF NOT EXISTS library_items (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            title TEXT NOT NULL,
            author TEXT,
            category TEXT NOT NULL,
            description TEXT,
            stored_name TEXT NOT NULL,
            original_name TEXT NOT NULL,
            file_extension TEXT NOT NULL,
            access_grade TEXT NOT NULL DEFAULT 'Apprenti',
            added_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
        """
    )

    database.execute(
        """
        ALTER TABLE library_items
        ADD COLUMN IF NOT EXISTS access_grade
        TEXT NOT NULL DEFAULT 'Apprenti'
        """
    )


    # -----------------------------------------------------
    # ACTUALITÉS
    # -----------------------------------------------------

    database.execute(
        """
        CREATE TABLE IF NOT EXISTS news (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            title TEXT NOT NULL,
            category TEXT NOT NULL,
            excerpt TEXT,
            content TEXT NOT NULL,
            image_name TEXT,
            status TEXT NOT NULL DEFAULT 'Brouillon',
            published_at TIMESTAMP,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
        """
    )

        # -----------------------------------------------------
    # ACTIVITÉS
    # -----------------------------------------------------

    database.execute(
        """
        CREATE TABLE IF NOT EXISTS activities (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            title TEXT NOT NULL,
            category TEXT NOT NULL,
            excerpt TEXT,
            content TEXT NOT NULL,
            image_name TEXT,
            status TEXT NOT NULL DEFAULT 'Brouillon',
            activity_date DATE,
            location TEXT,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
        """
    )


    # -----------------------------------------------------
    # ACTIONS
    # -----------------------------------------------------

    database.execute(
        """
        CREATE TABLE IF NOT EXISTS actions (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            title TEXT NOT NULL,
            category TEXT NOT NULL,
            excerpt TEXT,
            content TEXT NOT NULL,
            image_name TEXT,
            status TEXT NOT NULL DEFAULT 'Brouillon',
            action_date DATE,
            location TEXT,
            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
        """
    )

    # -----------------------------------------------------
    # NOTIFICATIONS
    # -----------------------------------------------------

    database.execute(
        """
        CREATE TABLE IF NOT EXISTS notifications (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,

            member_id INTEGER NOT NULL,

            title TEXT NOT NULL,

            message TEXT NOT NULL,

            notification_type TEXT NOT NULL
                DEFAULT 'general',

            is_read BOOLEAN NOT NULL
                DEFAULT FALSE,

            created_at TIMESTAMP NOT NULL
                DEFAULT CURRENT_TIMESTAMP,

            CONSTRAINT fk_notifications_member
                FOREIGN KEY (member_id)
                REFERENCES members(id)
                ON DELETE CASCADE
        )
        """
    )


    # -----------------------------------------------------
    # INDEX
    # -----------------------------------------------------

    database.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_notifications_member
        ON notifications(member_id)
        """
    )

    database.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_library_access_grade
        ON library_items(access_grade)
        """
    )

    database.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_news_status
        ON news(status)
        """
    )


        # -----------------------------------------------------
    # VISITEURS DU SITE
    # -----------------------------------------------------
    database.execute(
        """
        CREATE TABLE IF NOT EXISTS site_visitors (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            visitor_key TEXT NOT NULL UNIQUE,
            first_visit TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
            last_visit TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
        """
    )

    # -----------------------------------------------------
    # VISITES DU SITE
    # -----------------------------------------------------
    database.execute(
        """
        CREATE TABLE IF NOT EXISTS site_visits (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
            visitor_id INTEGER NOT NULL,
            visited_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,

            CONSTRAINT fk_site_visits_visitor
                FOREIGN KEY (visitor_id)
                REFERENCES site_visitors(id)
                ON DELETE CASCADE
        )
        """
    )

    database.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_site_visits_visited_at
        ON site_visits(visited_at)
        """
    )

    database.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_site_visits_visitor_id
        ON site_visits(visitor_id)
        """
    )

    # -----------------------------------------------------
    # BADGES DES MEMBRES
    # -----------------------------------------------------
    database.execute(
        """
        CREATE TABLE IF NOT EXISTS badges (
            id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,

            member_id INTEGER NOT NULL UNIQUE,

            token TEXT NOT NULL UNIQUE,

            status TEXT NOT NULL DEFAULT 'VALIDE',

            created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,

            revoked_at TIMESTAMP,

            CONSTRAINT fk_badges_member
                FOREIGN KEY (member_id)
                REFERENCES members(id)
                ON DELETE CASCADE
        )
        """
    )

    database.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_badges_token
        ON badges(token)
        """
    )

    database.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_badges_member_id
        ON badges(member_id)
        """
    )

    database.commit()


    # -----------------------------------------------------
    # DOSSIERS
    # -----------------------------------------------------

    app.config[
        "LIBRARY_FOLDER"
    ].mkdir(
        parents=True,
        exist_ok=True,
    )

    app.config[
        "NEWS_IMAGE_FOLDER"
    ].mkdir(
        parents=True,
        exist_ok=True,
    )

    app.config[
        "ACTIVITIES_IMAGE_FOLDER"
    ].mkdir(
        parents=True,
        exist_ok=True,
    )

    app.config[
        "ACTIONS_IMAGE_FOLDER"
    ].mkdir(
        parents=True,
        exist_ok=True,
    )


# =========================================================
# PHOTOS DES MEMBRES — STOCKAGE DANS NEON POSTGRESQL
# =========================================================

ALLOWED_MEMBER_PHOTO_EXTENSIONS = {
    "jpg",
    "jpeg",
    "png",
    "webp",
}

MAX_MEMBER_PHOTO_SIZE = 5 * 1024 * 1024


def extension_photo_membre(filename):
    if not filename:
        return False

    filename = secure_filename(filename)

    return (
        "." in filename
        and filename.rsplit(".", 1)[1].lower()
        in ALLOWED_MEMBER_PHOTO_EXTENSIONS
    )


def preparer_photo_membre(file_storage):
    if not file_storage:
        raise ValueError("Aucune photo n'a été fournie.")

    if not file_storage.filename:
        raise ValueError("Le fichier photo n'a pas de nom.")

    if not extension_photo_membre(file_storage.filename):
        raise ValueError(
            "Format de photo non autorisé. "
            "Utilisez JPG, JPEG, PNG ou WEBP."
        )

    file_storage.stream.seek(0, 2)
    taille = file_storage.stream.tell()
    file_storage.stream.seek(0)

    if taille > MAX_MEMBER_PHOTO_SIZE:
        raise ValueError(
            "La photo dépasse la taille maximale de 5 Mo."
        )

    try:
        with Image.open(file_storage.stream) as image_source:
            image = ImageOps.exif_transpose(image_source)
            image.load()

        if image.mode != "RGB":
            image = image.convert("RGB")

        largeur, hauteur = image.size
        ratio_cible = 3 / 4
        ratio_actuel = largeur / hauteur

        if ratio_actuel > ratio_cible:
            nouvelle_largeur = int(hauteur * ratio_cible)
            gauche = (largeur - nouvelle_largeur) // 2

            image = image.crop((
                gauche,
                0,
                gauche + nouvelle_largeur,
                hauteur,
            ))
        else:
            nouvelle_hauteur = int(largeur / ratio_cible)
            haut = (hauteur - nouvelle_hauteur) // 2

            image = image.crop((
                0,
                haut,
                largeur,
                haut + nouvelle_hauteur,
            ))

        image = image.resize(
            (600, 800),
            Image.Resampling.LANCZOS,
        )

        output = BytesIO()

        image.save(
            output,
            format="JPEG",
            quality=90,
            optimize=True,
        )

        return output.getvalue()

    except Exception as error:
        raise ValueError(
            f"Impossible de traiter la photo : {error}"
        ) from error


def televerser_photo_membre(photo_bytes, member_id):
    """
    Enregistre les données de la photo dans members.photo_data.
    La connexion et la transaction sont gérées par la route appelante.
    """
    conn = db()

    conn.execute(
        """
        UPDATE members
        SET photo_data = %s,
            photo_filename = %s
        WHERE id = %s
        """,
        (
            photo_bytes,
            f"member-{member_id}.jpg",
            member_id,
        ),
    )

    return f"member-{member_id}.jpg"


def supprimer_photo_membre(member_id):
    """
    Efface la photo dans Neon.
    À appeler uniquement avec l'identifiant numérique du membre.
    """
    conn = db()

    conn.execute(
        """
        UPDATE members
        SET photo_data = NULL,
            photo_filename = NULL
        WHERE id = %s
        """,
        (member_id,),
    )


def url_photo_membre(member_id):
    """
    Retourne l'URL Flask de la photo d'un membre.
    """
    if not member_id:
        return None

    return url_for(
        "photo_membre",
        member_id=member_id,
    )


@app.get("/membres/<int:member_id>/photo")
def photo_membre(member_id):
    """
    Sert la photo stockée dans Neon.
    L'accès est réservé aux utilisateurs connectés.
    """
    if not session.get("member_id"):
        abort(401)

    conn = db()

    membre = conn.execute(
        """
        SELECT photo_data
        FROM members
        WHERE id = %s
        """,
        (member_id,),
    ).fetchone()

    if not membre or not membre["photo_data"]:
        abort(404)

    response = make_response(bytes(membre["photo_data"]))
    response.headers["Content-Type"] = "image/jpeg"
    response.headers["Cache-Control"] = "private, no-cache"
    response.headers["X-Content-Type-Options"] = "nosniff"

    return response

# =========================================================
# FONCTIONS UTILITAIRES
# =========================================================

# =========================================================
# STATISTIQUES DES VISITEURS
# =========================================================

def register_site_visit(visitor_key):
    """
    Enregistre un visiteur unique et sa visite.
    Retourne l'identifiant du visiteur.
    """

    conn = db()

    # -----------------------------------------------------
    # Création du visiteur s'il n'existe pas
    # -----------------------------------------------------
    visitor = conn.execute(
        """
        SELECT id
        FROM site_visitors
        WHERE visitor_key = %s
        """,
        (visitor_key,),
    ).fetchone()

    if visitor:
        visitor_id = visitor["id"]

        conn.execute(
            """
            UPDATE site_visitors
            SET last_visit = CURRENT_TIMESTAMP
            WHERE id = %s
            """,
            (visitor_id,),
        )

    else:
        visitor = conn.execute(
            """
            INSERT INTO site_visitors (
                visitor_key
            )
            VALUES (
                %s
            )
            RETURNING id
            """,
            (visitor_key,),
        ).fetchone()

        visitor_id = visitor["id"]

    # -----------------------------------------------------
    # Enregistrement de la visite
    # -----------------------------------------------------
    conn.execute(
        """
        INSERT INTO site_visits (
            visitor_id
        )
        VALUES (
            %s
        )
        """,
        (visitor_id,),
    )

    conn.commit()

    return visitor_id


def get_site_statistics():
    """
    Retourne les statistiques générales du site.
    """

    conn = db()

    visiteurs_uniques = conn.execute(
        """
        SELECT COUNT(*)
        AS total
        FROM site_visitors
        """
    ).fetchone()["total"]

    visites_aujourd_hui = conn.execute(
        """
        SELECT COUNT(*)
        AS total
        FROM site_visits
        WHERE visited_at::date = CURRENT_DATE
        """
    ).fetchone()["total"]

    total_visites = conn.execute(
        """
        SELECT COUNT(*)
        AS total
        FROM site_visits
        """
    ).fetchone()["total"]

    return {
        "visiteurs_uniques": visiteurs_uniques,
        "visites_aujourd_hui": visites_aujourd_hui,
        "total_visites": total_visites,
    }

def get_member(member_id):

    return db().execute(
        """
        SELECT *
        FROM members
        WHERE id = %s
        """,
        (member_id,),
    ).fetchone()


def is_admin():

    return (
        session.get("member_role")
        == "Administrateur"
    )


def get_member_grade_level(grade):

    return GRADE_LEVELS.get(
        (grade or "Apprenti").strip(),
        0,
    )


def has_library_access(
    member,
    required_grade,
):

    # Administrateur = accès complet
    if member["role"] == "Administrateur":
        return True

    member_level = get_member_grade_level(
        member["grade"]
    )

    required_level = GRADE_LEVELS.get(
        (required_grade or "Apprenti").strip(),
        999,
    )

    return member_level >= required_level


def get_storage_headers():

    return {
        "Authorization": (
            f"Bearer {SUPABASE_SERVICE_KEY}"
        ),
        "apikey": SUPABASE_SERVICE_KEY,
    }


def get_storage_url(filename):

    return (
        f"{SUPABASE_URL}"
        f"/storage/v1/object/"
        f"{SUPABASE_LIBRARY_BUCKET}"
        f"/{filename}"
    )


def library_content_type(extension):

    extension = (
        extension or ""
    ).lower().strip()

    if extension == "pdf":
        return "application/pdf"

    if extension == "epub":
        return "application/epub+zip"

    return "application/octet-stream"


def supabase_is_configured():

    return bool(
        SUPABASE_URL
        and SUPABASE_SERVICE_KEY
    )


# =========================================================
# PROTECTION DES PAGES MEMBRES
# =========================================================

def login_required(view):

    @wraps(view)
    def wrapper(*args, **kwargs):

        # Vérifier la connexion
        if "member_id" not in session:

            flash(
                "Veuillez vous connecter.",
                "error"
            )

            return redirect(url_for("login"))

        # Vérifier l'obligation de changer le mot de passe
        if request.endpoint not in (
            "change_password",
            "logout"
        ):

            member = db().execute(
                """
                SELECT must_change_password
                FROM members
                WHERE id = %s
                """,
                (session["member_id"],)
            ).fetchone()

            if not member:

                session.clear()

                flash(
                    "Votre compte est introuvable.",
                    "error"
                )

                return redirect(url_for("login"))

            if member["must_change_password"]:

                flash(
                    "Vous devez modifier votre mot de passe provisoire avant de continuer.",
                    "warning"
                )

                return redirect(
                    url_for("change_password")
                )

        return view(*args, **kwargs)

    return wrapper


# =========================================================
# PROTECTION DE L'ADMINISTRATION
# =========================================================
def admin_required(view):

    @wraps(view)
    def wrapper(*args, **kwargs):

        if not is_admin():

            flash(
                "Action réservée aux administrateurs.",
                "error",
            )

            return redirect(
                url_for("dashboard")
            )

        return view(
            *args,
            **kwargs
        )

    return wrapper


# =========================================================
# ACCUEIL
# =========================================================

@app.get("/")
def home():

    # -----------------------------------------------------
    # IDENTIFICATION DU VISITEUR
    # -----------------------------------------------------

    visitor_key = request.cookies.get("videlina_visitor")

    if not visitor_key:
        visitor_key = secrets.token_urlsafe(32)

    # -----------------------------------------------------
    # ENREGISTREMENT DE LA VISITE
    # -----------------------------------------------------

    register_site_visit(visitor_key)

    # -----------------------------------------------------
    # CONTENU DU SITE
    # -----------------------------------------------------

    conn = db()

    news = conn.execute("""
        SELECT *
        FROM news
        WHERE status = 'Publié'
        ORDER BY published_at DESC, created_at DESC
        LIMIT 3
    """).fetchall()

    activities = conn.execute("""
        SELECT *
        FROM activities
        WHERE status = 'Publié'
        ORDER BY
            activity_date DESC NULLS LAST,
            created_at DESC
        LIMIT 4
    """).fetchall()

    actions = conn.execute("""
        SELECT *
        FROM actions
        WHERE status = 'Publié'
        ORDER BY
            action_date DESC NULLS LAST,
            created_at DESC
        LIMIT 5
    """).fetchall()

    # -----------------------------------------------------
    # STATISTIQUES
    # -----------------------------------------------------

    statistiques_visiteurs = get_site_statistics()

    # -----------------------------------------------------
    # RENDU DE LA PAGE
    # -----------------------------------------------------

    response = make_response(
        render_template(
            "index.html",
            news=news,
            activities=activities,
            actions=actions,
            statistiques_visiteurs=statistiques_visiteurs
        )
    )

    # -----------------------------------------------------
    # COOKIE VISITEUR
    # -----------------------------------------------------

    response.set_cookie(
        "videlina_visitor",
        visitor_key,
        max_age=60 * 60 * 24 * 365 * 2,
        httponly=True,
        samesite="Lax",
        secure=True
    )

    return response


# =========================================================
# FORMULAIRE DE CONTACT
# =========================================================

@app.post("/contact")
def contact():

    name = request.form.get("name", "").strip()
    email = request.form.get("email", "").strip()
    subject = request.form.get("subject", "").strip()
    message = request.form.get("message", "").strip()


    # Vérification des champs obligatoires
    if not (name and email and subject and message):
        print("⚠️ Formulaire contact incomplet.")

        response = redirect(
            url_for(
                "home",
                contact_error="2",
                _anchor="contact"
            )
        )

        # Empêcher le navigateur de restaurer l'ancien formulaire
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "0"

        return response

    database = db()

    try:

        database.execute(
            """
            INSERT INTO contact_messages
                (name, email, subject, message)
            VALUES (%s, %s, %s, %s)
            """,
            (
                name,
                email,
                subject,
                message
            ),
        )

        database.commit()

        print("✅ Message visiteur enregistré dans Neon.")

        response = redirect(
            url_for(
                "home",
                contact_sent="1",
                _anchor="contact"
            )
        )

        # Très important :
        # empêcher le navigateur de restaurer
        # l'ancien contenu du formulaire.
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "0"

        return response

    except Exception as error:

        database.rollback()

        print(
            f"❌ Erreur enregistrement message visiteur : {error}"
        )

        response = redirect(
            url_for(
                "home",
                contact_error="1",
                _anchor="contact"
            )
        )

        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "0"

        return response



@app.get("/admin/messages")
@login_required
@admin_required
def manage_contact_messages():

    database = db()

    messages = database.execute(
        """
        SELECT
            id,
            name,
            email,
            subject,
            message,
            is_read,
            created_at,
            reply_message,
            replied_at
        FROM contact_messages
        ORDER BY created_at DESC
        """
    ).fetchall()

    return render_template(
        "contact_messages.html",
        messages=messages,
    )


# =========================================================
# MARQUER UN MESSAGE COMME LU
# =========================================================

@app.post(
    "/admin/messages/<int:message_id>/lire"
)
@login_required
@admin_required
def read_contact_message(message_id):

    database = db()

    database.execute(
        """
        UPDATE contact_messages
        SET is_read = TRUE
        WHERE id = %s
        """,
        (message_id,),
    )

    database.commit()

    return redirect(
        url_for("manage_contact_messages")
    )


# =========================================================
# SUPPRIMER UN MESSAGE VISITEUR
# =========================================================

@app.post(
    "/admin/messages/<int:message_id>/supprimer"
)
@login_required
@admin_required
def delete_contact_message(message_id):

    database = db()

    database.execute(
        """
        DELETE FROM contact_messages
        WHERE id = %s
        """,
        (message_id,),
    )

    database.commit()

    flash(
        "Message supprimé avec succès.",
        "success",
    )

    return redirect(
        url_for("manage_contact_messages")
    )


# =========================================================
# RÉPONDRE À UN MESSAGE VISITEUR PAR E-MAIL
# =========================================================

@app.route(
    "/admin/messages/<int:message_id>/repondre",
    methods=["GET", "POST"],
)
@login_required
@admin_required
def reply_contact_message(message_id):

    database = db()

    message = database.execute(
        """
        SELECT
            id,
            name,
            email,
            subject,
            message,
            is_read,
            created_at
        FROM contact_messages
        WHERE id = %s
        """,
        (message_id,),
    ).fetchone()

    if message is None:

        flash(
            "Message visiteur introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_contact_messages")
        )

    if request.method == "POST":

        reply_message = request.form.get(
            "reply_message",
            "",
        ).strip()

        if not reply_message:

            flash(
                "La réponse ne peut pas être vide.",
                "error",
            )

            return render_template(
                "contact_message_reply.html",
                message=message,
            )

        try:

            resend.Emails.send(
                {
                    "from": os.getenv(
                        "MAIL_FROM",
                        "onboarding@resend.dev",
                    ),
                    "to": [message["email"]],
                    "subject": (
                        "Re: "
                        + message["subject"]
                    ),
                    "text": reply_message,
                }
            )

            database.execute(
                """
                UPDATE contact_messages
                SET
                    is_read = TRUE,
                    reply_message = %s,
                    replied_at = NOW()
                WHERE id = %s
                """,
                (
                    reply_message,
                    message_id,
                ),
            )


            database.commit()

            flash(
                "Réponse envoyée avec succès.",
                "success",
            )

            return redirect(
                url_for("manage_contact_messages")
            )

        except Exception as error:

            database.rollback()

            print(
                f"❌ Erreur envoi e-mail Resend : {error}"
            )

            flash(
                "Impossible d'envoyer la réponse.",
                "error",
            )

    return render_template(
        "contact_message_reply.html",
        message=message,
    )

# =========================================================
# NOTIFICATIONS
# =========================================================

@app.context_processor
def inject_notifications():
    """
    Rend les notifications disponibles dans tous les templates
    des membres.
    """

    if "member_id" not in session:
        return {
            "notifications": [],
            "unread_count": 0,
            "unread_notifications_count": 0,
        }

    database = db()

    notifications = database.execute(
        """
        SELECT
            id,
            message,
            created_at,
            is_read
        FROM notifications
        WHERE member_id = %s
        ORDER BY created_at DESC
        LIMIT 10
        """,
        (session["member_id"],),
    ).fetchall()

    result = database.execute(
        """
        SELECT COUNT(*) AS count
        FROM notifications
        WHERE member_id = %s
          AND is_read = FALSE
        """,
        (session["member_id"],),
    ).fetchone()

    unread_count = result["count"] if result else 0

    return {
        "notifications": notifications,

        # Nom utilisé éventuellement par les templates
        "unread_count": unread_count,

        # Nom actuellement utilisé par base_member.html
        "unread_notifications_count": unread_count,
    }

# =========================================================
# COMPTEUR DES MESSAGES VISITEURS NON LUS
# =========================================================

@app.context_processor
def inject_contact_messages_count():

    if "member_id" not in session:
        return {
            "unread_contact_messages_count": 0
        }

    if session.get("member_role") != "Administrateur":
        return {
            "unread_contact_messages_count": 0
        }

    try:

        database = db()

        count = database.execute(
            """
            SELECT COUNT(*) AS total
            FROM contact_messages
            WHERE is_read = FALSE
            """
        ).fetchone()["total"]

        return {
            "unread_contact_messages_count": count
        }

    except Exception as error:

        print(
            f"⚠️ Erreur compteur messages visiteurs : {error}"
        )

        return {
            "unread_contact_messages_count": 0
        }

# =========================================================
# LIRE UNE NOTIFICATION
# =========================================================

@app.get(
    "/notification/<int:notification_id>/lire"
)
@login_required
def read_notification(notification_id):

    database = db()

    database.execute(
        """
        UPDATE notifications
        SET is_read = TRUE
        WHERE id = %s
        AND member_id = %s
        """,
        (
            notification_id,
            session["member_id"],
        ),
    )

    database.commit()

    return redirect(
        url_for("manage_meetings")
    )


# =========================================================
# PREMIÈRE INSTALLATION
# =========================================================

@app.route(
    "/setup",
    methods=["GET", "POST"]
)
def setup():

    total = db().execute(
        """
        SELECT COUNT(*) AS total
        FROM members
        """
    ).fetchone()["total"]

    if total:

        return redirect(
            url_for("login")
        )

    if request.method == "POST":

        name = request.form.get(
            "name",
            "",
        ).strip()

        email = request.form.get(
            "email",
            "",
        ).strip().lower()

        password = request.form.get(
            "password",
            "",
        )

        confirm_password = request.form.get(
            "confirm_password",
            "",
        )

        if (
            not name
            or not email
            or len(password) < 10
        ):

            flash(
                "Indiquez un nom, un e-mail et un mot de passe d'au moins 10 caractères.",
                "error",
            )

        elif password != confirm_password:

            flash(
                "Les deux mots de passe ne correspondent pas.",
                "error",
            )

        else:

            try:

                db().execute(
                    """
                    INSERT INTO members
                    (
                        name,
                        email,
                        password_hash,
                        role,
                        grade,
                        status
                    )
                    VALUES (%s, %s, %s, %s, %s, %s)
                    """,
                    (
                        name,
                        email,
                        generate_password_hash(
                            password
                        ),
                        "Administrateur",
                        "CKS",
                        "Actif",
                    ),
                )

                db().commit()

                flash(
                    "Administrateur créé. Vous pouvez vous connecter.",
                    "success",
                )

                return redirect(
                    url_for("login")
                )

            except UniqueViolation:

                db().rollback()

                flash(
                    "Cette adresse e-mail est déjà utilisée.",
                    "error",
                )

    return render_template(
        "setup.html"
    )


# =========================================================
# CONNEXION
# =========================================================

@app.route(
    "/connexion",
    methods=["GET", "POST"]
)
def login():

    total = db().execute(
        """
        SELECT COUNT(*) AS total
        FROM members
        """
    ).fetchone()["total"]

    if not total:

        return redirect(
            url_for("setup")
        )

    if request.method == "POST":

        email = request.form.get(
            "email",
            "",
        ).strip().lower()

        password = request.form.get(
            "password",
            "",
        )

        member = db().execute(
            """
            SELECT *
            FROM members
            WHERE email = %s
            """,
            (email,),
        ).fetchone()

        if (
            member
            and member["status"] == "Actif"
            and check_password_hash(
                member["password_hash"],
                password,
            )
        ):

            session.clear()

            session.update(
                member_id=member["id"],
                member_name=member["name"],
                member_role=member["role"]
            )

            # -----------------------------------------------------
            # CONTRÔLER LE MOT DE PASSE PROVISOIRE
            # -----------------------------------------------------

            if member.get("must_change_password", False):

                flash(
                    "Votre mot de passe a été réinitialisé. "
                    "Veuillez en choisir un nouveau pour accéder à votre espace.",
                    "warning"
                )

                return redirect(url_for("change_password"))

            return redirect(url_for("dashboard"))

        flash(
            "Adresse e-mail, mot de passe incorrect ou compte inactif.",
            "error",
        )

    return render_template(
        "login.html"
    )

# =========================================================
# MOT DE PASSE OUBLIÉ
# =========================================================

@app.route(
    "/mot-de-passe-oublie",
    methods=["GET", "POST"]
)
def forgot_password():

    if request.method == "POST":

        email = request.form.get(
            "email",
            "",
        ).strip().lower()

        # Message volontairement générique
        # afin de ne pas révéler si l'adresse existe.
        success_message = (
            "Si cette adresse correspond à un compte, "
            "un lien de réinitialisation vous sera envoyé."
        )

        if not email:
            flash(
                success_message,
                "success",
            )
            return redirect(
                url_for("forgot_password")
            )

        database = db()

        member = database.execute(
            """
            SELECT
                id,
                name,
                email,
                status
            FROM members
            WHERE LOWER(email) = %s
            """,
            (email,),
        ).fetchone()

        # Si aucun membre ne correspond,
        # on affiche quand même le même message.
        if not member:
            flash(
                success_message,
                "success",
            )
            return redirect(
                url_for("forgot_password")
            )

        # On ne permet pas la réinitialisation
        # d'un compte qui n'est pas actif.
        if member["status"] != "Actif":
            flash(
                success_message,
                "success",
            )
            return redirect(
                url_for("forgot_password")
            )

        # Supprimer les anciennes demandes
        # non utilisées pour ce membre.
        database.execute(
            """
            DELETE FROM password_reset_tokens
            WHERE member_id = %s
              AND used_at IS NULL
            """,
            (member["id"],),
        )

        # Token sécurisé.
        raw_token = secrets.token_urlsafe(48)

        # On ne stocke jamais le token original.
        token_hash = hashlib.sha256(
            raw_token.encode("utf-8")
        ).hexdigest()

        # Validité : 30 minutes.
        expires_at = datetime.now() + timedelta(
            minutes=30
        )

        database.execute(
            """
            INSERT INTO password_reset_tokens
            (
                member_id,
                token_hash,
                expires_at
            )
            VALUES (%s, %s, %s)
            """,
            (
                member["id"],
                token_hash,
                expires_at,
            ),
        )

        database.commit()

        # Adresse de base du site.
        site_url = os.getenv(
            "SITE_URL",
            request.url_root.rstrip("/"),
        )

        reset_url = (
            site_url
            + url_for(
                "reset_password",
                token=raw_token,
            )
        )

        email_text = f"""Bonjour {member["name"]},

Une demande de réinitialisation de votre mot de passe
pour votre espace membre VIDELINA a été effectuée.

Pour créer un nouveau mot de passe, utilisez le lien suivant :

{reset_url}

Ce lien est valable pendant 30 minutes et ne peut être
utilisé qu'une seule fois.

Si vous n'êtes pas à l'origine de cette demande,
vous pouvez simplement ignorer cet e-mail.

Respectable Loge Mixte VIDELINA
VIDELINA ESPACE MEMBRE
"""

        try:

            resend.Emails.send(
                {
                    "from": os.getenv(
                        "MAIL_FROM",
                        "onboarding@resend.dev",
                    ),
                    "to": [member["email"]],
                    "subject": (
                        "Réinitialisation de votre "
                        "mot de passe — VIDELINA"
                    ),
                    "text": email_text,
                }
            )

        except Exception as error:

            database.rollback()

            print(
                f"❌ Erreur envoi e-mail Resend : {error}"
            )

            # Supprimer le token qui vient d'être créé
            # puisque l'e-mail n'a pas pu partir.
            database.execute(
                """
                DELETE FROM password_reset_tokens
                WHERE token_hash = %s
                """,
                (token_hash,),
            )

            database.commit()

        flash(
            success_message,
            "success",
        )

        return redirect(
            url_for("forgot_password")
        )

    return render_template(
        "forgot_password.html"
    )

# =========================================================
# RÉINITIALISATION DU MOT DE PASSE
# =========================================================

@app.route(
    "/mot-de-passe-reinitialiser/<token>",
    methods=["GET", "POST"]
)
def reset_password(token):

    database = db()

    # Calculer l'empreinte du token reçu.
    token_hash = hashlib.sha256(
        token.encode("utf-8")
    ).hexdigest()

    reset_request = database.execute(
        """
        SELECT
            prt.id,
            prt.member_id,
            prt.expires_at,
            prt.used_at,
            m.name,
            m.email
        FROM password_reset_tokens prt
        JOIN members m
            ON m.id = prt.member_id
        WHERE prt.token_hash = %s
        """,
        (token_hash,),
    ).fetchone()

    # Token inexistant
    if not reset_request:

        flash(
            "Ce lien de réinitialisation est invalide.",
            "error",
        )

        return redirect(
            url_for("login")
        )

    # Token déjà utilisé
    if reset_request["used_at"] is not None:

        flash(
            "Ce lien de réinitialisation a déjà été utilisé.",
            "error",
        )

        return redirect(
            url_for("login")
        )

    # Token expiré
    if reset_request["expires_at"] <= datetime.now():

        flash(
            "Ce lien de réinitialisation a expiré.",
            "error",
        )

        return redirect(
            url_for("forgot_password")
        )

    if request.method == "POST":

        new_password = request.form.get(
            "nouveau_mot_de_passe",
            "",
        )

        confirmation = request.form.get(
            "confirmation",
            "",
        )

        # Vérification de la longueur
        if len(new_password) < 8:

            flash(
                "Le nouveau mot de passe doit contenir au moins 8 caractères.",
                "error",
            )

            return render_template(
                "reset_password.html"
            )

        # Vérification de la confirmation
        if new_password != confirmation:

            flash(
                "Les deux nouveaux mots de passe ne correspondent pas.",
                "error",
            )

            return render_template(
                "reset_password.html"
            )

        # Nouveau hash
        new_password_hash = generate_password_hash(
            new_password
        )

        try:

            # Modifier le mot de passe
            database.execute(
                """
                UPDATE members
                SET password_hash = %s
                WHERE id = %s
                """,
                (
                    new_password_hash,
                    reset_request["member_id"],
                ),
            )

            # Invalider immédiatement le token
            database.execute(
                """
                UPDATE password_reset_tokens
                SET used_at = CURRENT_TIMESTAMP
                WHERE id = %s
                """,
                (
                    reset_request["id"],
                ),
            )

            database.commit()

        except Exception:

            database.rollback()

            app.logger.exception(
                "Erreur lors de la réinitialisation du mot de passe."
            )

            flash(
                "Impossible de réinitialiser le mot de passe.",
                "error",
            )

            return render_template(
                "reset_password.html"
            )

        flash(
            "Votre mot de passe a été réinitialisé avec succès.",
            "success",
        )

        return redirect(
            url_for("login")
        )

    return render_template(
        "reset_password.html"
    )

# =========================================================
# CHANGEMENT DE MOT DE PASSE
# =========================================================

@app.route(
    "/mot-de-passe",
    methods=["GET", "POST"]
)
@login_required
def change_password():

    if request.method == "POST":

        old_password = request.form.get(
            "ancien_mot_de_passe", ""
        )

        new_password = request.form.get(
            "nouveau_mot_de_passe", ""
        )

        confirmation = request.form.get(
            "confirmation", ""
        )

        member = db().execute(
            """
            SELECT password_hash
            FROM members
            WHERE id = %s
            """,
            (session["member_id"],),
        ).fetchone()

        if not member:

            flash("Membre introuvable.", "error")

            return redirect(url_for("dashboard"))

        if not check_password_hash(
            member["password_hash"],
            old_password,
        ):

            flash(
                "Votre ancien mot de passe est incorrect.",
                "error",
            )

            return render_template("change_password.html")

        if len(new_password) < 8:

            flash(
                "Le nouveau mot de passe doit contenir au moins 8 caractères.",
                "error",
            )

            return render_template("change_password.html")

        if new_password != confirmation:

            flash(
                "Les deux nouveaux mots de passe ne correspondent pas.",
                "error",
            )

            return render_template("change_password.html")

        # -------------------------------------------------
        # ENREGISTRER LE NOUVEAU MOT DE PASSE
        # -------------------------------------------------

        db().execute(
            """
            UPDATE members
            SET
                password_hash = %s,
                must_change_password = FALSE
            WHERE id = %s
            """,
            (
                generate_password_hash(new_password),
                session["member_id"],
            ),
        )

        db().commit()

        flash(
            "Votre mot de passe a été modifié avec succès.",
            "success",
        )

        return redirect(url_for("dashboard"))

    return render_template("change_password.html")


# =========================================================
# DÉCONNEXION
# =========================================================

@app.get("/deconnexion")
def logout():

    session.clear()

    return redirect(
        url_for("home")
    )

# =========================================================
# STOCKAGE DES PHOTOS DES MEMBRES DANS NEON
# =========================================================

def televerser_photo_membre(photo_bytes, member_id):
    """
    Enregistre la photo dans members.photo_data.
    La photo est déjà préparée au format JPEG.
    """
    if not photo_bytes:
        raise ValueError("Les données de la photo sont vides.")

    conn = db()

    resultat = conn.execute(
        """
        UPDATE members
        SET photo_data = %s,
            photo_filename = %s
        WHERE id = %s
        RETURNING id
        """,
        (
            photo_bytes,
            f"member-{member_id}.jpg",
            member_id,
        ),
    ).fetchone()

    if not resultat:
        raise ValueError(
            f"Aucun membre trouvé avec l'identifiant {member_id}."
        )

    return f"member-{member_id}.jpg"


def supprimer_photo_membre(member_id):
    """
    Supprime les données de la photo d'un membre dans Neon.
    """
    if not member_id:
        return

    conn = db()

    conn.execute(
        """
        UPDATE members
        SET photo_data = NULL,
            photo_filename = NULL
        WHERE id = %s
        """,
        (member_id,),
    )


def url_photo_membre(member_id):
    """
    Construit l'URL de la route qui affichera la photo.
    """
    if not member_id:
        return None

    return url_for(
        "photo_membre",
        member_id=member_id,
    )


# =========================================================
# TABLEAU DE BORD
# =========================================================

@app.get("/membres")
@login_required
def dashboard():

    database = db()



    counts = {

        "members": database.execute(
            """
            SELECT COUNT(*) AS total
            FROM members
            WHERE status = 'Actif'
            """
        ).fetchone()["total"],

        "meetings": database.execute(
            """
            SELECT COUNT(*) AS total
            FROM meetings
            WHERE meeting_date >= %s
            """,
            (date.today().isoformat(),),
        ).fetchone()["total"],

        "documents": database.execute(
            """
            SELECT COUNT(*) AS total
            FROM documents
            """
        ).fetchone()["total"],

        "library": database.execute(
            """
            SELECT COUNT(*) AS total
            FROM library_items
            """
        ).fetchone()["total"],

        "news": database.execute(
            """
            SELECT COUNT(*) AS total
            FROM news
            """
        ).fetchone()["total"],

        "activities": database.execute(
            """
            SELECT COUNT(*) AS total
            FROM activities
            """
        ).fetchone()["total"],

        "actions": database.execute(
            """
            SELECT COUNT(*) AS total
            FROM actions
            """
        ).fetchone()["total"],

        # Messages envoyés depuis le formulaire public
        "messages": database.execute(
            """
            SELECT COUNT(*) AS total
            FROM contact_messages
            WHERE is_read = FALSE
            """
        ).fetchone()["total"],
    }

    meetings = database.execute(
        """
        SELECT *
        FROM meetings
        ORDER BY meeting_date
        LIMIT 6
        """
    ).fetchall()

    documents = database.execute(
        """
        SELECT *
        FROM documents
        ORDER BY title
        LIMIT 6
        """
    ).fetchall()

    return render_template(
        "dashboard.html",
        counts=counts,
        meetings=meetings,
        documents=documents,
    )


# =========================================================
# GESTION DES MEMBRES
# =========================================================

@app.route("/membres/gestion", methods=["GET", "POST"])
@login_required
@admin_required
def manage_members():

    database = db()

    # =====================================================
    # AJOUT D'UN MEMBRE
    # =====================================================

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        role = request.form.get("role", "Membre").strip()
        grade = request.form.get("grade", "Apprenti").strip()
        password = request.form.get("password", "")

        date_initiation = (
            request.form.get("date_initiation", "").strip() or None
        )
        date_augmentation = (
            request.form.get("date_augmentation", "").strip() or None
        )
        date_elevation = (
            request.form.get("date_elevation", "").strip() or None
        )

        photo = request.files.get("photo")

        # Validation du rôle
        if role not in ALLOWED_ROLES:
            role = "Membre"

        # Validation du grade
        if grade not in ALLOWED_GRADES:
            grade = "Apprenti"

        # Validation des champs obligatoires
        if not name or not email or len(password) < 8:

            flash(
                "Indiquez le nom, l'e-mail et un mot de passe "
                "d'au moins 8 caractères.",
                "error",
            )

        else:

            try:
                # Préparer la photo avant l'insertion.
                # Si aucune photo n'est fournie, photo_bytes reste None.
                photo_bytes = None

                if photo and photo.filename:
                    photo_bytes = preparer_photo_membre(photo)

                # Créer le membre et enregistrer sa photo
                # dans la même requête SQL.
                                # =====================================================
                # DONNÉES DU DOSSIER INDIVIDUEL
                # =====================================================

                date_naissance = (
                    request.form.get("date_naissance", "").strip() or None
                )

                lieu_naissance = request.form.get("lieu_naissance", "").strip()
                sexe = request.form.get("sexe", "").strip()
                nationalite = request.form.get("nationalite", "").strip()
                etat_civil = request.form.get("etat_civil", "").strip()

                adresse = request.form.get("adresse", "").strip()
                commune = request.form.get("commune", "").strip()
                departement = request.form.get("departement", "").strip()
                telephone = request.form.get("telephone", "").strip()
                telephone_secondaire = request.form.get(
                    "telephone_secondaire", ""
                ).strip()

                profession = request.form.get("profession", "").strip()
                employeur = request.form.get("employeur", "").strip()
                fonction_professionnelle = request.form.get(
                    "fonction_professionnelle", ""
                ).strip()
                adresse_professionnelle = request.form.get(
                    "adresse_professionnelle", ""
                ).strip()
                telephone_professionnel = request.form.get(
                    "telephone_professionnel", ""
                ).strip()

                loge_initiation = request.form.get(
                    "loge_initiation", ""
                ).strip()

                loge_origine = request.form.get(
                    "loge_origine", ""
                ).strip()

                date_affiliation = (
                    request.form.get("date_affiliation", "").strip() or None
                )

                fonctions_actuelles = request.form.get(
                    "fonctions_actuelles", ""
                ).strip()

                anciennes_fonctions = request.form.get(
                    "anciennes_fonctions", ""
                ).strip()

                date_inscription = (
                    request.form.get("date_inscription", "").strip() or None
                )

                contact_urgence_nom = request.form.get(
                    "contact_urgence_nom", ""
                ).strip()

                contact_urgence_telephone = request.form.get(
                    "contact_urgence_telephone", ""
                ).strip()

                contact_urgence_relation = request.form.get(
                    "contact_urgence_relation", ""
                ).strip()

                # =====================================================
                # INSERTION DU MEMBRE
                # =====================================================

                member = database.execute(
                    """
                    INSERT INTO members (
                        name,
                        email,
                        password_hash,
                        role,
                        grade,
                        status,

                        date_initiation,
                        date_augmentation,
                        date_elevation,

                        photo_data,
                        photo_filename,

                        date_naissance,
                        lieu_naissance,
                        sexe,
                        nationalite,
                        etat_civil,

                        adresse,
                        commune,
                        departement,
                        telephone,
                        telephone_secondaire,

                        profession,
                        employeur,
                        fonction_professionnelle,
                        adresse_professionnelle,
                        telephone_professionnel,

                        loge_initiation,
                        loge_origine,
                        date_affiliation,

                        fonctions_actuelles,
                        anciennes_fonctions,

                        date_inscription,
                        contact_urgence_nom,
                        contact_urgence_telephone,
                        contact_urgence_relation
                    )
                    VALUES (
                        %s, %s, %s, %s, %s, %s,
                        %s, %s, %s,
                        %s, %s,
                        %s, %s, %s, %s, %s,
                        %s, %s, %s, %s, %s,
                        %s, %s, %s, %s, %s,
                        %s, %s, %s,
                        %s, %s,
                        %s, %s, %s, %s
                    )
                    RETURNING id
                    """,
                    (
                        name,
                        email,
                        generate_password_hash(password),
                        role,
                        grade,
                        "Actif",

                        date_initiation,
                        date_augmentation,
                        date_elevation,

                        photo_bytes,
                        f"member-{email}.jpg" if photo_bytes else None,

                        date_naissance,
                        lieu_naissance,
                        sexe,
                        nationalite,
                        etat_civil,

                        adresse,
                        commune,
                        departement,
                        telephone,
                        telephone_secondaire,

                        profession,
                        employeur,
                        fonction_professionnelle,
                        adresse_professionnelle,
                        telephone_professionnel,

                        loge_initiation,
                        loge_origine,
                        date_affiliation,

                        fonctions_actuelles,
                        anciennes_fonctions,

                        date_inscription,
                        contact_urgence_nom,
                        contact_urgence_telephone,
                        contact_urgence_relation,
                    ),
                ).fetchone()

                database.commit()

                flash(
                    "Membre ajouté avec succès.",
                    "success",
                )

            except UniqueViolation:
                database.rollback()

                flash(
                    "Cette adresse e-mail est déjà utilisée.",
                    "error",
                )

            except Exception as error:
                database.rollback()

                print("ERREUR AJOUT MEMBRE :", error)

                flash(
                    "Une erreur est survenue lors de l'ajout "
                    "du membre.",
                    "error",
                )

    # =====================================================
    # RECHERCHE
    # =====================================================

    search = request.args.get("q", "").strip()

    # =====================================================
    # REQUÊTE DES MEMBRES
    # =====================================================

    base_query = """
        SELECT
            m.id,
            m.name,
            m.email,
            m.role,
            m.grade,
            m.status,
            m.photo_filename,
            m.date_initiation,
            m.date_augmentation,
            m.date_elevation,
            b.id AS badge_id,
            b.token AS badge_token,
            b.status AS badge_status,
            b.created_at AS badge_created_at,
            b.revoked_at AS badge_revoked_at
        FROM members m
        LEFT JOIN badges b
            ON b.member_id = m.id
    """

    if search:

        pattern = f"%{search}%"

        base_query += """
            WHERE
                m.name ILIKE %s
                OR m.email ILIKE %s
                OR m.role ILIKE %s
                OR m.grade ILIKE %s
                OR m.status ILIKE %s
            ORDER BY m.name ASC
        """

        members = database.execute(
            base_query,
            (
                pattern,
                pattern,
                pattern,
                pattern,
                pattern,
            ),
        ).fetchall()

    else:

        base_query += """
            ORDER BY m.name ASC
        """

        members = database.execute(
            base_query
        ).fetchall()

    # =====================================================
    # URL DES PHOTOS
    # =====================================================

    for member in members:

        if member["photo_filename"]:
            member["photo_url"] = url_photo_membre(member["id"])
        else:
            member["photo_url"] = None

    # =====================================================
    # AFFICHAGE
    # =====================================================

    return render_template(
        "members.html",
        members=members,
        search=search,
    )

# =========================================================
# DONNÉES COMMUNES POUR LES EXPORTATIONS
# =========================================================

def get_members_for_export(search=""):

    database = db()

    query = """
        SELECT
            id,
            name,
            date_naissance,
            sexe,
            telephone,
            profession,
            email,
            role
        FROM members
    """

    params = []

    if search:

        pattern = f"%{search}%"

        query += """
            WHERE
                name ILIKE %s
                OR email ILIKE %s
                OR role ILIKE %s
                OR grade ILIKE %s
                OR status ILIKE %s
        """

        params = [
            pattern,
            pattern,
            pattern,
            pattern,
            pattern,
        ]

    query += " ORDER BY name ASC"

    return database.execute(query, params).fetchall()

# =========================================================
# IDENTITÉ VISUELLE ET COORDONNÉES OFFICIELLES VIDELINA
# =========================================================

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"

LOGO_VIDELINA = STATIC_DIR / "Logo Videlina.png"
SCEAU_GLTFA = STATIC_DIR / "SCEAU-GLTFA.png"
SIGNATURE_VIDELINA = STATIC_DIR / "Siyati-Hansly.png"

LOGE_NOM = "RESPECTABLE LOGE MIXTE VIDELINA N° 1"
LOGE_ORIENT = "Orient de Terrier-Rouge"
LOGE_OBEDIENCE = (
    "Grande Loge Traditionnelle Française et des Amériques (GLTFA)"
)

LOGE_DEVISE = "In Omnibus et per Omnia Luceamus"

LOGE_ADRESSE = (
    "Rue Vidélina, l'autre côté du pont, "
    "Terrier-Rouge, Nord-Est, Haïti, W.I."
)

LOGE_TELEPHONES = "+509 4277-3177 / 3123-0043"

LOGE_EMAIL = "respectablelogemixtevidelina@gmail.com"


def image_export_disponible(chemin):
    """Vérifie la disponibilité d'une image officielle."""
    return chemin.exists() and chemin.is_file()

# =========================================================
# EXPORTER LA LISTE DES MEMBRES EN EXCEL
# =========================================================

# =========================================================
# EXPORTER LA LISTE DES MEMBRES EN EXCEL
# =========================================================

@app.route("/membres/exporter/excel")
@login_required
@admin_required
def export_members_excel():

    search = request.args.get("q", "").strip()
    members = get_members_for_export(search)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Membres VIDELINA"

    # =====================================================
    # PALETTE INSTITUTIONNELLE
    # =====================================================

    BORDEAUX = "6E0202"
    OR = "B68A3D"
    CREME = "F6F2E9"
    BLANC = "FFFFFF"
    GRIS = "666666"

    # =====================================================
    # CONFIGURATION GÉNÉRALE
    # =====================================================

    sheet.sheet_view.showGridLines = False

    column_widths = {
        "A": 19,
        "B": 30,
        "C": 21,
        "D": 14,
        "E": 21,
        "F": 27,
        "G": 36,
        "H": 25,
    }

    for column, width in column_widths.items():
        sheet.column_dimensions[column].width = width

    # =====================================================
    # LOGOS OFFICIELS
    # =====================================================

    if image_export_disponible(LOGO_VIDELINA):

        logo = ExcelImage(str(LOGO_VIDELINA))
        logo.width = 100
        logo.height = 100

        sheet.add_image(logo, "A1")

    if image_export_disponible(SCEAU_GLTFA):

        sceau = ExcelImage(str(SCEAU_GLTFA))
        sceau.width = 95
        sceau.height = 95

        sheet.add_image(sceau, "H1")

    # =====================================================
    # EN-TÊTE INSTITUTIONNEL
    # =====================================================

    sheet.merge_cells("B1:G1")
    sheet["B1"] = LOGE_NOM

    sheet["B1"].font = Font(
        name="Arial",
        size=15,
        bold=True,
        color=BORDEAUX,
    )

    sheet["B1"].alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True,
    )

    sheet.merge_cells("B2:G2")
    sheet["B2"] = LOGE_ORIENT

    sheet["B2"].font = Font(
        name="Arial",
        size=11,
        bold=True,
        color=OR,
    )

    sheet["B2"].alignment = Alignment(horizontal="center")

    sheet.merge_cells("B3:G3")
    sheet["B3"] = LOGE_OBEDIENCE

    sheet["B3"].font = Font(
        name="Arial",
        size=9,
        italic=True,
        color=GRIS,
    )

    sheet["B3"].alignment = Alignment(
        horizontal="center",
        wrap_text=True,
    )

    sheet.merge_cells("B4:G4")
    sheet["B4"] = LOGE_DEVISE

    sheet["B4"].font = Font(
        name="Arial",
        size=11,
        bold=True,
        italic=True,
        color=BORDEAUX,
    )

    sheet["B4"].alignment = Alignment(horizontal="center")

    sheet.row_dimensions[1].height = 30
    sheet.row_dimensions[2].height = 23
    sheet.row_dimensions[3].height = 25
    sheet.row_dimensions[4].height = 25

    # =====================================================
    # COORDONNÉES OFFICIELLES
    # =====================================================

    sheet.merge_cells("A5:H5")

    sheet["A5"] = LOGE_ADRESSE

    sheet["A5"].font = Font(
        name="Arial",
        size=9,
        color=GRIS,
    )

    sheet["A5"].alignment = Alignment(horizontal="center")

    sheet.merge_cells("A6:H6")

    sheet["A6"] = (
        f"Tél. : {LOGE_TELEPHONES}  |  "
        f"Email : {LOGE_EMAIL}"
    )

    sheet["A6"].font = Font(
        name="Arial",
        size=9,
        color=GRIS,
    )

    sheet["A6"].alignment = Alignment(
        horizontal="center",
        wrap_text=True,
    )

    # =====================================================
    # DATE ET EFFECTIF
    # =====================================================

    sheet.merge_cells("A8:H8")

    sheet["A8"] = (
        "ANNUAIRE OFFICIEL DES MEMBRES\n"
        f"Date d'édition : {datetime.now().strftime('%d/%m/%Y à %H:%M')} "
        f"| Effectif : {len(members)} membre(s)"
    )

    sheet["A8"].font = Font(
        name="Arial",
        size=11,
        bold=True,
        color=BLANC,
    )

    sheet["A8"].fill = PatternFill(
        "solid",
        fgColor=BORDEAUX,
    )

    sheet["A8"].alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True,
    )

    sheet.row_dimensions[8].height = 38

    # =====================================================
    # EN-TÊTES DU TABLEAU
    # =====================================================

    headers = [
        "Matricule",
        "Nom complet",
        "Date de naissance",
        "Sexe",
        "Téléphone",
        "Profession",
        "Adresse e-mail",
        "Fonction en Loge",
    ]

    header_row = 10

    for column, header in enumerate(headers, start=1):

        cell = sheet.cell(
            row=header_row,
            column=column,
            value=header,
        )

        cell.font = Font(
            name="Arial",
            size=10,
            bold=True,
            color=BLANC,
        )

        cell.fill = PatternFill(
            "solid",
            fgColor=BORDEAUX,
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

    sheet.row_dimensions[header_row].height = 32

    # =====================================================
    # DONNÉES DES MEMBRES
    # =====================================================

    for row_number, member in enumerate(members, start=11):

        date_value = member["date_naissance"]

        if isinstance(date_value, datetime):
            date_value = date_value.date()

        matricule = f"RLMV-{member['id']:05d}"

        values = [
            matricule,
            member["name"] or "",
            date_value,
            member["sexe"] or "",
            member["telephone"] or "",
            member["profession"] or "",
            member["email"] or "",
            member["role"] or "",
        ]

        for column, value in enumerate(values, start=1):

            if isinstance(value, str) and value.startswith(
                ("=", "+", "-", "@")
            ):
                value = "'" + value

            cell = sheet.cell(
                row=row_number,
                column=column,
                value=value,
            )

            cell.font = Font(
                name="Arial",
                size=10,
                color="333333",
            )

            cell.alignment = Alignment(
                vertical="center",
                wrap_text=True,
            )

            if column == 3 and value:
                cell.number_format = "DD/MM/YYYY"

            if row_number % 2 == 0:

                cell.fill = PatternFill(
                    "solid",
                    fgColor=CREME,
                )

        sheet.row_dimensions[row_number].height = 27

    # =====================================================
    # BORDURES DU TABLEAU
    # =====================================================

    thin_border = Border(
        bottom=Side(
            style="thin",
            color="D9CFBF",
        )
    )

    for row in sheet.iter_rows(
        min_row=header_row,
        max_row=sheet.max_row,
        min_col=1,
        max_col=8,
    ):

        for cell in row:
            cell.border = thin_border

    # =====================================================
    # SIGNATURE OFFICIELLE
    # =====================================================

    signature_row = sheet.max_row + 3

    if image_export_disponible(SIGNATURE_VIDELINA):

        signature = ExcelImage(str(SIGNATURE_VIDELINA))
        signature.width = 150
        signature.height = 65

        sheet.add_image(
            signature,
            f"G{signature_row}",
        )

    sheet.merge_cells(
        start_row=signature_row + 5,
        start_column=6,
        end_row=signature_row + 5,
        end_column=8,
    )

    sheet.cell(
        row=signature_row + 5,
        column=6,
        value="Signature et authentification",
    )

    sheet.cell(
        row=signature_row + 5,
        column=6,
    ).font = Font(
        name="Arial",
        size=9,
        bold=True,
        color=BORDEAUX,
    )

    sheet.cell(
        row=signature_row + 5,
        column=6,
    ).alignment = Alignment(horizontal="center")

    # =====================================================
    # FINITIONS ET IMPRESSION
    # =====================================================

    sheet.freeze_panes = "A11"

    if sheet.max_row >= header_row:
        sheet.auto_filter.ref = (
            f"A{header_row}:H{11 + len(members) - 1}"
            if members else f"A{header_row}:H{header_row}"
        )

    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0

    sheet.sheet_properties.pageSetUpPr.fitToPage = True

    sheet.page_margins.left = 0.25
    sheet.page_margins.right = 0.25
    sheet.page_margins.top = 0.5
    sheet.page_margins.bottom = 0.5

    sheet.print_title_rows = "1:10"
    sheet.print_area = f"A1:H{signature_row + 5}"

    # =====================================================
    # GÉNÉRATION DU FICHIER
    # =====================================================

    output = BytesIO()

    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Annuaire_Membres_VIDELINA.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
    )


# =========================================================
# EXPORTER LA LISTE DES MEMBRES EN PDF
# =========================================================

@app.route("/membres/exporter/pdf")
@login_required
@admin_required
def export_members_pdf():

    search = request.args.get("q", "").strip()
    members = get_members_for_export(search)

    output = BytesIO()

    document = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        rightMargin=8 * mm,
        leftMargin=8 * mm,
        topMargin=8 * mm,
        bottomMargin=20 * mm,
        title="Annuaire officiel des membres VIDELINA",
        author=LOGE_NOM,
    )

    styles = getSampleStyleSheet()

    # =====================================================
    # STYLES
    # =====================================================

    title_style = ParagraphStyle(
        "VidelinaTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=14,
        leading=17,
        textColor=colors.HexColor("#6E0202"),
        alignment=TA_CENTER,
        spaceAfter=3,
    )

    subtitle_style = ParagraphStyle(
        "VidelinaSubtitle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=10,
        textColor=colors.HexColor("#B68A3D"),
        alignment=TA_CENTER,
        spaceAfter=3,
    )

    obedience_style = ParagraphStyle(
        "VidelinaObedience",
        parent=styles["Normal"],
        fontName="Helvetica-Oblique",
        fontSize=8,
        textColor=colors.HexColor("#555555"),
        alignment=TA_CENTER,
        spaceAfter=3,
    )

    motto_style = ParagraphStyle(
        "VidelinaMotto",
        parent=styles["Normal"],
        fontName="Helvetica-BoldOblique",
        fontSize=9,
        textColor=colors.HexColor("#6E0202"),
        alignment=TA_CENTER,
        spaceAfter=4,
    )

    contact_style = ParagraphStyle(
        "VidelinaContact",
        parent=styles["Normal"],
        fontSize=7,
        leading=10,
        textColor=colors.HexColor("#555555"),
        alignment=TA_CENTER,
    )

    info_style = ParagraphStyle(
        "VidelinaInfo",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=9,
        textColor=colors.white,
        alignment=TA_CENTER,
        leading=12,
    )

    header_style = ParagraphStyle(
        "VidelinaHeader",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=7,
        leading=9,
        textColor=colors.white,
        alignment=TA_CENTER,
    )

    cell_style = ParagraphStyle(
        "VidelinaCell",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=6.5,
        leading=8,
        textColor=colors.HexColor("#333333"),
        wordWrap="CJK",
    )

    signature_style = ParagraphStyle(
        "VidelinaSignature",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=8,
        leading=11,
        textColor=colors.HexColor("#6E0202"),
        alignment=TA_CENTER,
    )

    # =====================================================
    # CONTENU DU DOCUMENT
    # =====================================================

    story = []

    # =====================================================
    # LOGOS ET EN-TÊTE INSTITUTIONNEL
    # =====================================================

    logo_cell = ""

    if image_export_disponible(LOGO_VIDELINA):

        logo_cell = PDFImage(
            str(LOGO_VIDELINA),
            width=25 * mm,
            height=25 * mm,
            kind="proportional",
        )

    sceau_cell = ""

    if image_export_disponible(SCEAU_GLTFA):

        sceau_cell = PDFImage(
            str(SCEAU_GLTFA),
            width=25 * mm,
            height=25 * mm,
            kind="proportional",
        )

    institution = [

        Paragraph(
            escape(LOGE_NOM),
            title_style,
        ),

        Paragraph(
            escape(LOGE_ORIENT),
            subtitle_style,
        ),

        Paragraph(
            escape(LOGE_OBEDIENCE),
            obedience_style,
        ),

        Paragraph(
            escape(LOGE_DEVISE),
            motto_style,
        ),

        Paragraph(
            escape(LOGE_ADRESSE),
            contact_style,
        ),

        Paragraph(
            f"Tél. : {escape(LOGE_TELEPHONES)}"
            f"<br/>Courriel : {escape(LOGE_EMAIL)}",
            contact_style,
        ),

    ]

    header_table = Table(
        [[logo_cell, institution, sceau_cell]],
        colWidths=[
            30 * mm,
            225 * mm,
            30 * mm,
        ],
        rowHeights=[30 * mm],
        hAlign="CENTER",
    )

    header_table.setStyle(
        TableStyle([

            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

            ("LEFTPADDING", (0, 0), (-1, -1), 2),
            ("RIGHTPADDING", (0, 0), (-1, -1), 2),

            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),

        ])
    )

    story.append(header_table)
    story.append(Spacer(1, 4 * mm))

    # =====================================================
    # TITRE DU DOCUMENT
    # =====================================================

    info_table = Table(
        [[
            Paragraph(
                (
                    "ANNUAIRE OFFICIEL DES MEMBRES"
                    "<br/>"
                    f"Date d'édition : "
                    f"{datetime.now().strftime('%d/%m/%Y à %H:%M')}"
                    f" &nbsp; | &nbsp; "
                    f"Effectif : {len(members)} membre(s)"
                ),
                info_style,
            )
        ]],
        colWidths=[285 * mm],
    )

    info_table.setStyle(
        TableStyle([

            ("BACKGROUND", (0, 0), (-1, -1),
             colors.HexColor("#6E0202")),

            ("BOX", (0, 0), (-1, -1), 0.7,
             colors.HexColor("#B68A3D")),

            ("TOPPADDING", (0, 0), (-1, -1), 7),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),

        ])
    )

    story.append(info_table)
    story.append(Spacer(1, 4 * mm))

    # =====================================================
    # TABLEAU DES MEMBRES
    # =====================================================

    headers = [
        "Matricule",
        "Nom complet",
        "Date de naissance",
        "Sexe",
        "Téléphone",
        "Profession",
        "Adresse e-mail",
        "Fonction en Loge",
    ]

    table_data = [[
        Paragraph(escape(header), header_style)
        for header in headers
    ]]

    for member in members:

        date_value = member["date_naissance"]

        if isinstance(date_value, datetime):
            date_value = date_value.date()

        date_text = (
            date_value.strftime("%d/%m/%Y")
            if date_value
            else ""
        )

        values = [
            f"RLMV-{member['id']:05d}",
            member["name"] or "",
            date_text,
            member["sexe"] or "",
            member["telephone"] or "",
            member["profession"] or "",
            member["email"] or "",
            member["role"] or "",
        ]

        table_data.append([

            Paragraph(
                escape(str(value)),
                cell_style,
            )

            for value in values

        ])

    column_widths = [
        20 * mm,
        43 * mm,
        26 * mm,
        16 * mm,
        24 * mm,
        38 * mm,
        50 * mm,
        60 * mm,
    ]

    table = Table(
        table_data,
        colWidths=column_widths,
        repeatRows=1,
        hAlign="CENTER",
    )

    table.setStyle(
        TableStyle([

            ("BACKGROUND", (0, 0), (-1, 0),
             colors.HexColor("#6E0202")),

            ("TEXTCOLOR", (0, 0), (-1, 0),
             colors.white),

            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

            ("ALIGN", (0, 0), (-1, 0), "CENTER"),

            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                colors.white,
                colors.HexColor("#F6F2E9"),
            ]),

            ("GRID", (0, 0), (-1, -1), 0.35,
             colors.HexColor("#D9CFBF")),

            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),

            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),

        ])
    )

    story.append(table)

    # =====================================================
    # SIGNATURE OFFICIELLE
    # =====================================================

    story.append(Spacer(1, 8 * mm))

    signature_image = ""

    if image_export_disponible(SIGNATURE_VIDELINA):

        signature_image = PDFImage(
            str(SIGNATURE_VIDELINA),
            width=38 * mm,
            height=17 * mm,
            kind="proportional",
        )

    signature_content = [

        Paragraph(
            "Pour authentification",
            signature_style,
        ),

        Spacer(1, 1 * mm),

    ]

    if signature_image:
        signature_content.append(signature_image)

    signature_content.append(
        Paragraph(
            "Signature autorisée",
            signature_style,
        )
    )

    signature_table = Table(
        [
            ["", signature_content],
        ],
        colWidths=[
            190 * mm,
            90 * mm,
        ],
    )

    signature_table.setStyle(
        TableStyle([

            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

            ("LINEABOVE", (1, 0), (1, 0), 0.8,
             colors.HexColor("#B68A3D")),

            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),

        ])
    )

    story.append(signature_table)

    # =====================================================
    # PIED DE PAGE
    # =====================================================

    def footer(canvas, doc):

        canvas.saveState()

        page_width, page_height = landscape(A4)

        canvas.setStrokeColor(
            colors.HexColor("#B68A3D")
        )

        canvas.setLineWidth(0.6)

        canvas.line(
            8 * mm,
            13 * mm,
            page_width - 8 * mm,
            13 * mm,
        )

        canvas.setFont("Helvetica-Bold", 7)

        canvas.setFillColor(
            colors.HexColor("#6E0202")
        )

        canvas.drawString(
            8 * mm,
            8 * mm,
            "RESPECTABLE LOGE MIXTE VIDELINA N° 1",
        )

        canvas.setFont("Helvetica-Oblique", 7)

        canvas.drawCentredString(
            page_width / 2,
            8 * mm,
            LOGE_DEVISE,
        )

        canvas.setFont("Helvetica", 7)

        canvas.drawRightString(
            page_width - 8 * mm,
            8 * mm,
            f"Page {doc.page}",
        )

        canvas.restoreState()

    # =====================================================
    # CONSTRUCTION DU DOCUMENT
    # =====================================================

    document.build(
        story,
        onFirstPage=footer,
        onLaterPages=footer,
    )

    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Annuaire_Membres_VIDELINA.pdf",
        mimetype="application/pdf",
    )

# =========================================================
# DOSSIER COMPLET D'UN MEMBRE
# =========================================================

@app.get("/membres/<int:member_id>")
@login_required

def member_detail(member_id):

    # Un administrateur peut consulter tous les dossiers.
    # Un membre ne peut consulter que son propre dossier.

    if (
        session.get("member_role") != "Administrateur"
        and session.get("member_id") != member_id
    ):
        flash(
            "Vous n'êtes pas autorisé à consulter ce dossier.",
            "error"
        )
        return redirect(url_for("home"))

    database = db()

    # =====================================================
    # RÉCUPÉRATION DU DOSSIER COMPLET
    # =====================================================

    member = database.execute(
        """
        SELECT
            id,
            name,
            email,
            role,
            grade,
            status,
            photo_filename,

            -- IDENTITÉ CIVILE
            date_naissance,
            lieu_naissance,
            sexe,
            nationalite,
            etat_civil,

            -- COORDONNÉES
            adresse,
            commune,
            departement,
            telephone,
            telephone_secondaire,

            -- SITUATION PROFESSIONNELLE
            profession,
            employeur,
            fonction_professionnelle,
            adresse_professionnelle,
            telephone_professionnel,

            -- PARCOURS MAÇONNIQUE
            loge_initiation,
            loge_origine,
            date_affiliation,
            date_initiation,
            date_augmentation,
            date_elevation,

            -- RESPONSABILITÉS
            fonctions_actuelles,
            anciennes_fonctions,

            -- ADMINISTRATION
            date_inscription,

            -- CONTACT D'URGENCE
            contact_urgence_nom,
            contact_urgence_telephone,
            contact_urgence_relation

        FROM members

        WHERE id = %s
        """,
        (member_id,),
    ).fetchone()

    # =====================================================
    # VÉRIFICATION DU MEMBRE
    # =====================================================

    if member is None:

        flash(
            "Membre introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_members")
        )

    # =====================================================
    # MATRICULE
    # =====================================================

    member["matricule"] = (
        f"RLMV-{member['id']:05d}"
    )

    # =====================================================
    # PHOTO DU MEMBRE
    # =====================================================

    if member["photo_filename"]:

        member["photo_url"] = url_photo_membre(
            member["id"]
        )

    else:

        member["photo_url"] = None

    # =====================================================
    # AFFICHAGE DU DOSSIER
    # =====================================================

    return render_template(
        "member_detail.html",
        member=member,
    )


# =========================================================
# GÉNÉRER LE BADGE D'UN MEMBRE
# =========================================================

@app.route("/membres/<int:member_id>/generer-badge", methods=["POST"])
@login_required
@admin_required
def generer_badge(member_id):

    database = db()

    member = database.execute(
        """
        SELECT
            m.id,
            m.name,
            m.email,
            m.grade,
            m.status,
            m.photo_filename,
            m.date_initiation,
            m.date_augmentation,
            m.date_elevation

        FROM members m

        WHERE m.id = %s
        """,
        (member_id,),
    ).fetchone()

    if not member:
        flash("Membre introuvable.", "error")
        return redirect(url_for("manage_members"))

    existing_badge = database.execute(
        """
        SELECT
            id,
            status
        FROM badges
        WHERE member_id = %s
        """,
        (member_id,),
    ).fetchone()

    if existing_badge:
        flash(
            "Ce membre possède déjà un badge.",
            "error"
        )
        return redirect(
            url_for("manage_members")
        )

    token = secrets.token_urlsafe(32)

    try:

        badge = database.execute(
            """
            INSERT INTO badges (
                member_id,
                token,
                status
            )
            VALUES (
                %s,
                %s,
                %s
            )
            RETURNING id
            """,
            (
                member_id,
                token,
                "VALIDE",
            ),
        ).fetchone()

        database.commit()

    except UniqueViolation:

        database.rollback()

        flash(
            "Un badge existe déjà pour ce membre.",
            "error"
        )

        return redirect(
            url_for("manage_members")
        )

    flash(
        f"Badge généré avec succès pour {member['name']}.",
        "success"
    )

    return redirect(
        url_for(
            "voir_badge",
            badge_id=badge["id"]
        )
    )


# =========================================================
# RÉGÉNÉRER LE TOKEN / QR DU BADGE
# =========================================================

@app.route(
    "/badge/<int:badge_id>/regenerer-qr",
    methods=["POST"]
)
@login_required
@admin_required
def regenerer_qr_badge(badge_id):

    database = db()

    badge = database.execute(
        """
        SELECT
            id,
            member_id,
            status
        FROM badges
        WHERE id = %s
        """,
        (badge_id,),
    ).fetchone()

    if not badge:

        flash(
            "Badge introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_members")
        )

    # -----------------------------------------------------
    # NOUVEAU TOKEN
    # -----------------------------------------------------

    new_token = secrets.token_urlsafe(32)

    try:

        database.execute(
            """
            UPDATE badges
            SET
                token = %s,
                status = 'VALIDE',
                revoked_at = NULL
            WHERE id = %s
            """,
            (
                new_token,
                badge_id,
            ),
        )

        database.commit()

    except UniqueViolation:

        database.rollback()

        flash(
            "Impossible de générer un nouveau QR.",
            "error",
        )

        return redirect(
            url_for(
                "voir_badge",
                badge_id=badge_id,
            )
        )

    flash(
        "Le QR du badge a été régénéré avec succès.",
        "success",
    )

    return redirect(
        url_for(
            "voir_badge",
            badge_id=badge_id,
        )
    )

# =========================================================
# RÉACTIVER UN BADGE
# =========================================================

@app.route(
    "/badge/<int:badge_id>/reactiver",
    methods=["POST"]
)
@login_required
@admin_required
def reactiver_badge(badge_id):

    database = db()

    try:

        badge = database.execute(
            """
            SELECT
                id,
                status
            FROM badges
            WHERE id = %s
            FOR UPDATE
            """,
            (badge_id,),
        ).fetchone()

        if not badge:

            database.rollback()

            flash(
                "Badge introuvable.",
                "error",
            )

            return redirect(
                url_for("manage_members")
            )

        if badge["status"] == "VALIDE":

            database.rollback()

            flash(
                "Ce badge est déjà actif.",
                "info",
            )

            return redirect(
                url_for(
                    "voir_badge",
                    badge_id=badge_id,
                )
            )

        if badge["status"] != "RÉVOQUÉ":

            database.rollback()

            flash(
                "Statut du badge non reconnu.",
                "error",
            )

            return redirect(
                url_for(
                    "voir_badge",
                    badge_id=badge_id,
                )
            )

        database.execute(
            """
            UPDATE badges
            SET
                status = 'VALIDE',
                revoked_at = NULL
            WHERE id = %s
            """,
            (badge_id,),
        )

        database.commit()

        flash(
            "Badge réactivé avec succès. "
            "Le QR Code initial est de nouveau fonctionnel.",
            "success",
        )

    except Exception:

        database.rollback()

        app.logger.exception(
            "Erreur lors de la réactivation du badge."
        )

        flash(
            "Une erreur est survenue lors de la réactivation.",
            "error",
        )

    return redirect(
        url_for(
            "voir_badge",
            badge_id=badge_id,
        )
    )

# =========================================================
# AFFICHER LE BADGE D'UN MEMBRE
# =========================================================

@app.route("/badge/<int:badge_id>", methods=["GET"])
@login_required
@admin_required
def voir_badge(badge_id):

    database = db()

    badge = database.execute(
        """
        SELECT
            b.id AS badge_id,
            b.token,
            b.status AS badge_status,
            b.created_at AS badge_created_at,
            b.revoked_at AS badge_revoked_at,

            m.id AS member_id,
            m.name,
            m.email,
            m.grade,
            m.role,
            m.status AS member_status,
            m.photo_filename,
            m.date_initiation,
            m.date_augmentation,
            m.date_elevation

        FROM badges b

        INNER JOIN members m
            ON m.id = b.member_id

        WHERE b.id = %s
        """,
        (badge_id,),
    ).fetchone()

    # -----------------------------------------------------
    # VÉRIFIER SI LE BADGE EXISTE
    # -----------------------------------------------------

    if not badge:
        flash("Badge introuvable.", "error")
        return redirect(url_for("manage_members"))

    # -----------------------------------------------------
    # PHOTO DU MEMBRE STOCKÉE DANS NEON POSTGRESQL
    # -----------------------------------------------------

    if badge["photo_filename"]:
        badge["photo_url"] = url_photo_membre(
            badge["member_id"]
        )
    else:
        badge["photo_url"] = None

    # -----------------------------------------------------
    # URL DE VÉRIFICATION DU BADGE
    # -----------------------------------------------------

    verification_url = url_for(
        "verifier_badge",
        token=badge["token"],
        _external=True,
    )

    # -----------------------------------------------------
    # AFFICHER LE BADGE
    # -----------------------------------------------------

    return render_template(
        "badge.html",
        badge=badge,
        verification_url=verification_url,
    )



# =========================================================
# QR CODE DU BADGE
# =========================================================

@app.route(
    "/badge/<int:badge_id>/qr",
    methods=["GET"]
)
@login_required
@admin_required
def badge_qr(badge_id):

    database = db()

    badge = database.execute(
        """
        SELECT
            id,
            token,
            status
        FROM badges
        WHERE id = %s
        """,
        (badge_id,),
    ).fetchone()

    if not badge:

        return (
            "Badge introuvable.",
            404,
        )

    # -----------------------------------------------------
    # URL PUBLIQUE DE VÉRIFICATION
    # -----------------------------------------------------

    verification_url = url_for(
        "verifier_badge",
        token=badge["token"],
        _external=True,
    )

    # -----------------------------------------------------
    # CRÉATION DU QR CODE
    # -----------------------------------------------------

    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_H,
        box_size=20,
        border=4,
    )

    qr.add_data(verification_url)

    qr.make(fit=True)

    image = qr.make_image(
        fill_color="black",
        back_color="white",
    ).convert("RGB")

    # -----------------------------------------------------
    # CONSERVER L'IMAGE EN MÉMOIRE
    # -----------------------------------------------------

    image_buffer = BytesIO()

    image.save(
        image_buffer,
        format="PNG",
    )

    image_buffer.seek(0)

    return send_file(
        image_buffer,
        mimetype="image/png",
        download_name=f"badge-{badge_id}-qr.png",
    )


# =========================================================
# MODIFICATION DU DOSSIER INDIVIDUEL D'UN MEMBRE
# =========================================================

@app.route(
    "/membres/<int:member_id>/modifier",
    methods=["GET", "POST"]
)
@login_required
@admin_required
def modifier_membre(member_id):

    database = db()

    # -----------------------------------------------------
    # RÉCUPÉRATION DU DOSSIER COMPLET
    # -----------------------------------------------------

    member = database.execute(
        """
        SELECT
            id,
            name,
            email,
            role,
            grade,
            status,
            photo_filename,

            date_naissance,
            lieu_naissance,
            sexe,
            nationalite,
            etat_civil,

            adresse,
            commune,
            departement,
            telephone,
            telephone_secondaire,

            profession,
            employeur,
            fonction_professionnelle,
            adresse_professionnelle,
            telephone_professionnel,

            loge_initiation,
            loge_origine,
            date_affiliation,
            date_initiation,
            date_augmentation,
            date_elevation,

            fonctions_actuelles,
            anciennes_fonctions,

            date_inscription,

            contact_urgence_nom,
            contact_urgence_telephone,
            contact_urgence_relation

        FROM members
        WHERE id = %s
        """,
        (member_id,)
    ).fetchone()

    if not member:
        flash("Membre introuvable.", "error")
        return redirect(url_for("manage_members"))

    # -----------------------------------------------------
    # TRAITEMENT DU FORMULAIRE
    # -----------------------------------------------------

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()

        role = request.form.get("role", "Membre").strip()
        grade = request.form.get("grade", "Apprenti").strip()
        status = request.form.get("status", member["status"]).strip()

        # -------------------------------------------------
        # VALIDATION DES CHAMPS OBLIGATOIRES
        # -------------------------------------------------

        if not name or not email:
            flash(
                "Le nom et l'adresse e-mail sont obligatoires.",
                "error"
            )
            return redirect(
                url_for("modifier_membre", member_id=member_id)
            )

        if role not in ALLOWED_ROLES:
            role = "Membre"

        if grade not in ALLOWED_GRADES:
            grade = "Apprenti"

        if status not in ("Actif", "Inactif"):
            status = member["status"]

        # -------------------------------------------------
        # RÉCUPÉRATION DES INFORMATIONS
        # -------------------------------------------------

        fields = [
            "date_naissance",
            "lieu_naissance",
            "sexe",
            "nationalite",
            "etat_civil",

            "adresse",
            "commune",
            "departement",
            "telephone",
            "telephone_secondaire",

            "profession",
            "employeur",
            "fonction_professionnelle",
            "adresse_professionnelle",
            "telephone_professionnel",

            "loge_initiation",
            "loge_origine",
            "date_affiliation",
            "date_initiation",
            "date_augmentation",
            "date_elevation",

            "fonctions_actuelles",
            "anciennes_fonctions",

            "contact_urgence_nom",
            "contact_urgence_telephone",
            "contact_urgence_relation",
        ]

        values = {
            field: request.form.get(field, "").strip() or None
            for field in fields
        }

        # -------------------------------------------------
        # DATE D'INSCRIPTION
        # On conserve l'ancienne date si le champ est vide.
        # -------------------------------------------------

        date_inscription = (
            request.form.get("date_inscription", "").strip()
            or member["date_inscription"]
        )

        # -------------------------------------------------
        # PHOTO DU MEMBRE
        # -------------------------------------------------

        photo = request.files.get("photo")

        try:

            photo_bytes = None

            if photo and photo.filename:
                photo_bytes = preparer_photo_membre(photo)

            # -------------------------------------------------
            # MISE À JOUR AVEC NOUVELLE PHOTO
            # -------------------------------------------------

            if photo_bytes is not None:

                database.execute(
                    """
                    UPDATE members
                    SET
                        name = %s,
                        email = %s,
                        role = %s,
                        grade = %s,
                        status = %s,

                        date_naissance = %s,
                        lieu_naissance = %s,
                        sexe = %s,
                        nationalite = %s,
                        etat_civil = %s,

                        adresse = %s,
                        commune = %s,
                        departement = %s,
                        telephone = %s,
                        telephone_secondaire = %s,

                        profession = %s,
                        employeur = %s,
                        fonction_professionnelle = %s,
                        adresse_professionnelle = %s,
                        telephone_professionnel = %s,

                        loge_initiation = %s,
                        loge_origine = %s,
                        date_affiliation = %s,
                        date_initiation = %s,
                        date_augmentation = %s,
                        date_elevation = %s,

                        fonctions_actuelles = %s,
                        anciennes_fonctions = %s,

                        date_inscription = %s,

                        contact_urgence_nom = %s,
                        contact_urgence_telephone = %s,
                        contact_urgence_relation = %s,

                        photo_data = %s,
                        photo_filename = %s

                    WHERE id = %s
                    """,
                    (
                        name,
                        email,
                        role,
                        grade,
                        status,

                        values["date_naissance"],
                        values["lieu_naissance"],
                        values["sexe"],
                        values["nationalite"],
                        values["etat_civil"],

                        values["adresse"],
                        values["commune"],
                        values["departement"],
                        values["telephone"],
                        values["telephone_secondaire"],

                        values["profession"],
                        values["employeur"],
                        values["fonction_professionnelle"],
                        values["adresse_professionnelle"],
                        values["telephone_professionnel"],

                        values["loge_initiation"],
                        values["loge_origine"],
                        values["date_affiliation"],
                        values["date_initiation"],
                        values["date_augmentation"],
                        values["date_elevation"],

                        values["fonctions_actuelles"],
                        values["anciennes_fonctions"],

                        date_inscription,

                        values["contact_urgence_nom"],
                        values["contact_urgence_telephone"],
                        values["contact_urgence_relation"],

                        photo_bytes,
                        f"member-{member_id}.jpg",

                        member_id
                    )
                )

            # -------------------------------------------------
            # MISE À JOUR SANS CHANGER LA PHOTO
            # -------------------------------------------------

            else:

                database.execute(
                    """
                    UPDATE members
                    SET
                        name = %s,
                        email = %s,
                        role = %s,
                        grade = %s,
                        status = %s,

                        date_naissance = %s,
                        lieu_naissance = %s,
                        sexe = %s,
                        nationalite = %s,
                        etat_civil = %s,

                        adresse = %s,
                        commune = %s,
                        departement = %s,
                        telephone = %s,
                        telephone_secondaire = %s,

                        profession = %s,
                        employeur = %s,
                        fonction_professionnelle = %s,
                        adresse_professionnelle = %s,
                        telephone_professionnel = %s,

                        loge_initiation = %s,
                        loge_origine = %s,
                        date_affiliation = %s,
                        date_initiation = %s,
                        date_augmentation = %s,
                        date_elevation = %s,

                        fonctions_actuelles = %s,
                        anciennes_fonctions = %s,

                        date_inscription = %s,

                        contact_urgence_nom = %s,
                        contact_urgence_telephone = %s,
                        contact_urgence_relation = %s

                    WHERE id = %s
                    """,
                    (
                        name,
                        email,
                        role,
                        grade,
                        status,

                        values["date_naissance"],
                        values["lieu_naissance"],
                        values["sexe"],
                        values["nationalite"],
                        values["etat_civil"],

                        values["adresse"],
                        values["commune"],
                        values["departement"],
                        values["telephone"],
                        values["telephone_secondaire"],

                        values["profession"],
                        values["employeur"],
                        values["fonction_professionnelle"],
                        values["adresse_professionnelle"],
                        values["telephone_professionnel"],

                        values["loge_initiation"],
                        values["loge_origine"],
                        values["date_affiliation"],
                        values["date_initiation"],
                        values["date_augmentation"],
                        values["date_elevation"],

                        values["fonctions_actuelles"],
                        values["anciennes_fonctions"],

                        date_inscription,

                        values["contact_urgence_nom"],
                        values["contact_urgence_telephone"],
                        values["contact_urgence_relation"],

                        member_id
                    )
                )

            # -------------------------------------------------
            # VALIDATION
            # -------------------------------------------------

            database.commit()

            flash(
                f"Le dossier de {name} a été mis à jour avec succès.",
                "success"
            )

            return redirect(
                url_for("member_detail", member_id=member_id)
            )

        except UniqueViolation:

            database.rollback()

            flash(
                "Cette adresse e-mail est déjà utilisée par un autre membre.",
                "error"
            )

        except Exception as error:

            database.rollback()

            print("ERREUR MODIFICATION MEMBRE :", error)

            flash(
                "Une erreur est survenue pendant la modification du dossier.",
                "error"
            )

    # -----------------------------------------------------
    # PHOTO ACTUELLE
    # -----------------------------------------------------

    if member["photo_filename"]:
        member["photo_url"] = url_photo_membre(member["id"])
    else:
        member["photo_url"] = None

    member["matricule"] = f"RLMV-{member['id']:05d}"

    return render_template(
        "modifier_membre.html",
        member=member,

        ALLOWED_GRADES=ALLOWED_GRADES,
        ALLOWED_ROLES=ALLOWED_ROLES
    )

# =========================================================
# RÉINITIALISATION ADMINISTRATIVE DU MOT DE PASSE
# =========================================================

@app.route(
    "/membres/<int:member_id>/reinitialiser-mot-de-passe",
    methods=["POST"]
)
@login_required
@admin_required
def admin_reset_member_password(member_id):

    database = db()

    # -----------------------------------------------------
    # VÉRIFIER L'EXISTENCE DU MEMBRE
    # -----------------------------------------------------

    member = database.execute(
        """
        SELECT id, name, email
        FROM members
        WHERE id = %s
        """,
        (member_id,)
    ).fetchone()

    if not member:
        flash("Membre introuvable.", "error")
        return redirect(url_for("manage_members"))

    # -----------------------------------------------------
    # GÉNÉRER UN MOT DE PASSE PROVISOIRE
    # -----------------------------------------------------

    temporary_password = secrets.token_urlsafe(12)

    try:
        password_hash = generate_password_hash(temporary_password)

        database.execute(
            """
            UPDATE members
            SET
                password_hash = %s,
                must_change_password = TRUE
            WHERE id = %s
            """,
            (password_hash, member_id)
        )

        database.commit()

        # -------------------------------------------------
        # AFFICHER LE MOT DE PASSE SANS LE STOCKER EN SESSION
        # -------------------------------------------------

        return render_template(
            "admin_temporary_password.html",
            member=member,
            temporary_password=temporary_password
        )

    except Exception as error:
        database.rollback()

        print("ERREUR RÉINITIALISATION MOT DE PASSE :", error)

        flash(
            "Impossible de réinitialiser le mot de passe.",
            "error"
        )

        return redirect(
            url_for("member_detail", member_id=member_id)
        )

# =========================================================
# RÉVOQUER UN BADGE
# =========================================================

@app.route(
    "/badge/<int:badge_id>/revoquer",
    methods=["POST"]
)
@login_required
@admin_required
def revoquer_badge(badge_id):

    database = db()

    badge = database.execute(
        """
        SELECT
            id,
            member_id,
            status
        FROM badges
        WHERE id = %s
        """,
        (badge_id,),
    ).fetchone()

    if not badge:

        flash(
            "Badge introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_members")
        )

    if badge["status"] == "RÉVOQUÉ":

        flash(
            "Ce badge est déjà révoqué.",
            "error",
        )

        return redirect(
            url_for(
                "voir_badge",
                badge_id=badge_id,
            )
        )

    database.execute(
        """
        UPDATE badges
        SET
            status = 'RÉVOQUÉ',
            revoked_at = CURRENT_TIMESTAMP
        WHERE id = %s
        """,
        (badge_id,),
    )

    database.commit()

    flash(
        "Le badge a été révoqué.",
        "success",
    )

    return redirect(
        url_for(
            "voir_badge",
            badge_id=badge_id,
        )
    )


# =========================================================
# VÉRIFICATION PUBLIQUE DU BADGE
# =========================================================

@app.route(
    "/verifier-badge/<token>",
    methods=["GET"]
)
def verifier_badge(token):

    database = db()

    badge = database.execute(
        """
        SELECT
            b.id,
            b.token,
            b.status,
            b.created_at,
            b.revoked_at,

            m.id AS member_id,
            m.name,
            m.grade,
            m.status AS member_status

        FROM badges b

        INNER JOIN members m
            ON m.id = b.member_id

        WHERE b.token = %s
        """,
        (token,),
    ).fetchone()

    if not badge:

        return render_template(
            "verifier_badge.html",
            badge=None,
        ), 404

    return render_template(
        "verifier_badge.html",
        badge=badge,
    )


# =========================================================
# ACTIVATION / DÉSACTIVATION
# =========================================================

@app.post(
    "/membres/<int:member_id>/statut"
)
@login_required
@admin_required
def toggle_member_status(member_id):

    database = db()

    member = database.execute(
        """
        SELECT id, status
        FROM members
        WHERE id = %s
        """,
        (member_id,),
    ).fetchone()

    if member is None:

        flash(
            "Membre introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_members")
        )

    if member_id == session["member_id"]:

        flash(
            "Vous ne pouvez pas désactiver votre propre compte.",
            "error",
        )

        return redirect(
            url_for("manage_members")
        )

    new_status = (
        "Inactif"
        if member["status"] == "Actif"
        else "Actif"
    )

    database.execute(
        """
        UPDATE members
        SET status = %s
        WHERE id = %s
        """,
        (
            new_status,
            member_id,
        ),
    )

    database.commit()

    flash(
        "Statut du membre mis à jour.",
        "success",
    )

    return redirect(
        url_for("manage_members")
    )


# =========================================================
# MODIFICATION DU GRADE
# =========================================================

@app.post(
    "/membres/<int:member_id>/grade"
)
@login_required
@admin_required
def update_member_grade(member_id):

    grade = request.form.get(
        "grade",
        "Apprenti",
    ).strip()

    if grade not in ALLOWED_GRADES:

        flash(
            "Grade invalide.",
            "error",
        )

        return redirect(
            url_for("manage_members")
        )

    database = db()

    member = database.execute(
        """
        SELECT id
        FROM members
        WHERE id = %s
        """,
        (member_id,),
    ).fetchone()

    if member is None:

        flash(
            "Membre introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_members")
        )

    database.execute(
        """
        UPDATE members
        SET grade = %s
        WHERE id = %s
        """,
        (
            grade,
            member_id,
        ),
    )

    database.commit()

    flash(
        "Grade du membre mis à jour.",
        "success",
    )

    return redirect(
        url_for("manage_members")
    )


# =========================================================
# MODIFICATION DE LA FONCTION
# =========================================================

@app.post(
    "/membres/<int:member_id>/fonction"
)
@login_required
@admin_required
def update_member_role(member_id):

    role = request.form.get(
        "role",
        "Membre",
    ).strip()

    if role not in ALLOWED_ROLES:

        flash(
            "Fonction invalide.",
            "error",
        )

        return redirect(
            url_for("manage_members")
        )

    database = db()

    member = database.execute(
        """
        SELECT id
        FROM members
        WHERE id = %s
        """,
        (member_id,),
    ).fetchone()

    if member is None:

        flash(
            "Membre introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_members")
        )

    database.execute(
        """
        UPDATE members
        SET role = %s
        WHERE id = %s
        """,
        (
            role,
            member_id,
        ),
    )

    database.commit()

    flash(
        "Fonction du membre modifiée avec succès.",
        "success",
    )

    return redirect(
        url_for("manage_members")
    )


# =========================================================
# RÉUNIONS
# =========================================================

@app.route(
    "/reunions",
    methods=["GET", "POST"]
)
@login_required
def manage_meetings():

    if request.method == "POST":

        if not is_admin():

            flash(
                "Seuls les administrateurs peuvent créer une réunion.",
                "error",
            )

            return redirect(
                url_for("manage_meetings")
            )

        title = request.form.get(
            "title",
            "",
        ).strip()

        meeting_date = request.form.get(
            "meeting_date",
            "",
        ).strip()

        location = request.form.get(
            "location",
            "",
        ).strip()

        notes = request.form.get(
            "notes",
            "",
        ).strip()

        if (
            not title
            or not meeting_date
            or not location
        ):

            flash(
                "Veuillez remplir tous les champs obligatoires.",
                "error",
            )

        else:

            database = db()

            try:

                database.execute(
                    """
                    INSERT INTO meetings
                    (
                        title,
                        meeting_date,
                        location,
                        notes
                    )
                    VALUES (%s, %s, %s, %s)
                    """,
                    (
                        title,
                        meeting_date,
                        location,
                        notes,
                    ),
                )

                database.execute(
                    """
                    INSERT INTO notifications
                    (
                        member_id,
                        title,
                        message,
                        notification_type
                    )
                    SELECT
                        id,
                        %s,
                        %s,
                        %s
                    FROM members
                    WHERE status = 'Actif'
                    """,
                    (
                        "Nouvelle réunion",
                        (
                            f"Une nouvelle réunion a été programmée : "
                            f"{title} le {meeting_date} "
                            f"à {location}."
                        ),
                        "meeting",
                    ),
                )

                database.commit()

                flash(
                    "Réunion enregistrée et notifications envoyées.",
                    "success",
                )

            except Exception:

                database.rollback()

                app.logger.exception(
                    "Erreur lors de la création de la réunion."
                )

                flash(
                    "Impossible d'enregistrer la réunion.",
                    "error",
                )

    meetings = db().execute(
        """
        SELECT *
        FROM meetings
        ORDER BY meeting_date DESC
        """
    ).fetchall()

    return render_template(
        "meetings.html",
        meetings=meetings,
    )


# =========================================================
# MODIFIER UNE RÉUNION
# =========================================================

@app.route(
    "/reunion/<int:meeting_id>/modifier",
    methods=["GET", "POST"]
)
@login_required
@admin_required
def edit_meeting(meeting_id):

    database = db()

    meeting = database.execute(
        """
        SELECT *
        FROM meetings
        WHERE id = %s
        """,
        (meeting_id,),
    ).fetchone()

    if meeting is None:

        flash(
            "Réunion introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_meetings")
        )

    if request.method == "POST":

        title = request.form.get(
            "title",
            "",
        ).strip()

        meeting_date = request.form.get(
            "meeting_date",
            "",
        ).strip()

        location = request.form.get(
            "location",
            "",
        ).strip()

        notes = request.form.get(
            "notes",
            "",
        ).strip()

        if (
            not title
            or not meeting_date
            or not location
        ):

            flash(
                "Veuillez remplir tous les champs obligatoires.",
                "error",
            )

            return render_template(
                "edit_meeting.html",
                meeting=meeting,
            )

        database.execute(
            """
            UPDATE meetings
            SET
                title = %s,
                meeting_date = %s,
                location = %s,
                notes = %s
            WHERE id = %s
            """,
            (
                title,
                meeting_date,
                location,
                notes,
                meeting_id,
            ),
        )

        database.commit()

        flash(
            "Réunion modifiée avec succès.",
            "success",
        )

        return redirect(
            url_for("manage_meetings")
        )

    return render_template(
        "edit_meeting.html",
        meeting=meeting,
    )


# =========================================================
# SUPPRIMER UNE RÉUNION
# =========================================================

@app.post(
    "/reunion/<int:meeting_id>/supprimer"
)
@login_required
@admin_required
def delete_meeting(meeting_id):

    database = db()

    meeting = database.execute(
        """
        SELECT id
        FROM meetings
        WHERE id = %s
        """,
        (meeting_id,),
    ).fetchone()

    if meeting is None:

        flash(
            "Réunion introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_meetings")
        )

    database.execute(
        """
        DELETE FROM meetings
        WHERE id = %s
        """,
        (meeting_id,),
    )

    database.commit()

    flash(
        "Réunion supprimée avec succès.",
        "success",
    )

    return redirect(
        url_for("manage_meetings")
    )

# =========================================================
# DOCUMENTS
# =========================================================

@app.route(
    "/documents",
    methods=["GET", "POST"]
)
@login_required
def manage_documents():

    # -----------------------------------------------------
    # AJOUTER UN DOCUMENT
    # -----------------------------------------------------

    if request.method == "POST":

        if not is_admin():
            flash(
                "Seuls les administrateurs peuvent ajouter des documents.",
                "error",
            )
            return redirect(
                url_for("manage_documents")
            )

        title = request.form.get(
            "title",
            "",
        ).strip()

        category = request.form.get(
            "category",
            "",
        ).strip()

        reference = request.form.get(
            "reference",
            "",
        ).strip()

        if not title or not category or not reference:

            flash(
                "Tous les champs sont obligatoires.",
                "error",
            )

        else:

            database = db()

            database.execute(
                """
                INSERT INTO documents
                (
                    title,
                    category,
                    reference
                )
                VALUES (%s, %s, %s)
                """,
                (
                    title,
                    category,
                    reference,
                ),
            )

            database.commit()

            flash(
                "Document ajouté avec succès.",
                "success",
            )

        return redirect(
            url_for("manage_documents")
        )

    # -----------------------------------------------------
    # LISTE DES DOCUMENTS
    # -----------------------------------------------------

    documents = db().execute(
        """
        SELECT
            id,
            title,
            category,
            reference
        FROM documents
        ORDER BY title
        """
    ).fetchall()

    return render_template(
        "documents.html",
        documents=documents,
    )


# =========================================================
# MODIFIER UN DOCUMENT
# =========================================================

@app.route(
    "/documents/<int:document_id>/modifier",
    methods=["GET", "POST"]
)
@admin_required
def edit_document(document_id):

    database = db()

    # -----------------------------------------------------
    # RÉCUPÉRER LE DOCUMENT
    # -----------------------------------------------------

    document = database.execute(
        """
        SELECT
            id,
            title,
            category,
            reference
        FROM documents
        WHERE id = %s
        """,
        (document_id,),
    ).fetchone()

    if not document:

        flash(
            "Document introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_documents")
        )

    # -----------------------------------------------------
    # MODIFICATION
    # -----------------------------------------------------

    if request.method == "POST":

        title = request.form.get(
            "title",
            "",
        ).strip()

        category = request.form.get(
            "category",
            "",
        ).strip()

        reference = request.form.get(
            "reference",
            "",
        ).strip()

        if not title or not category or not reference:

            flash(
                "Tous les champs sont obligatoires.",
                "error",
            )

            return render_template(
                "document_modifier.html",
                document=document,
            )

        database.execute(
            """
            UPDATE documents
            SET
                title = %s,
                category = %s,
                reference = %s
            WHERE id = %s
            """,
            (
                title,
                category,
                reference,
                document_id,
            ),
        )

        database.commit()

        flash(
            "Document modifié avec succès.",
            "success",
        )

        return redirect(
            url_for("manage_documents")
        )

    return render_template(
        "document_modifier.html",
        document=document,
    )


# =========================================================
# SUPPRIMER UN DOCUMENT
# =========================================================

@app.post(
    "/documents/<int:document_id>/supprimer"
)
@admin_required
def delete_document(document_id):

    database = db()

    document = database.execute(
        """
        SELECT
            id,
            title
        FROM documents
        WHERE id = %s
        """,
        (document_id,),
    ).fetchone()

    if not document:

        flash(
            "Document introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_documents")
        )

    database.execute(
        """
        DELETE FROM documents
        WHERE id = %s
        """,
        (document_id,),
    )

    database.commit()

    flash(
        f"Le document « {document['title']} » a été supprimé.",
        "success",
    )

    return redirect(
        url_for("manage_documents")
    )

# =========================================================
# GESTION DES ACTUALITÉS
# =========================================================

@app.route(
    "/admin/actualites",
    methods=["GET", "POST"]
)
@login_required
@admin_required
def manage_news():

    database = db()

    if request.method == "POST":

        title = request.form.get(
            "title",
            "",
        ).strip()

        category = request.form.get(
            "category",
            "",
        ).strip()

        excerpt = request.form.get(
            "excerpt",
            "",
        ).strip()

        content = request.form.get(
            "content",
            "",
        ).strip()

        status = request.form.get(
            "status",
            "Brouillon",
        ).strip()

        if status not in (
            "Brouillon",
            "Publié",
        ):
            status = "Brouillon"

        if (
            not title
            or not category
            or not content
        ):

            flash(
                "Le titre, la catégorie et le contenu sont obligatoires.",
                "error",
            )

            return redirect(
                url_for("manage_news")
            )

        image = request.files.get(
            "image"
        )

        image_name = None
        image_path = None

        # -------------------------------------------------
        # IMAGE
        # -------------------------------------------------

        if image and image.filename:

            original_name = secure_filename(
                image.filename
            )

            if (
                not original_name
                or "." not in original_name
            ):

                flash(
                    "Nom de fichier image invalide.",
                    "error",
                )

                return redirect(
                    url_for("manage_news")
                )

            extension = (
                original_name
                .rsplit(".", 1)[-1]
                .lower()
            )

            if extension not in ALLOWED_NEWS_IMAGE_EXTENSIONS:

                flash(
                    "Format d'image non autorisé.",
                    "error",
                )

                return redirect(
                    url_for("manage_news")
                )

            image_name = (
                f"{uuid.uuid4().hex}.{extension}"
            )

            image_folder = app.config[
                "NEWS_IMAGE_FOLDER"
            ]

            image_folder.mkdir(
                parents=True,
                exist_ok=True,
            )

            image_path = (
                image_folder
                / image_name
            )

            image.save(image_path)

        published_at = (
            datetime.now()
            if status == "Publié"
            else None
        )

        try:

            database.execute(
                """
                INSERT INTO news
                (
                    title,
                    category,
                    excerpt,
                    content,
                    image_name,
                    status,
                    published_at
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    title,
                    category,
                    excerpt,
                    content,
                    image_name,
                    status,
                    published_at,
                ),
            )

            database.commit()

        except Exception:

            database.rollback()

            if (
                image_path
                and image_path.exists()
            ):
                image_path.unlink()

            app.logger.exception(
                "Erreur lors de la création de l'actualité."
            )

            flash(
                "Impossible d'enregistrer l'actualité.",
                "error",
            )

            return redirect(
                url_for("manage_news")
            )

        flash(
            "Actualité enregistrée avec succès.",
            "success",
        )

        return redirect(
            url_for("manage_news")
        )

    news = database.execute(
        """
        SELECT *
        FROM news
        ORDER BY created_at DESC
        """
    ).fetchall()

    return render_template(
        "news_admin.html",
        news=news,
    )


# =========================================================
# MODIFIER UNE ACTUALITÉ
# =========================================================

@app.route(
    "/admin/actualites/modifier/<int:news_id>",
    methods=["GET", "POST"]
)
@login_required
@admin_required
def edit_news(news_id):

    database = db()

    item = database.execute(
        """
        SELECT *
        FROM news
        WHERE id = %s
        """,
        (news_id,),
    ).fetchone()

    if item is None:

        flash(
            "Actualité introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_news")
        )

    if request.method == "POST":

        title = request.form.get(
            "title",
            "",
        ).strip()

        category = request.form.get(
            "category",
            "",
        ).strip()

        excerpt = request.form.get(
            "excerpt",
            "",
        ).strip()

        content = request.form.get(
            "content",
            "",
        ).strip()

        status = request.form.get(
            "status",
            "Brouillon",
        ).strip()

        if status not in (
            "Brouillon",
            "Publié",
        ):
            status = "Brouillon"

        if (
            not title
            or not category
            or not content
        ):

            flash(
                "Le titre, la catégorie et le contenu sont obligatoires.",
                "error",
            )

            return redirect(
                url_for(
                    "edit_news",
                    news_id=news_id,
                )
            )

        published_at = (
            item["published_at"]
            or datetime.now()
        ) if status == "Publié" else None

        image = request.files.get(
            "image"
        )

        new_image_name = item[
            "image_name"
        ]

        new_image_path = None

        # -------------------------------------------------
        # NOUVELLE IMAGE
        # -------------------------------------------------

        if image and image.filename:

            original_name = secure_filename(
                image.filename
            )

            if (
                not original_name
                or "." not in original_name
            ):

                flash(
                    "Nom de fichier image invalide.",
                    "error",
                )

                return redirect(
                    url_for(
                        "edit_news",
                        news_id=news_id,
                    )
                )

            extension = (
                original_name
                .rsplit(".", 1)[-1]
                .lower()
            )

            if extension not in ALLOWED_NEWS_IMAGE_EXTENSIONS:

                flash(
                    "Format d'image non autorisé.",
                    "error",
                )

                return redirect(
                    url_for(
                        "edit_news",
                        news_id=news_id,
                    )
                )

            new_image_name = (
                f"{uuid.uuid4().hex}.{extension}"
            )

            image_folder = app.config[
                "NEWS_IMAGE_FOLDER"
            ]

            image_folder.mkdir(
                parents=True,
                exist_ok=True,
            )

            new_image_path = (
                image_folder
                / new_image_name
            )

            image.save(new_image_path)

        try:

            database.execute(
                """
                UPDATE news
                SET
                    title = %s,
                    category = %s,
                    excerpt = %s,
                    content = %s,
                    image_name = %s,
                    status = %s,
                    published_at = %s,
                    updated_at = CURRENT_TIMESTAMP
                WHERE id = %s
                """,
                (
                    title,
                    category,
                    excerpt,
                    content,
                    new_image_name,
                    status,
                    published_at,
                    news_id,
                ),
            )

            database.commit()

        except Exception:

            database.rollback()

            if (
                new_image_path
                and new_image_path.exists()
            ):
                new_image_path.unlink()

            app.logger.exception(
                "Erreur lors de la modification de l'actualité."
            )

            flash(
                "Impossible de modifier l'actualité.",
                "error",
            )

            return redirect(
                url_for(
                    "edit_news",
                    news_id=news_id,
                )
            )

        # -------------------------------------------------
        # SUPPRESSION DE L'ANCIENNE IMAGE
        # -------------------------------------------------

        if (
            new_image_path
            and item["image_name"]
            and item["image_name"]
            != new_image_name
        ):

            old_path = (
                app.config[
                    "NEWS_IMAGE_FOLDER"
                ]
                / item["image_name"]
            )

            if old_path.exists():
                old_path.unlink()

        flash(
            "Actualité modifiée avec succès.",
            "success",
        )

        return redirect(
            url_for("manage_news")
        )

    return render_template(
        "news_edit.html",
        item=item,
    )


# =========================================================
# SUPPRIMER UNE ACTUALITÉ
# =========================================================

@app.post(
    "/admin/actualites/supprimer/<int:news_id>"
)
@login_required
@admin_required
def delete_news(news_id):

    database = db()

    item = database.execute(
        """
        SELECT image_name
        FROM news
        WHERE id = %s
        """,
        (news_id,),
    ).fetchone()

    if item is None:

        flash(
            "Actualité introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_news")
        )

    database.execute(
        """
        DELETE FROM news
        WHERE id = %s
        """,
        (news_id,),
    )

    database.commit()

    if item["image_name"]:

        image_path = (
            app.config[
                "NEWS_IMAGE_FOLDER"
            ]
            / item["image_name"]
        )

        if image_path.exists():
            image_path.unlink()

    flash(
        "Actualité supprimée avec succès.",
        "success",
    )

    return redirect(
        url_for("manage_news")
    )


# =========================================================
# ACTUALITÉS PUBLIQUES
# =========================================================

@app.get("/actualites")
def public_news():

    news = db().execute(
        """
        SELECT *
        FROM news
        WHERE status = 'Publié'
        ORDER BY published_at DESC, created_at DESC
        """
    ).fetchall()

    return render_template(
        "news.html",
        news=news,
    )

# =========================================================
# ACTIVITÉS — ADMINISTRATION
# =========================================================

@app.route(
    "/admin/activites",
    methods=["GET", "POST"]
)
@login_required
@admin_required
def manage_activities():

    database = db()

    if request.method == "POST":

        title = request.form.get(
            "title",
            "",
        ).strip()

        category = request.form.get(
            "category",
            "",
        ).strip()

        excerpt = request.form.get(
            "excerpt",
            "",
        ).strip()

        content = request.form.get(
            "content",
            "",
        ).strip()

        status = request.form.get(
            "status",
            "Brouillon",
        ).strip()

        activity_date = request.form.get(
            "activity_date",
            "",
        ).strip() or None

        location = request.form.get(
            "location",
            "",
        ).strip()

        if status not in (
            "Brouillon",
            "Publié",
        ):
            status = "Brouillon"

        if (
            not title
            or not category
            or not content
        ):

            flash(
                "Le titre, la catégorie et le contenu sont obligatoires.",
                "error",
            )

            return redirect(
                url_for("manage_activities")
            )

        image = request.files.get("image")

        image_name = None
        image_path = None

        # -------------------------------------------------
        # IMAGE
        # -------------------------------------------------

        if image and image.filename:

            original_name = secure_filename(
                image.filename
            )

            if (
                not original_name
                or "." not in original_name
            ):

                flash(
                    "Nom de fichier image invalide.",
                    "error",
                )

                return redirect(
                    url_for("manage_activities")
                )

            extension = (
                original_name
                .rsplit(".", 1)[-1]
                .lower()
            )

            if extension not in ALLOWED_ACTIVITY_IMAGE_EXTENSIONS:

                flash(
                    "Format d'image non autorisé.",
                    "error",
                )

                return redirect(
                    url_for("manage_activities")
                )

            image_name = (
                f"{uuid.uuid4().hex}.{extension}"
            )

            image_folder = app.config[
                "ACTIVITIES_IMAGE_FOLDER"
            ]

            image_folder.mkdir(
                parents=True,
                exist_ok=True,
            )

            image_path = (
                image_folder
                / image_name
            )

            image.save(image_path)

        try:

            database.execute(
                """
                INSERT INTO activities
                (
                    title,
                    category,
                    excerpt,
                    content,
                    image_name,
                    status,
                    activity_date,
                    location
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    title,
                    category,
                    excerpt,
                    content,
                    image_name,
                    status,
                    activity_date,
                    location,
                ),
            )

            database.commit()

        except Exception:

            database.rollback()

            if (
                image_path
                and image_path.exists()
            ):
                image_path.unlink()

            app.logger.exception(
                "Erreur lors de la création de l'activité."
            )

            flash(
                "Impossible d'enregistrer l'activité.",
                "error",
            )

            return redirect(
                url_for("manage_activities")
            )

        flash(
            "Activité enregistrée avec succès.",
            "success",
        )

        return redirect(
            url_for("manage_activities")
        )

    activities = database.execute(
        """
        SELECT *
        FROM activities
        ORDER BY
            activity_date DESC NULLS LAST,
            created_at DESC
        """
    ).fetchall()

    return render_template(
        "activities_admin.html",
        activities=activities,
    )


# =========================================================
# MODIFIER UNE ACTIVITÉ
# =========================================================

@app.route(
    "/admin/activites/modifier/<int:activity_id>",
    methods=["GET", "POST"]
)
@login_required
@admin_required
def edit_activity(activity_id):

    database = db()

    activity = database.execute(
        """
        SELECT *
        FROM activities
        WHERE id = %s
        """,
        (activity_id,),
    ).fetchone()

    if activity is None:

        flash(
            "Activité introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_activities")
        )

    # =========================================================
    # MODIFICATION
    # =========================================================

    if request.method == "POST":

        title = request.form.get(
            "title",
            "",
        ).strip()

        category = request.form.get(
            "category",
            "",
        ).strip()

        excerpt = request.form.get(
            "excerpt",
            "",
        ).strip()

        content = request.form.get(
            "content",
            "",
        ).strip()

        status = request.form.get(
            "status",
            "Brouillon",
        ).strip()

        activity_date = request.form.get(
            "activity_date",
            "",
        ).strip() or None

        location = request.form.get(
            "location",
            "",
        ).strip()

        # -----------------------------------------------------
        # VALIDATION DU STATUT
        # -----------------------------------------------------

        if status not in (
            "Brouillon",
            "Publié",
        ):
            status = "Brouillon"

        # -----------------------------------------------------
        # VALIDATION DES CHAMPS OBLIGATOIRES
        # -----------------------------------------------------

        if (
            not title
            or not category
            or not content
        ):
            
            flash(
                "Le titre, la catégorie et le contenu sont obligatoires.",
                "error",
            )

            return redirect(
                url_for(
                    "edit_activity",
                    activity_id=activity_id,
                )
            )

        # -----------------------------------------------------
        # IMAGE
        # -----------------------------------------------------

        image = request.files.get("image")

        old_image_name = activity["image_name"]

        new_image_name = old_image_name
        new_image_path = None

        # -----------------------------------------------------
        # NOUVELLE IMAGE
        # -----------------------------------------------------

        if image and image.filename:

            original_name = secure_filename(
                image.filename
            )

            if (
                not original_name
                or "." not in original_name
            ):
                
                flash(
                    "Nom de fichier image invalide.",
                    "error",
                )

                return redirect(
                    url_for(
                        "edit_activity",
                        activity_id=activity_id,
                    )
                )

            extension = (
                original_name
                .rsplit(".", 1)[-1]
                .lower()
            )

            if (
                extension
                not in ALLOWED_ACTIVITY_IMAGE_EXTENSIONS
            ):
                flash(
                    "Format d'image non autorisé.",
                    "error",
                )

                return redirect(
                    url_for(
                        "edit_activity",
                        activity_id=activity_id,
                    )
                )

            # Nom unique
            new_image_name = (
                f"{uuid.uuid4().hex}.{extension}"
            )

            # Dossier des images
            image_folder = app.config[
                "ACTIVITIES_IMAGE_FOLDER"
            ]

            image_folder.mkdir(
                parents=True,
                exist_ok=True,
            )

            new_image_path = (
                image_folder
                / new_image_name
            )

            # Sauvegarde de la nouvelle image
            image.save(new_image_path)

        # =====================================================
        # MISE À JOUR DE LA BASE DE DONNÉES
        # =====================================================

        try:

            database.execute(
                """
                UPDATE activities
                SET
                    title = %s,
                    category = %s,
                    excerpt = %s,
                    content = %s,
                    image_name = %s,
                    status = %s,
                    activity_date = %s,
                    location = %s,
                    updated_at = CURRENT_TIMESTAMP
                WHERE id = %s
                """,
                (
                    title,
                    category,
                    excerpt,
                    content,
                    new_image_name,
                    status,
                    activity_date,
                    location,
                    activity_id,
                ),
            )

            database.commit()

        except Exception:

            database.rollback()

            # Supprimer la nouvelle image si la BDD échoue
            if (
                new_image_path
                and new_image_path.exists()
            ):
                new_image_path.unlink()

            app.logger.exception(
                "Erreur lors de la modification de l'activité."
            )

            flash(
                "Impossible de modifier l'activité.",
                "error",
            )

            return redirect(
                url_for(
                    "edit_activity",
                    activity_id=activity_id,
                )
            )

        # =====================================================
        # SUPPRESSION DE L'ANCIENNE IMAGE
        # =====================================================

        if (
            new_image_path
            and old_image_name
            and old_image_name != new_image_name
        ):

            old_image_path = (
                app.config["ACTIVITIES_IMAGE_FOLDER"]
                / old_image_name
            )

            try:

                if old_image_path.exists():
                    old_image_path.unlink()

            except Exception:

                app.logger.warning(
                    "Impossible de supprimer l'ancienne image : %s",
                    old_image_path,
                    exc_info=True,
                )

        # =====================================================
        # SUCCÈS
        # =====================================================

        flash(
            "Activité modifiée avec succès.",
            "success",
        )

        return redirect(
            url_for("manage_activities")
        )

    # =========================================================
    # AFFICHAGE DU FORMULAIRE
    # =========================================================

    return render_template(
        "activity_edit.html",
        activity=activity,
    )


# =========================================================
# SUPPRIMER UNE ACTIVITÉ
# =========================================================

@app.post(
    "/admin/activites/supprimer/<int:activity_id>"
)
@login_required
@admin_required
def delete_activity(activity_id):

    database = db()

    activity = database.execute(
        """
        SELECT image_name
        FROM activities
        WHERE id = %s
        """,
        (activity_id,),
    ).fetchone()

    if activity is None:

        flash(
            "Activité introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_activities")
        )

    database.execute(
        """
        DELETE FROM activities
        WHERE id = %s
        """,
        (activity_id,),
    )

    database.commit()

    if activity["image_name"]:

        image_path = (
            app.config[
                "ACTIVITIES_IMAGE_FOLDER"
            ]
            / activity["image_name"]
        )

        if image_path.exists():
            image_path.unlink()

    flash(
        "Activité supprimée avec succès.",
        "success",
    )

    return redirect(
        url_for("manage_activities")
    )


# =========================================================
# ACTIVITÉS PUBLIQUES
# =========================================================

@app.get("/activites")
def public_activities():

    activities = db().execute(
        """
        SELECT *
        FROM activities
        WHERE status = 'Publié'
        ORDER BY
            activity_date DESC NULLS LAST,
            created_at DESC
        """
    ).fetchall()

    return render_template(
        "activities.html",
        activities=activities,
    )


# =========================================================
# IMAGE D'UNE ACTIVITÉ
# =========================================================

@app.get(
    "/activites/image/<path:filename>"
)
def activity_image(filename):

    return send_from_directory(
        app.config["ACTIVITIES_IMAGE_FOLDER"],
        filename,
        as_attachment=False,
    )


# =========================================================
# DÉTAIL D'UNE ACTIVITÉ
# =========================================================

@app.get(
    "/activites/<int:activity_id>"
)
def activity_detail(activity_id):

    activity = db().execute(
        """
        SELECT *
        FROM activities
        WHERE id = %s
        AND status = 'Publié'
        """,
        (activity_id,),
    ).fetchone()

    if activity is None:

        return render_template(
            "activity_not_found.html"
        ), 404

    return render_template(
        "activity_detail.html",
        activity=activity,
    )


# =========================================================
# ACTIONS — ADMINISTRATION
# =========================================================

@app.route(
    "/admin/actions",
    methods=["GET", "POST"]
)
@login_required
@admin_required
def manage_actions():

    database = db()

    if request.method == "POST":

        title = request.form.get(
            "title",
            "",
        ).strip()

        category = request.form.get(
            "category",
            "",
        ).strip()

        excerpt = request.form.get(
            "excerpt",
            "",
        ).strip()

        content = request.form.get(
            "content",
            "",
        ).strip()

        status = request.form.get(
            "status",
            "Brouillon",
        ).strip()

        action_date = request.form.get(
            "action_date",
            "",
        ).strip() or None

        location = request.form.get(
            "location",
            "",
        ).strip()

        if status not in (
            "Brouillon",
            "Publié",
        ):
            status = "Brouillon"

        if (
            not title
            or not category
            or not content
        ):

            flash(
                "Le titre, la catégorie et le contenu sont obligatoires.",
                "error",
            )

            return redirect(
                url_for("manage_actions")
            )

        image = request.files.get("image")

        image_name = None
        image_path = None

        # -------------------------------------------------
        # IMAGE
        # -------------------------------------------------

        if image and image.filename:

            original_name = secure_filename(
                image.filename
            )

            if (
                not original_name
                or "." not in original_name
            ):

                flash(
                    "Nom de fichier image invalide.",
                    "error",
                )

                return redirect(
                    url_for("manage_actions")
                )

            extension = (
                original_name
                .rsplit(".", 1)[-1]
                .lower()
            )

            if extension not in ALLOWED_ACTION_IMAGE_EXTENSIONS:

                flash(
                    "Format d'image non autorisé.",
                    "error",
                )

                return redirect(
                    url_for("manage_actions")
                )

            image_name = (
                f"{uuid.uuid4().hex}.{extension}"
            )

            image_folder = app.config[
                "ACTIONS_IMAGE_FOLDER"
            ]

            image_folder.mkdir(
                parents=True,
                exist_ok=True,
            )

            image_path = (
                image_folder
                / image_name
            )

            image.save(image_path)

        try:

            database.execute(
                """
                INSERT INTO actions
                (
                    title,
                    category,
                    excerpt,
                    content,
                    image_name,
                    status,
                    action_date,
                    location
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    title,
                    category,
                    excerpt,
                    content,
                    image_name,
                    status,
                    action_date,
                    location,
                ),
            )

            database.commit()

        except Exception:

            database.rollback()

            if (
                image_path
                and image_path.exists()
            ):
                image_path.unlink()

            app.logger.exception(
                "Erreur lors de la création de l'action."
            )

            flash(
                "Impossible d'enregistrer l'action.",
                "error",
            )

            return redirect(
                url_for("manage_actions")
            )

        flash(
            "Action enregistrée avec succès.",
            "success",
        )

        return redirect(
            url_for("manage_actions")
        )

    actions = database.execute(
        """
        SELECT *
        FROM actions
        ORDER BY
            action_date DESC NULLS LAST,
            created_at DESC
        """
    ).fetchall()

    return render_template(
        "actions_admin.html",
        actions=actions,
    )


# =========================================================
# MODIFIER UNE ACTION
# =========================================================

@app.route(
    "/admin/actions/modifier/<int:action_id>",
    methods=["GET", "POST"]
)
@login_required
@admin_required
def edit_action(action_id):

    database = db()

    action = database.execute(
        """
        SELECT *
        FROM actions
        WHERE id = %s
        """,
        (action_id,),
    ).fetchone()

    if action is None:

        flash(
            "Action introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_actions")
        )

    if request.method == "POST":

        title = request.form.get(
            "title",
            "",
        ).strip()

        category = request.form.get(
            "category",
            "",
        ).strip()

        excerpt = request.form.get(
            "excerpt",
            "",
        ).strip()

        content = request.form.get(
            "content",
            "",
        ).strip()

        status = request.form.get(
            "status",
            "Brouillon",
        ).strip()

        action_date = request.form.get(
            "action_date",
            "",
        ).strip() or None

        location = request.form.get(
            "location",
            "",
        ).strip()

        if status not in (
            "Brouillon",
            "Publié",
        ):
            status = "Brouillon"

        if (
            not title
            or not category
            or not content
        ):

            flash(
                "Le titre, la catégorie et le contenu sont obligatoires.",
                "error",
            )

            return redirect(
                url_for(
                    "edit_action",
                    action_id=action_id,
                )
            )

        image = request.files.get("image")

        new_image_name = action[
            "image_name"
        ]

        new_image_path = None

        if image and image.filename:

            original_name = secure_filename(
                image.filename
            )

            if (
                not original_name
                or "." not in original_name
            ):

                flash(
                    "Nom de fichier image invalide.",
                    "error",
                )

                return redirect(
                    url_for(
                        "edit_action",
                        action_id=action_id,
                    )
                )

            extension = (
                original_name
                .rsplit(".", 1)[-1]
                .lower()
            )

            if extension not in ALLOWED_ACTION_IMAGE_EXTENSIONS:

                flash(
                    "Format d'image non autorisé.",
                    "error",
                )

                return redirect(
                    url_for(
                        "edit_action",
                        action_id=action_id,
                    )
                )

            new_image_name = (
                f"{uuid.uuid4().hex}.{extension}"
            )

            image_folder = app.config[
                "ACTIONS_IMAGE_FOLDER"
            ]

            image_folder.mkdir(
                parents=True,
                exist_ok=True,
            )

            new_image_path = (
                image_folder
                / new_image_name
            )

            image.save(new_image_path)

        try:

            database.execute(
                """
                UPDATE actions
                SET
                    title = %s,
                    category = %s,
                    excerpt = %s,
                    content = %s,
                    image_name = %s,
                    status = %s,
                    action_date = %s,
                    location = %s,
                    updated_at = CURRENT_TIMESTAMP
                WHERE id = %s
                """,
                (
                    title,
                    category,
                    excerpt,
                    content,
                    new_image_name,
                    status,
                    action_date,
                    location,
                    action_id,
                ),
            )

            database.commit()

        except Exception:

            database.rollback()

            if (
                new_image_path
                and new_image_path.exists()
            ):
                new_image_path.unlink()

            app.logger.exception(
                "Erreur lors de la modification de l'action."
            )

            flash(
                "Impossible de modifier l'action.",
                "error",
            )

            return redirect(
                url_for(
                    "edit_action",
                    action_id=action_id,
                )
            )

        if (
            new_image_path
            and action["image_name"]
            and action["image_name"]
            != new_image_name
        ):

            old_path = (
                app.config[
                    "ACTIONS_IMAGE_FOLDER"
                ]
                / action["image_name"]
            )

            if old_path.exists():
                old_path.unlink()

        flash(
            "Action modifiée avec succès.",
            "success",
        )

        return redirect(
            url_for("manage_actions")
        )

    return render_template(
        "action_edit.html",
        action=action,
    )


# =========================================================
# SUPPRIMER UNE ACTION
# =========================================================

@app.post(
    "/admin/actions/supprimer/<int:action_id>"
)
@login_required
@admin_required
def delete_action(action_id):

    database = db()

    action = database.execute(
        """
        SELECT image_name
        FROM actions
        WHERE id = %s
        """,
        (action_id,),
    ).fetchone()

    if action is None:

        flash(
            "Action introuvable.",
            "error",
        )

        return redirect(
            url_for("manage_actions")
        )

    database.execute(
        """
        DELETE FROM actions
        WHERE id = %s
        """,
        (action_id,),
    )

    database.commit()

    if action["image_name"]:

        image_path = (
            app.config[
                "ACTIONS_IMAGE_FOLDER"
            ]
            / action["image_name"]
        )

        if image_path.exists():
            image_path.unlink()

    flash(
        "Action supprimée avec succès.",
        "success",
    )

    return redirect(
        url_for("manage_actions")
    )


# =========================================================
# ACTIONS PUBLIQUES
# =========================================================

@app.get("/actions")
def public_actions():

    actions = db().execute(
        """
        SELECT *
        FROM actions
        WHERE status = 'Publié'
        ORDER BY
            action_date DESC NULLS LAST,
            created_at DESC
        """
    ).fetchall()

    return render_template(
        "actions.html",
        actions=actions,
    )


# =========================================================
# IMAGE D'UNE ACTION
# =========================================================

@app.get(
    "/actions/image/<path:filename>"
)
def action_image(filename):

    return send_from_directory(
        app.config["ACTIONS_IMAGE_FOLDER"],
        filename,
        as_attachment=False,
    )


# =========================================================
# DÉTAIL D'UNE ACTION
# =========================================================

@app.get(
    "/actions/<int:action_id>"
)
def action_detail(action_id):

    action = db().execute(
        """
        SELECT *
        FROM actions
        WHERE id = %s
        AND status = 'Publié'
        """,
        (action_id,),
    ).fetchone()

    if action is None:

        return render_template(
            "action_not_found.html"
        ), 404

    return render_template(
        "action_detail.html",
        action=action,
    )

# =========================================================
# HISTOIRES
# =========================================================

@app.get("/histoire")
def histoire():
    return render_template("histoire.html")

# =========================================================
# IMAGE D'UNE ACTUALITÉ
# =========================================================

@app.get(
    "/actualites/image/<path:filename>"
)
def news_image(filename):

    return send_from_directory(
        app.config["NEWS_IMAGE_FOLDER"],
        filename,
        as_attachment=False,
    )


# =========================================================
# DÉTAIL D'UNE ACTUALITÉ
# =========================================================

@app.get(
    "/actualites/<int:news_id>"
)
def news_detail(news_id):

    item = db().execute(
        """
        SELECT *
        FROM news
        WHERE id = %s
        AND status = 'Publié'
        """,
        (news_id,),
    ).fetchone()

    if item is None:

        return render_template(
            "news_not_found.html"
        ), 404

    return render_template(
        "news_detail.html",
        item=item,
    )


# =========================================================
# BIBLIOTHÈQUE
# =========================================================

@app.route(
    "/bibliotheque",
    methods=["GET", "POST"]
)
@login_required
def library():

    database = db()

    # =====================================================
    # AJOUT D'UN OUVRAGE
    # =====================================================

    if request.method == "POST":

        if not is_admin():

            flash(
                "Seuls les administrateurs peuvent ajouter des ouvrages.",
                "error",
            )

            return redirect(
                url_for("library")
            )

        if not supabase_is_configured():

            flash(
                "Le stockage Supabase n'est pas configuré.",
                "error",
            )

            return redirect(
                url_for("library")
            )

        uploaded = request.files.get(
            "file"
        )

        title = request.form.get(
            "title",
            "",
        ).strip()

        author = request.form.get(
            "author",
            "",
        ).strip()

        category = request.form.get(
            "category",
            "",
        ).strip()

        description = request.form.get(
            "description",
            "",
        ).strip()

        access_grade = request.form.get(
            "access_grade",
            "Apprenti",
        ).strip()

        # -------------------------------------------------
        # VALIDATION DU GRADE
        # -------------------------------------------------

        if access_grade not in ALLOWED_GRADES:

            flash(
                "Niveau d'accès invalide.",
                "error",
            )

            return redirect(
                url_for("library")
            )

        # -------------------------------------------------
        # VALIDATION
        # -------------------------------------------------

        if not title or not category:

            flash(
                "Le titre et la catégorie sont obligatoires.",
                "error",
            )

            return redirect(
                url_for("library")
            )

        if not uploaded or not uploaded.filename:

            flash(
                "Veuillez sélectionner un fichier.",
                "error",
            )

            return redirect(
                url_for("library")
            )

        original_name = secure_filename(
            uploaded.filename
        )

        if (
            not original_name
            or "." not in original_name
        ):

            flash(
                "Nom de fichier invalide.",
                "error",
            )

            return redirect(
                url_for("library")
            )

        extension = (
            original_name
            .rsplit(".", 1)[-1]
            .lower()
        )

        if extension not in ALLOWED_LIBRARY_EXTENSIONS:

            flash(
                "Format non autorisé. Utilisez uniquement PDF ou EPUB.",
                "error",
            )

            return redirect(
                url_for("library")
            )

        # -------------------------------------------------
        # NOM UNIQUE
        # -------------------------------------------------

        stored_name = (
            f"{uuid.uuid4().hex}.{extension}"
        )

        try:

            uploaded.stream.seek(0)

            file_data = uploaded.read()

            if not file_data:

                flash(
                    "Le fichier envoyé est vide.",
                    "error",
                )

                return redirect(
                    url_for("library")
                )

            content_type = library_content_type(
                extension
            )

            storage_url = get_storage_url(
                stored_name
            )

            headers = get_storage_headers()

            headers["Content-Type"] = (
                content_type
            )

            # -------------------------------------------------
            # UPLOAD SUPABASE
            # -------------------------------------------------

            response = httpx.post(
                storage_url,
                headers=headers,
                content=file_data,
                timeout=120.0,
            )

            if response.status_code not in (
                200,
                201,
            ):

                app.logger.error(
                    "Supabase upload %s : %s",
                    response.status_code,
                    response.text[:500],
                )

                flash(
                    "Impossible d'envoyer le fichier vers Supabase.",
                    "error",
                )

                return redirect(
                    url_for("library")
                )

            # -------------------------------------------------
            # ENREGISTREMENT POSTGRESQL
            # -------------------------------------------------

            try:

                database.execute(
                    """
                    INSERT INTO library_items
                    (
                        title,
                        author,
                        category,
                        description,
                        stored_name,
                        original_name,
                        file_extension,
                        access_grade
                    )
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                    """,
                    (
                        title,
                        author,
                        category,
                        description,
                        stored_name,
                        original_name,
                        extension,
                        access_grade,
                    ),
                )

                database.commit()

            except Exception:

                database.rollback()

                # Supprimer le fichier de Supabase
                # si PostgreSQL échoue.

                try:

                    httpx.delete(
                        storage_url,
                        headers=get_storage_headers(),
                        timeout=30.0,
                    )

                except Exception:

                    app.logger.exception(
                        "Impossible de supprimer le fichier Supabase après échec PostgreSQL."
                    )

                raise

            flash(
                "Ouvrage ajouté avec succès.",
                "success",
            )

        except Exception:

            app.logger.exception(
                "Erreur lors de l'ajout de l'ouvrage."
            )

            flash(
                "Une erreur est survenue lors de l'ajout de l'ouvrage.",
                "error",
            )

        return redirect(
            url_for("library")
        )

    # =====================================================
    # RECHERCHE
    # =====================================================

    search = request.args.get(
        "q",
        "",
    ).strip()

    if search:

        pattern = f"%{search}%"

        items = database.execute(
            """
            SELECT *
            FROM library_items
            WHERE
                title ILIKE %s
                OR author ILIKE %s
                OR category ILIKE %s
                OR description ILIKE %s
            ORDER BY added_at DESC
            """,
            (
                pattern,
                pattern,
                pattern,
                pattern,
            ),
        ).fetchall()

    else:

        items = database.execute(
            """
            SELECT *
            FROM library_items
            ORDER BY added_at DESC
            """
        ).fetchall()

    return render_template(
        "library.html",
        items=items,
        search=search,
    )


# =========================================================
# MODIFIER LE GRADE D'ACCÈS D'UN OUVRAGE
# =========================================================

@app.post(
    "/bibliotheque/modifier-acces/<int:item_id>"
)
@login_required
@admin_required
def update_library_access(item_id):

    access_grade = request.form.get(
        "access_grade",
        "Apprenti",
    ).strip()

    if access_grade not in ALLOWED_GRADES:

        flash(
            "Niveau d'accès invalide.",
            "error",
        )

        return redirect(
            url_for("library")
        )

    database = db()

    item = database.execute(
        """
        SELECT id
        FROM library_items
        WHERE id = %s
        """,
        (item_id,),
    ).fetchone()

    if item is None:

        flash(
            "Ouvrage introuvable.",
            "error",
        )

        return redirect(
            url_for("library")
        )

    database.execute(
        """
        UPDATE library_items
        SET access_grade = %s
        WHERE id = %s
        """,
        (
            access_grade,
            item_id,
        ),
    )

    database.commit()

    flash(
        "Niveau d'accès de l'ouvrage modifié avec succès.",
        "success",
    )

    return redirect(
        url_for("library")
    )


# =========================================================
# LECTURE D'UN OUVRAGE
# =========================================================

@app.get(
    "/bibliotheque/lire/<int:item_id>"
)
@login_required
def read_library_item(item_id):

    database = db()

    item = database.execute(
        """
        SELECT *
        FROM library_items
        WHERE id = %s
        """,
        (item_id,),
    ).fetchone()

    if item is None:

        flash(
            "Ouvrage introuvable.",
            "error",
        )

        return redirect(
            url_for("library")
        )

    member = get_member(
        session["member_id"]
    )

    if member is None:

        session.clear()

        flash(
            "Votre session n'est plus valide.",
            "error",
        )

        return redirect(
            url_for("login")
        )

    # -----------------------------------------------------
    # CONTRÔLE DU GRADE
    # -----------------------------------------------------

    if not has_library_access(
        member,
        item["access_grade"],
    ):

        flash(
            "Cet ouvrage est réservé à un grade supérieur.",
            "error",
        )

        return redirect(
            url_for("library")
        )

    return render_template(
        "library_reader.html",
        item=item,
    )


# =========================================================
# FICHIER PRIVÉ — LECTURE
# =========================================================

@app.get(
    "/bibliotheque/fichier/<int:item_id>"
)
@login_required
def library_file(item_id):

    database = db()

    item = database.execute(
        """
        SELECT *
        FROM library_items
        WHERE id = %s
        """,
        (item_id,),
    ).fetchone()

    if item is None:

        return "Ouvrage introuvable.", 404

    member = get_member(
        session["member_id"]
    )

    if member is None:

        session.clear()

        return "Session invalide.", 401

    # -----------------------------------------------------
    # CONTRÔLE DU GRADE
    # -----------------------------------------------------

    if not has_library_access(
        member,
        item["access_grade"],
    ):

        return (
            "Accès refusé : grade insuffisant.",
            403,
        )

    if not supabase_is_configured():

        app.logger.error(
            "Supabase n'est pas configuré."
        )

        return (
            "Stockage de la bibliothèque non configuré.",
            500,
        )

    storage_url = get_storage_url(
        item["stored_name"]
    )

    try:

        response = httpx.get(
            storage_url,
            headers=get_storage_headers(),
            timeout=120.0,
        )

        if response.status_code != 200:

            app.logger.error(
                "Supabase download HTTP %s : %s",
                response.status_code,
                response.text[:500],
            )

            return (
                "Impossible de charger cet ouvrage.",
                500,
            )

        content_type = library_content_type(
            item["file_extension"]
        )

        return Response(
            response.content,
            mimetype=content_type,
            headers={
                "Content-Disposition": (
                    f'inline; filename="{item["original_name"]}"'
                ),
                "Cache-Control": (
                    "private, no-store"
                ),
            },
        )

    except Exception:

        app.logger.exception(
            "Erreur lors de la lecture depuis Supabase."
        )

        return (
            "Impossible de charger cet ouvrage.",
            500,
        )


# =========================================================
# TÉLÉCHARGEMENT D'UN OUVRAGE
# =========================================================

@app.get(
    "/bibliotheque/telecharger/<int:item_id>"
)
@login_required
def download_library_item(item_id):

    database = db()

    item = database.execute(
        """
        SELECT *
        FROM library_items
        WHERE id = %s
        """,
        (item_id,),
    ).fetchone()

    if item is None:

        flash(
            "Ouvrage introuvable.",
            "error",
        )

        return redirect(
            url_for("library")
        )

    member = get_member(
        session["member_id"]
    )

    if member is None:

        session.clear()

        return redirect(
            url_for("login")
        )

    # -----------------------------------------------------
    # CONTRÔLE DU GRADE
    # -----------------------------------------------------

    if not has_library_access(
        member,
        item["access_grade"],
    ):

        flash(
            "Cet ouvrage est réservé à un grade supérieur.",
            "error",
        )

        return redirect(
            url_for("library")
        )

    if not supabase_is_configured():

        flash(
            "Le stockage de la bibliothèque n'est pas configuré.",
            "error",
        )

        return redirect(
            url_for("library")
        )

    storage_url = get_storage_url(
        item["stored_name"]
    )

    try:

        response = httpx.get(
            storage_url,
            headers=get_storage_headers(),
            timeout=120.0,
        )

        if response.status_code != 200:

            app.logger.error(
                "Supabase download HTTP %s : %s",
                response.status_code,
                response.text[:500],
            )

            flash(
                "Impossible de télécharger cet ouvrage.",
                "error",
            )

            return redirect(
                url_for("library")
            )

        content_type = library_content_type(
            item["file_extension"]
        )

        return Response(
            response.content,
            mimetype=content_type,
            headers={
                "Content-Disposition": (
                    f'attachment; filename="{item["original_name"]}"'
                ),
                "Cache-Control": (
                    "private, no-store"
                ),
            },
        )

    except Exception:

        app.logger.exception(
            "Erreur lors du téléchargement depuis Supabase."
        )

        flash(
            "Impossible de télécharger cet ouvrage.",
            "error",
        )

        return redirect(
            url_for("library")
        )


# =========================================================
# SUPPRIMER UN OUVRAGE
# =========================================================

@app.post(
    "/bibliotheque/supprimer/<int:item_id>"
)
@login_required
@admin_required
def delete_library_item(item_id):

    database = db()

    item = database.execute(
        """
        SELECT stored_name
        FROM library_items
        WHERE id = %s
        """,
        (item_id,),
    ).fetchone()

    if item is None:

        flash(
            "Ouvrage introuvable.",
            "error",
        )

        return redirect(
            url_for("library")
        )

    if not supabase_is_configured():

        flash(
            "Le stockage Supabase n'est pas configuré.",
            "error",
        )

        return redirect(
            url_for("library")
        )

    storage_url = get_storage_url(
        item["stored_name"]
    )

    try:

        response = httpx.delete(
            storage_url,
            headers=get_storage_headers(),
            timeout=60.0,
        )

        if response.status_code not in (
            200,
            204,
        ):

            app.logger.error(
                "Erreur suppression Supabase HTTP %s : %s",
                response.status_code,
                response.text[:500],
            )

            flash(
                "Impossible de supprimer le fichier de Supabase.",
                "error",
            )

            return redirect(
                url_for("library")
            )

        database.execute(
            """
            DELETE FROM library_items
            WHERE id = %s
            """,
            (item_id,),
        )

        database.commit()

        flash(
            "Ouvrage supprimé de la bibliothèque.",
            "success",
        )

    except Exception:

        database.rollback()

        app.logger.exception(
            "Erreur lors de la suppression de l'ouvrage."
        )

        flash(
            "Une erreur est survenue lors de la suppression.",
            "error",
        )

    return redirect(
        url_for("library")
    )


# =========================================================
# LANCEMENT
# =========================================================

if __name__ == "__main__":

    app.run(
        debug=True
    )
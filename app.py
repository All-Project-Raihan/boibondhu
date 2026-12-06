import os, uuid, re, logging, time
from pathlib import Path
from datetime import datetime, date, timedelta, timezone
from functools import wraps
from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from decimal import Decimal, InvalidOperation

import requests
from dotenv import load_dotenv
from flask import (Flask, render_template, request, redirect, url_for, flash, session,
                   abort, current_app, g, send_file)
from flask_sqlalchemy import SQLAlchemy
from flask_wtf.csrf import CSRFProtect, CSRFError
from werkzeug.security import generate_password_hash, check_password_hash
from PIL import Image, ImageOps
from sqlalchemy import or_, and_

load_dotenv()
db = SQLAlchemy()
csrf = CSRFProtect()

KINDS = {"borrow":"ধার", "swap":"বিনিময়", "sell":"বিক্রি", "giveaway":"উপহার"}
KIND_ICONS = {"borrow":"🔄", "swap":"🤝", "sell":"🏷️", "giveaway":"🎁"}
DEFAULT_CATEGORIES = ["উপন্যাস", "গল্প", "কবিতা", "ইতিহাস", "বিজ্ঞান ও প্রযুক্তি", "ধর্ম ও দর্শন", "আত্মউন্নয়ন", "শিশু-কিশোর", "একাডেমিক", "জীবনী", "অন্যান্য", "সায়েন্স ফিকশন", "স্পাই থ্রিলার", "গোয়েন্দা গল্প/কাহিনী", "এডভেঞ্চার"]
CONDITIONS = {"new":"নতুন", "like_new":"প্রায় নতুন", "good":"ভালো", "fair":"মোটামুটি"}
LANGUAGES = ["বাংলা", "ইংরেজি", "হিন্দি", "উর্দু", "আরবি", "অন্যান্য"]
BOOK_STATUS = {"available":"পাওয়া যাচ্ছে", "requested":"অনুরোধ গৃহীত", "borrowed":"ধার দেওয়া",
               "sold":"বিক্রি হয়েছে", "given":"হস্তান্তর হয়েছে", "hidden":"লুকানো",
               "mod_hidden":"অ্যাডমিন লুকিয়েছেন", "blocked":"অ্যাডমিন ব্লক করেছেন", "deleted":"মুছে ফেলা হয়েছে"}
REQUEST_STATUS = {"pending":"অপেক্ষমাণ", "accepted":"গৃহীত", "borrowed":"ধার চলছে", "completed":"সম্পন্ন",
                  "declined":"প্রত্যাখ্যাত", "cancelled":"বাতিল"}
# Bootstrap-free tone names used by the CSS badge classes
REQUEST_TONE = {"pending":"amber", "accepted":"blue", "borrowed":"purple", "completed":"green",
                "declined":"red", "cancelled":"gray"}
BOOK_TONE = {"available":"green", "requested":"blue", "borrowed":"purple", "sold":"gray", "given":"gray",
             "hidden":"gray", "mod_hidden":"amber", "blocked":"red", "deleted":"red"}
ACTIVE_REQUEST = ["pending", "accepted", "borrowed"]
NON_PUBLIC_STATUS = {"hidden", "mod_hidden", "blocked", "deleted"}
REPORT_REASONS = ["ভুল তথ্য", "অনুপযুক্ত বিষয়বস্তু", "প্রতারণার আশঙ্কা", "বইটি নেই", "অন্যান্য"]
COVER_HOSTS = {"covers.openlibrary.org", "books.google.com", "books.googleusercontent.com"}
REPORT_STATUS = {"open":"খোলা", "resolved":"সমাধান হয়েছে", "dismissed":"গ্রহণযোগ্য নয়"}
MIN_PASSWORD = 10

_BN_DIGITS = str.maketrans("0123456789", "০১২৩৪৫৬৭৮৯")
_LOGIN_FAILS = {}          # in-memory throttle (per worker); see README for production notes
LOGIN_WINDOW = 15 * 60
LOGIN_MAX_FAILS = 8


def utcnow():
    """Naive UTC timestamp (datetime.utcnow() is deprecated in Python 3.12+)."""
    return datetime.now(timezone.utc).replace(tzinfo=None)


class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    full_name = db.Column(db.String(120), nullable=False)
    email = db.Column(db.String(180), unique=True, nullable=False, index=True)
    password_hash = db.Column(db.String(255), nullable=False)
    phone = db.Column(db.String(30))
    role = db.Column(db.String(20), nullable=False, default="member")
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False)

class Community(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(150), nullable=False)
    slug = db.Column(db.String(180), unique=True, nullable=False, index=True)
    area = db.Column(db.String(150), nullable=False)
    description = db.Column(db.Text)
    is_active = db.Column(db.Boolean, default=True, nullable=False)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    members = db.relationship("CommunityMember", back_populates="community", cascade="all, delete-orphan")
    books = db.relationship("Book", back_populates="community")

class CommunityMember(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False)
    community_id = db.Column(db.Integer, db.ForeignKey("community.id", ondelete="CASCADE"), nullable=False)
    role = db.Column(db.String(20), default="member", nullable=False)
    joined_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    user = db.relationship("User")
    community = db.relationship("Community", back_populates="members")
    __table_args__ = (db.UniqueConstraint("user_id", "community_id"),)

class BookCategory(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(80), unique=True, nullable=False, index=True)
    is_active = db.Column(db.Boolean, default=True, nullable=False)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False)


class Book(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    community_id = db.Column(db.Integer, db.ForeignKey("community.id"), nullable=False, index=True)
    owner_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False, index=True)
    title = db.Column(db.String(255), nullable=False, index=True)
    author = db.Column(db.String(200), nullable=False, index=True)
    publisher = db.Column(db.String(150))
    edition_year = db.Column(db.Integer)
    language = db.Column(db.String(50), default="বাংলা")
    category = db.Column(db.String(80), nullable=False, index=True)
    condition = db.Column(db.String(20), nullable=False)
    listing_type = db.Column(db.String(20), nullable=False, index=True)
    price = db.Column(db.Numeric(10,2))
    borrow_days = db.Column(db.Integer)
    status = db.Column(db.String(20), default="available", nullable=False, index=True)
    description = db.Column(db.Text)
    image_url = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    community = db.relationship("Community", back_populates="books")
    owner = db.relationship("User")

class BookRequest(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    book_id = db.Column(db.Integer, db.ForeignKey("book.id"), nullable=False, index=True)
    requester_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False, index=True)
    request_type = db.Column(db.String(20), nullable=False)
    note = db.Column(db.Text)
    status = db.Column(db.String(20), default="pending", nullable=False, index=True)
    due_date = db.Column(db.Date)
    owner_handover = db.Column(db.Boolean, default=False, nullable=False)
    requester_handover = db.Column(db.Boolean, default=False, nullable=False)
    owner_return = db.Column(db.Boolean, default=False, nullable=False)
    requester_return = db.Column(db.Boolean, default=False, nullable=False)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    book = db.relationship("Book")
    requester = db.relationship("User")


class Wishlist(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    community_id = db.Column(db.Integer, db.ForeignKey("community.id", ondelete="SET NULL"), nullable=True, index=True)
    title = db.Column(db.String(255), nullable=False)
    author = db.Column(db.String(200))
    note = db.Column(db.Text)
    is_active = db.Column(db.Boolean, default=True, nullable=False)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    user = db.relationship("User")
    community = db.relationship("Community")


class DirectMessage(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    sender_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    recipient_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    book_id = db.Column(db.Integer, db.ForeignKey("book.id", ondelete="SET NULL"), nullable=True, index=True)
    body = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False, index=True)
    sender = db.relationship("User", foreign_keys=[sender_id])
    recipient = db.relationship("User", foreign_keys=[recipient_id])
    book = db.relationship("Book")


class ContentReport(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    reporter_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    community_id = db.Column(db.Integer, db.ForeignKey("community.id", ondelete="SET NULL"), nullable=True, index=True)
    book_id = db.Column(db.Integer, db.ForeignKey("book.id", ondelete="SET NULL"), nullable=True, index=True)
    reason = db.Column(db.String(80), nullable=False)
    details = db.Column(db.Text)
    status = db.Column(db.String(20), default="open", nullable=False, index=True)
    resolution_note = db.Column(db.String(500))
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    reporter = db.relationship("User")
    community = db.relationship("Community")
    book = db.relationship("Book")

class MessageRead(db.Model):
    """Recipient-side read receipt; kept separate to avoid altering old message tables."""
    id = db.Column(db.Integer, primary_key=True)
    message_id = db.Column(db.Integer, db.ForeignKey("direct_message.id", ondelete="CASCADE"), nullable=False, unique=True, index=True)
    reader_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    read_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    message = db.relationship("DirectMessage")
    reader = db.relationship("User")


class ActivityLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    community_id = db.Column(db.Integer, db.ForeignKey("community.id", ondelete="SET NULL"), nullable=True, index=True)
    actor_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="SET NULL"), nullable=True, index=True)
    actor_name = db.Column(db.String(120), nullable=False)
    action = db.Column(db.String(80), nullable=False)
    details = db.Column(db.String(500), nullable=False)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False, index=True)
    community = db.relationship("Community")
    actor = db.relationship("User")


class TransactionReview(db.Model):
    """One private-to-public feedback entry per participant per completed transaction."""
    id = db.Column(db.Integer, primary_key=True)
    request_id = db.Column(db.Integer, db.ForeignKey("book_request.id", ondelete="CASCADE"), nullable=False, index=True)
    reviewer_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    reviewee_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    rating = db.Column(db.Integer, nullable=False)
    comment = db.Column(db.String(1000))
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False, index=True)
    transaction = db.relationship("BookRequest")
    reviewer = db.relationship("User", foreign_keys=[reviewer_id])
    reviewee = db.relationship("User", foreign_keys=[reviewee_id])
    __table_args__ = (
        db.UniqueConstraint("request_id", "reviewer_id", name="uq_transaction_review_reviewer"),
        db.CheckConstraint("rating >= 1 AND rating <= 5", name="ck_transaction_review_rating"),
    )


# ---------------------------------------------------------------- v1.8 models (new tables only)

class UserPrefs(db.Model):
    """Per-user settings & verification state. Separate table so the old `user` table is untouched."""
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, unique=True, index=True)
    email_verified = db.Column(db.Boolean, default=False, nullable=False)
    notify_email = db.Column(db.Boolean, default=True, nullable=False)
    notify_sms = db.Column(db.Boolean, default=False, nullable=False)
    lang = db.Column(db.String(5), default="bn", nullable=False)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    user = db.relationship("User")


class Notification(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    kind = db.Column(db.String(30), nullable=False)
    title = db.Column(db.String(200), nullable=False)
    body = db.Column(db.String(600))
    url = db.Column(db.String(300))
    is_read = db.Column(db.Boolean, default=False, nullable=False, index=True)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False, index=True)


class Favorite(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    book_id = db.Column(db.Integer, db.ForeignKey("book.id", ondelete="CASCADE"), nullable=False, index=True)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    book = db.relationship("Book")
    __table_args__ = (db.UniqueConstraint("user_id", "book_id", name="uq_favorite_user_book"),)


class Announcement(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    community_id = db.Column(db.Integer, db.ForeignKey("community.id", ondelete="CASCADE"), nullable=False, index=True)
    author_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="SET NULL"), nullable=True)
    title = db.Column(db.String(150), nullable=False)
    body = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False, index=True)
    community = db.relationship("Community")
    author = db.relationship("User")


class BookNote(db.Model):
    """পাঠ-পর্যালোচনা: a reader's review of the book itself (not of a trade partner)."""
    id = db.Column(db.Integer, primary_key=True)
    book_id = db.Column(db.Integer, db.ForeignKey("book.id", ondelete="CASCADE"), nullable=False, index=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id", ondelete="CASCADE"), nullable=False, index=True)
    rating = db.Column(db.Integer, nullable=False)
    body = db.Column(db.String(1500), nullable=False)
    created_at = db.Column(db.DateTime, default=utcnow, nullable=False, index=True)
    book = db.relationship("Book")
    user = db.relationship("User")
    __table_args__ = (db.UniqueConstraint("book_id", "user_id", name="uq_booknote_book_user"),
                      db.CheckConstraint("rating >= 1 AND rating <= 5", name="ck_booknote_rating"))


class ReminderLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    request_id = db.Column(db.Integer, db.ForeignKey("book_request.id", ondelete="CASCADE"), nullable=False, index=True)
    kind = db.Column(db.String(30), nullable=False)
    sent_at = db.Column(db.DateTime, default=utcnow, nullable=False)
    __table_args__ = (db.UniqueConstraint("request_id", "kind", name="uq_reminder_request_kind"),)


# ---------------------------------------------------------------- helpers

def current_user():
    """Logged-in user, cached for the duration of the request."""
    if "_current_user" not in g:
        uid = session.get("user_id")
        g._current_user = db.session.get(User, uid) if uid else None
    return g._current_user

def log_activity(community, action, details):
    actor = current_user()
    db.session.add(ActivityLog(
        community_id=community.id if community else None,
        actor_id=actor.id if actor else None,
        actor_name=actor.full_name if actor else "System",
        action=action,
        details=(details or "")[:500],
    ))

def like_escape(value):
    return value.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")

def safe_next(target):
    """Only allow same-site relative redirects after login."""
    if target and target.startswith("/") and not target.startswith("//") and "\\" not in target:
        return target
    return None

def login_required(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        if not current_user():
            flash("এই কাজের জন্য আগে লগইন করুন।", "warning")
            return redirect(url_for("login", next=request.full_path.rstrip("?") if request.method == "GET" else None))
        return fn(*args, **kwargs)
    return wrapped

def super_admin_required(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        if not current_user() or current_user().role != "super_admin":
            abort(403)
        return fn(*args, **kwargs)
    return wrapped


def community_admin_required(fn):
    @wraps(fn)
    def wrapped(slug, *args, **kwargs):
        user=current_user()
        community=Community.query.filter_by(slug=slug, is_active=True).first_or_404()
        if not user:
            return redirect(url_for("login"))
        if user.role != "super_admin":
            membership=CommunityMember.query.filter_by(user_id=user.id, community_id=community.id).first()
            if not membership or membership.role != "community_admin":
                abort(403)
        return fn(slug, *args, **kwargs)
    return wrapped


def slugify(s):
    return re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-") or uuid.uuid4().hex[:8]

def active_category_names():
    names = [x.name for x in BookCategory.query.filter_by(is_active=True).order_by(BookCategory.name).all()]
    return names or list(DEFAULT_CATEGORIES)

def user_rating(user_id):
    avg, cnt = db.session.query(db.func.avg(TransactionReview.rating), db.func.count(TransactionReview.id)) \
        .filter(TransactionReview.reviewee_id == user_id).first()
    return (round(float(avg), 1) if avg is not None else None, int(cnt or 0))

def community_counts():
    """(book_counts, member_counts) keyed by community id, for directory cards."""
    book_rows = db.session.query(Book.community_id, db.func.count(Book.id)).filter(Book.status == "available").group_by(Book.community_id).all()
    member_rows = db.session.query(CommunityMember.community_id, db.func.count(CommunityMember.id)).group_by(CommunityMember.community_id).all()
    return {r[0]: r[1] for r in book_rows}, {r[0]: r[1] for r in member_rows}

def find_duplicate(owner_id, title, author, exclude_id=None):
    """Same owner + same title + same author (any community). Different members may each list their own copy."""
    q = Book.query.filter(Book.owner_id == owner_id, Book.status != "deleted",
        db.func.lower(db.func.trim(Book.title)) == title.strip().casefold(),
        db.func.lower(db.func.trim(Book.author)) == author.strip().casefold())
    if exclude_id:
        q = q.filter(Book.id != exclude_id)
    return q.first()

def parse_book_form(form, categories, current_language=None):
    """Validate the book form shared by add/edit. Raises ValueError with a Bengali message."""
    title = form.get("title", "").strip(); author = form.get("author", "").strip()
    kind = form.get("listing_type"); condition = form.get("condition")
    if not title or not author or kind not in KINDS or condition not in CONDITIONS:
        raise ValueError("বইয়ের প্রয়োজনীয় তথ্য পূরণ করুন।")
    if len(title) > 255 or len(author) > 200:
        raise ValueError("বইয়ের নাম ২৫৫ এবং লেখকের নাম ২০০ অক্ষরের মধ্যে রাখুন।")
    price = None
    if kind == "sell":
        try:
            price = Decimal(form.get("price", "").strip())
            if not price.is_finite() or price < 0 or price > Decimal("99999999.99"):
                raise InvalidOperation
        except (InvalidOperation, ValueError):
            raise ValueError("বিক্রির সঠিক মূল্য দিন।")
    borrow_days = form.get("borrow_days", type=int)
    if kind == "borrow" and borrow_days is not None and not 1 <= borrow_days <= 180:
        raise ValueError("ধারের মেয়াদ ১ থেকে ১৮০ দিনের মধ্যে দিন।")
    if kind != "borrow":
        borrow_days = None
    year = form.get("edition_year", type=int)
    if year is not None and not 1000 <= year <= 2100:
        raise ValueError("প্রকাশের বছর ১০০০ থেকে ২১০০-র মধ্যে দিন।")
    language = form.get("language", "বাংলা").strip()
    if language not in LANGUAGES and language != current_language:
        raise ValueError("তালিকা থেকে বৈধ ভাষা নির্বাচন করুন।")
    category = form.get("category", "অন্যান্য").strip()[:80]
    if category not in categories:
        raise ValueError("তালিকা থেকে বৈধ ক্যাটাগরি নির্বাচন করুন।")
    return dict(title=title, author=author, publisher=form.get("publisher", "").strip()[:150] or None,
                edition_year=year, language=language, category=category, condition=condition,
                listing_type=kind, price=price, borrow_days=borrow_days,
                description=form.get("description", "").strip()[:3000])

def save_image(file):
    if not file or not file.filename:
        return None
    ext = file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else ""
    formats = {"jpg":"JPEG", "jpeg":"JPEG", "png":"PNG", "webp":"WEBP"}
    if ext not in formats:
        raise ValueError("JPG, PNG বা WEBP ছবি দিন।")
    raw = file.read()
    if len(raw) > 5 * 1024 * 1024:
        raise ValueError("ছবির আকার ৫ MB-এর বেশি হতে পারবে না।")
    try:
        source = Image.open(BytesIO(raw))
        source.verify()
        source = Image.open(BytesIO(raw))
        if source.format != formats[ext] or source.width > 7000 or source.height > 7000:
            raise ValueError("ছবির ফরম্যাট বা মাত্রা গ্রহণযোগ্য নয়।")
        # Phone photos store rotation in EXIF; apply it before metadata is stripped.
        source = ImageOps.exif_transpose(source)
        source = source.convert("RGB" if ext in {"jpg", "jpeg"} else "RGBA")
        source.thumbnail((1600, 1600))   # keep storage and page weight small
        output = BytesIO()
        opts = {"quality": 85} if formats[ext] in {"JPEG", "WEBP"} else {}
        source.save(output, format=formats[ext], optimize=True, **opts)
        clean = output.getvalue()
    except Exception as exc:
        if isinstance(exc, ValueError):
            raise
        raise ValueError("ছবির ফাইলটি সঠিক নয় বা খোলা যাচ্ছে না।")
    name = uuid.uuid4().hex + "." + ext
    base = os.getenv("SUPABASE_URL", "").rstrip("/")
    key = os.getenv("SUPABASE_SERVICE_ROLE_KEY", "")
    bucket = os.getenv("SUPABASE_STORAGE_BUCKET", "book-images")
    if base and key:
        try:
            hdr = {"apikey":key, "Content-Type":f"image/{'jpeg' if ext in {'jpg','jpeg'} else ext}"}
            if not key.startswith("sb_secret_"):   # পুরনো JWT service_role কী-তে Bearer লাগে; নতুন sb_secret_ কী-তে নয়
                hdr["Authorization"] = f"Bearer {key}"
            r = requests.post(f"{base}/storage/v1/object/{bucket}/{name}", data=clean,
                headers=hdr, timeout=25)
        except requests.RequestException:
            raise ValueError("ছবি আপলোড সার্ভারে পৌঁছানো যায়নি; কিছুক্ষণ পরে আবার চেষ্টা করুন।")
        if r.status_code not in (200,201):
            raise ValueError("Supabase Storage upload ব্যর্থ হয়েছে; bucket ও key পরীক্ষা করুন।")
        return f"{base}/storage/v1/object/public/{bucket}/{name}"
    folder = Path(current_app.config["UPLOAD_FOLDER"])
    folder.mkdir(parents=True, exist_ok=True)
    (folder/name).write_bytes(clean)
    return url_for("static", filename="uploads/"+name)

def login_throttled(email):
    now = time.time()
    for key in (("ip", request.remote_addr), ("email", email)):
        hits = [t for t in _LOGIN_FAILS.get(key, []) if now - t < LOGIN_WINDOW]
        _LOGIN_FAILS[key] = hits
        if len(hits) >= LOGIN_MAX_FAILS:
            return True
    return False

def login_failed(email):
    now = time.time()
    for key in (("ip", request.remote_addr), ("email", email)):
        _LOGIN_FAILS.setdefault(key, []).append(now)
    if len(_LOGIN_FAILS) > 5000:       # keep the dict from growing without bound
        for key in list(_LOGIN_FAILS)[:2500]:
            _LOGIN_FAILS.pop(key, None)


# ---------------------------------------------------------------- v1.8 helpers: mail, SMS, notifications, tokens

def env_bool(name, default=False):
    return os.getenv(name, str(default)).strip().lower() in {"1", "true", "yes", "on"}

def site_url():
    """Public base URL used in e-mail links (set SITE_URL in production)."""
    base = os.getenv("SITE_URL", "").strip().rstrip("/")
    if base: return base
    try: return request.host_url.rstrip("/")
    except RuntimeError: return "http://127.0.0.1:5000"

def abs_url(path):
    return path if (path or "").startswith("http") else site_url() + (path or "/")

def mail_configured():
    return bool(os.getenv("SMTP_HOST", "").strip())

def _smtp_send(to, subject, text, html=None):
    import smtplib, ssl
    from email.message import EmailMessage
    host = os.getenv("SMTP_HOST", "").strip()
    sender = os.getenv("SMTP_FROM") or os.getenv("SMTP_USER") or "no-reply@localhost"
    if not host:      # development mode: print instead of sending
        logging.getLogger("boibondhu.mail").warning("\n===== ইমেইল (SMTP কনফিগার নেই, কনসোলে দেখানো হলো) =====\nTo: %s\nSubject: %s\n\n%s\n=====", to, subject, text)
        return True
    msg = EmailMessage()
    msg["From"] = f"বইবন্ধু <{sender}>" if "<" not in sender else sender
    msg["To"] = to; msg["Subject"] = subject
    msg.set_content(text)
    if html: msg.add_alternative(html, subtype="html")
    port = int(os.getenv("SMTP_PORT", "587"))
    user, pw = os.getenv("SMTP_USER", ""), os.getenv("SMTP_PASSWORD", "")
    mode = os.getenv("SMTP_SECURITY", "starttls").lower()      # starttls | ssl | none
    if mode == "ssl":
        s = smtplib.SMTP_SSL(host, port, timeout=15, context=ssl.create_default_context())
    else:
        s = smtplib.SMTP(host, port, timeout=15)
        if mode == "starttls": s.starttls(context=ssl.create_default_context())
    try:
        if user: s.login(user, pw)
        s.send_message(msg)
    finally:
        try: s.quit()
        except Exception: pass
    return True

def _sms_send(to, text):
    url = os.getenv("SMS_WEBHOOK_URL", "").strip()
    if not url:
        logging.getLogger("boibondhu.sms").warning("SMS (webhook কনফিগার নেই) to=%s: %s", to, text); return False
    headers = {"Content-Type": "application/json"}
    if os.getenv("SMS_WEBHOOK_TOKEN"): headers["Authorization"] = "Bearer " + os.getenv("SMS_WEBHOOK_TOKEN")
    r = requests.post(url, json={"to": to, "message": text}, headers=headers, timeout=10)
    r.raise_for_status(); return True

def _deliver_async(app, jobs):
    """Send e-mails/SMS on a background thread so a slow SMTP server never blocks a page."""
    import threading
    def run():
        for kind, args in jobs:
            try:
                (_smtp_send if kind == "mail" else _sms_send)(*args)
            except Exception:
                app.logger.exception("%s পাঠানো যায়নি", kind)
    threading.Thread(target=run, daemon=True).start()

def get_prefs(user_id, create=True):
    p = UserPrefs.query.filter_by(user_id=user_id).first()
    if not p and create:
        p = UserPrefs(user_id=user_id, email_verified=False)
        db.session.add(p); db.session.flush()
    return p

def is_verified(user):
    if not user: return False
    p = UserPrefs.query.filter_by(user_id=user.id).first()
    return bool(p and p.email_verified) or user.role == "super_admin"

def notify(user_id, kind, title, body="", url="", send_email=True, send_sms=False, dedupe=False):
    """Create an in-app notification and queue e-mail/SMS (sent after the request by flush_outbox).
    The caller is responsible for db.session.commit()."""
    if dedupe and Notification.query.filter_by(user_id=user_id, kind=kind, url=url, is_read=False).first():
        return None
    n = Notification(user_id=user_id, kind=kind, title=title[:200], body=(body or "")[:600], url=(url or "")[:300])
    db.session.add(n)
    if send_email or send_sms:
        if not hasattr(g, "_outbox"): g._outbox = []
        g._outbox.append((user_id, kind, title, body, url, send_email, send_sms))
    return n

def flush_outbox(app):
    """Turn queued notifications into e-mails/SMS according to each user's preferences."""
    items = getattr(g, "_outbox", None)
    if not items: return
    g._outbox = []
    jobs = []
    for user_id, kind, title, body, url, want_mail, want_sms in items:
        u = db.session.get(User, user_id)
        if not u: continue
        p = UserPrefs.query.filter_by(user_id=user_id).first()
        link = abs_url(url) if url else site_url()
        if want_mail and (p is None or p.notify_email):
            jobs.append(("mail", (u.email, f"বইবন্ধু: {title}",
                        f"আসসালামু আলাইকুম {u.full_name},\n\n{title}\n{body}\n\nবিস্তারিত: {link}\n\n— বইবন্ধু\n(নোটিফিকেশন বন্ধ করতে প্রোফাইল > নোটিফিকেশন সেটিংস)")))
        if want_sms and p and p.notify_sms and u.phone:
            jobs.append(("sms", (u.phone, f"বইবন্ধু: {title} {link}")))
    if jobs: _deliver_async(app, jobs)

def _token_serializer(salt):
    from itsdangerous import URLSafeTimedSerializer
    return URLSafeTimedSerializer(current_app.config["SECRET_KEY"], salt=salt)

def make_verify_token(user):
    return _token_serializer("verify-email").dumps({"u": user.id, "e": user.email})

def read_verify_token(token, max_age=3 * 86400):
    return _token_serializer("verify-email").loads(token, max_age=max_age)

def make_reset_token(user):
    # includes a slice of the current password hash => token dies as soon as the password changes
    return _token_serializer("reset-password").dumps({"u": user.id, "h": user.password_hash[-12:]})

def read_reset_token(token, max_age=3600):
    return _token_serializer("reset-password").loads(token, max_age=max_age)

def send_verification_email(user):
    link = abs_url(url_for("verify_email", token=make_verify_token(user)))
    _deliver_async(current_app._get_current_object(), [("mail", (user.email, "বইবন্ধু: ইমেইল যাচাই করুন",
        f"আসসালামু আলাইকুম {user.full_name},\n\nবইবন্ধুতে স্বাগতম! ইমেইল যাচাই করতে নিচের লিংকে ক্লিক করুন (৩ দিন পর্যন্ত কার্যকর):\n{link}\n\nআপনি নিবন্ধন না করে থাকলে এই মেইল উপেক্ষা করুন।\n\n— বইবন্ধু"))])

_RATE = {}
def rate_limited(key, limit, window):
    """Tiny in-memory limiter (per worker). Returns True when the caller is over the limit."""
    now = time.time()
    hits = [t for t in _RATE.get(key, []) if now - t < window]
    if len(hits) >= limit:
        _RATE[key] = hits; return True
    hits.append(now); _RATE[key] = hits
    if len(_RATE) > 5000:
        for k in list(_RATE)[:2500]: _RATE.pop(k, None)
    return False

def notify_wishlist_matches(book):
    """Tell members who are looking for this title that it has just been listed."""
    q = Wishlist.query.filter(Wishlist.is_active.is_(True), Wishlist.user_id != book.owner_id,
        Wishlist.title.ilike(f"%{like_escape(book.title)}%", escape="\\"))
    sent = set()
    for w in q.limit(200).all():
        if w.user_id in sent or (w.community_id and w.community_id != book.community_id): continue
        sent.add(w.user_id)
        notify(w.user_id, "wishlist", f"আপনার খোঁজা বই পাওয়া গেছে: {book.title}",
               f"{book.author} — {book.community.name if book.community else ''}", url_for("book_detail", book_id=book.id), send_sms=True)
    return len(sent)

def badges_for(user_id):
    """Computed on the fly (no stored state): small recognitions shown on the member profile."""
    u = db.session.get(User, user_id)
    if not u: return []
    books = Book.query.filter(Book.owner_id == user_id, Book.status != "deleted").count()
    gifts = Book.query.filter(Book.owner_id == user_id, Book.listing_type == "giveaway", Book.status != "deleted").count()
    done = BookRequest.query.join(Book).filter(or_(Book.owner_id == user_id, BookRequest.requester_id == user_id),
                                              BookRequest.status == "completed").count()
    avg, cnt = user_rating(user_id)
    notes = BookNote.query.filter_by(user_id=user_id).count()
    out = []
    def add(icon, name, desc): out.append({"icon": icon, "name": name, "desc": desc})
    if is_verified(u): add("✅", "যাচাইকৃত সদস্য", "ইমেইল যাচাই করা হয়েছে")
    if books >= 1: add("📗", "প্রথম বই", "প্রথম বই শেয়ার করেছেন")
    if books >= 10: add("📚", "ছোট গ্রন্থাগারিক", "১০টি বা বেশি বই যুক্ত করেছেন")
    if books >= 50: add("🏛️", "গ্রন্থাগার-প্রতিষ্ঠাতা", "৫০টি বা বেশি বই যুক্ত করেছেন")
    if done >= 1: add("🤝", "প্রথম লেনদেন", "প্রথম লেনদেন সম্পন্ন করেছেন")
    if done >= 5: add("🌟", "বিশ্বস্ত বিনিময়কারী", "৫টি লেনদেন সম্পন্ন")
    if done >= 20: add("🏅", "বইবন্ধু-রত্ন", "২০টি লেনদেন সম্পন্ন")
    if gifts >= 3: add("🎁", "দানশীল পাঠক", "৩টি বা বেশি বই উপহার হিসেবে তুলেছেন")
    if cnt >= 3 and avg and avg >= 4.5: add("⭐", "পাঁচতারা সদস্য", "৩+ রেটিংয়ে গড় ৪.৫ বা বেশি")
    if notes >= 5: add("✍️", "পাঠ-সমালোচক", "৫টি বইয়ের পর্যালোচনা লিখেছেন")
    if (utcnow() - u.created_at).days >= 180: add("🌳", "পুরনো বন্ধু", "৬ মাসের বেশি সময় ধরে সাথে আছেন")
    return out


def create_app():
    app = Flask(__name__)
    secret = os.getenv("SECRET_KEY", "")
    if not secret or secret.startswith("replace-with"):
        logging.getLogger(__name__).warning(
            "SECRET_KEY সেট করা নেই; অস্থায়ী কী ব্যবহৃত হচ্ছে। প্রতিবার রিস্টার্টে (এবং একাধিক worker-এ) সবাই লগআউট হবে।")
        secret = os.urandom(32).hex()
    app.config["SECRET_KEY"] = secret
    app.config["SESSION_COOKIE_HTTPONLY"] = True
    app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
    app.config["SESSION_COOKIE_SECURE"] = os.getenv("COOKIE_SECURE", "false").lower() == "true"
    app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(days=7)
    db_url = os.getenv("DATABASE_URL", "sqlite:///boibondhu.db")
    if db_url.startswith("postgres://"):
        db_url = db_url.replace("postgres://", "postgresql+psycopg://", 1)
    elif db_url.startswith("postgresql://"):
        db_url = db_url.replace("postgresql://", "postgresql+psycopg://", 1)
    app.config["SQLALCHEMY_DATABASE_URI"] = db_url
    app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
    app.config["SQLALCHEMY_ENGINE_OPTIONS"] = {"pool_pre_ping": True}
    app.config["MAX_CONTENT_LENGTH"] = int(os.getenv("MAX_CONTENT_LENGTH_MB","5")) * 1024 * 1024
    app.config["UPLOAD_FOLDER"] = str(Path(app.root_path)/"static"/"uploads")
    tz_offset = timedelta(hours=float(os.getenv("TZ_OFFSET_HOURS", "6")))   # Bangladesh = UTC+6
    if os.getenv("TRUST_PROXY", "false").lower() == "true":                    # Render / reverse proxy
        from werkzeug.middleware.proxy_fix import ProxyFix
        app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)
    db.init_app(app)
    csrf.init_app(app)

    # ------------------------------------------------ template globals & filters
    @app.context_processor
    def globals_for_templates():
        u=current_user()
        managed_communities=[]; unread_count=0; pending_incoming=0; notif_count=0; prefs=None
        if u:
            notif_count = Notification.query.filter_by(user_id=u.id, is_read=False).count()
            prefs = UserPrefs.query.filter_by(user_id=u.id).first()
            managed_communities=[m.community for m in CommunityMember.query.filter_by(user_id=u.id,role="community_admin").all() if m.community.is_active]
            read_ids = db.session.query(MessageRead.message_id).filter(MessageRead.reader_id == u.id)
            unread_count = DirectMessage.query.filter(
                DirectMessage.recipient_id == u.id,
                ~DirectMessage.id.in_(read_ids)
            ).count()
            pending_incoming = BookRequest.query.join(Book).filter(
                Book.owner_id == u.id, BookRequest.status == "pending").count()
        return {"current_user":u, "KINDS":KINDS, "KIND_ICONS":KIND_ICONS, "CONDITIONS":CONDITIONS,
                "LANGUAGES":LANGUAGES, "BOOK_STATUS":BOOK_STATUS, "BOOK_TONE":BOOK_TONE,
                "REQUEST_STATUS":REQUEST_STATUS, "REQUEST_TONE":REQUEST_TONE,
                "REPORT_REASONS":REPORT_REASONS, "REPORT_STATUS":REPORT_STATUS,
                "MIN_PASSWORD":MIN_PASSWORD,
                "today":date.today().isoformat(), "today_date":date.today(),
                "managed_communities":managed_communities, "unread_count":unread_count,
                "pending_incoming":pending_incoming, "notif_count":notif_count, "prefs":prefs,
                "email_verified": (is_verified(u) if u else False), "mail_configured": mail_configured(),
                "lang": session.get("lang", "bn")}

    @app.template_filter("bn")
    def bn(v):
        return str(v).translate(_BN_DIGITS) if v is not None else ""

    @app.template_filter("money")
    def money(v):
        return ("৳" + f"{v:,.0f}".translate(_BN_DIGITS)) if v is not None else "—"

    @app.template_filter("datefmt")
    def datefmt(v):
        return v.strftime("%d-%m-%Y").translate(_BN_DIGITS) if v else "—"

    @app.template_filter("dtfmt")
    def dtfmt(v):
        return (v + tz_offset).strftime("%d-%m-%Y, %H:%M").translate(_BN_DIGITS) if v else "—"

    @app.template_filter("timeago")
    def timeago(v):
        if not v:
            return "—"
        secs = (utcnow() - v).total_seconds()
        if secs < 60: return "এইমাত্র"
        if secs < 3600: return f"{int(secs//60)} মিনিট আগে".translate(_BN_DIGITS)
        if secs < 86400: return f"{int(secs//3600)} ঘণ্টা আগে".translate(_BN_DIGITS)
        if secs < 86400*30: return f"{int(secs//86400)} দিন আগে".translate(_BN_DIGITS)
        return (v + tz_offset).strftime("%d-%m-%Y").translate(_BN_DIGITS)

    @app.after_request
    def security_headers(resp):
        resp.headers.setdefault("X-Content-Type-Options", "nosniff")
        resp.headers.setdefault("X-Frame-Options", "DENY")
        resp.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
        resp.headers.setdefault("Permissions-Policy", "camera=(self), microphone=(), geolocation=()")
        resp.headers.setdefault("Content-Security-Policy",
            "default-src 'self'; img-src 'self' data: https:; "
            "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com; "
            "font-src https://fonts.gstatic.com; script-src 'self'; "
            "base-uri 'self'; form-action 'self'; frame-ancestors 'none'")
        flush_outbox(app)
        return resp

    # ------------------------------------------------ error pages
    def render_error(code, title, message):
        return render_template("error.html", code=code, title=title, message=message), code

    @app.errorhandler(403)
    def e403(e): return render_error(403, "প্রবেশের অনুমতি নেই", "এই পাতাটি দেখার বা এই কাজটি করার অনুমতি আপনার নেই।")
    @app.errorhandler(404)
    def e404(e): return render_error(404, "পাতাটি খুঁজে পাওয়া যায়নি", "লিংকটি ভুল হতে পারে, অথবা বইটি সরিয়ে নেওয়া হয়েছে।")
    @app.errorhandler(400)
    def e400(e): return render_error(400, "অনুরোধটি সঠিক নয়", "পাঠানো তথ্যে সমস্যা আছে। পাতাটি রিফ্রেশ করে আবার চেষ্টা করুন।")
    @app.errorhandler(413)
    def e413(e): return render_error(413, "ফাইল অনেক বড়", "ফাইলের আকার সর্বোচ্চ সীমার বেশি। ছোট ফাইল দিয়ে আবার চেষ্টা করুন।")
    @app.errorhandler(500)
    def e500(e):
        db.session.rollback()
        return render_error(500, "কিছু একটা ভুল হয়েছে", "আমরা সমস্যাটি দেখছি। কিছুক্ষণ পর আবার চেষ্টা করুন।")
    @app.errorhandler(CSRFError)
    def ecsrf(e):
        flash("নিরাপত্তা টোকেনের মেয়াদ শেষ হয়েছে। পাতাটি রিফ্রেশ করে আবার চেষ্টা করুন।", "warning")
        return redirect(request.referrer or url_for("index"))

    @app.get("/healthz")
    def healthz():
        db.session.execute(db.text("SELECT 1"))
        return {"status": "ok"}

    # ------------------------------------------------ public pages
    @app.route("/")
    def index():
        communities = Community.query.filter_by(is_active=True).order_by(Community.name).all()
        visible = (Book.status == "available") & (Community.is_active.is_(True))
        books = Book.query.join(Community).filter(visible).order_by(Book.created_at.desc()).limit(8).all()
        book_total = Book.query.join(Community).filter(visible).count()
        stats = (len(communities), User.query.count(), book_total)
        category_rows = db.session.query(Book.category, db.func.count(Book.id)).join(Community) \
            .filter(visible).group_by(Book.category).order_by(db.func.count(Book.id).desc()).limit(10).all()
        kind_rows = db.session.query(Book.listing_type, db.func.count(Book.id)).join(Community) \
            .filter(visible).group_by(Book.listing_type).all()
        kind_counts = {r[0]: r[1] for r in kind_rows}
        book_counts, member_counts = community_counts()
        wishes = Wishlist.query.filter_by(is_active=True).order_by(Wishlist.created_at.desc()).limit(3).all()
        return render_template("index.html", communities=communities, books=books, stats=stats,
                               categories=[(r[0], r[1]) for r in category_rows], kind_counts=kind_counts,
                               book_counts=book_counts, member_counts=member_counts, wishes=wishes)

    @app.route("/register", methods=["GET","POST"])
    def register():
        if current_user():
            return redirect(url_for("dashboard"))
        form = request.form if request.method == "POST" else {}
        if request.method == "POST":
            name=request.form.get("full_name","").strip()
            email=request.form.get("email","").strip().lower()
            password=request.form.get("password","")
            phone=request.form.get("phone","").strip()
            if not name or len(name)>120 or "@" not in email or len(email)>180:
                flash("আপনার নাম ও সঠিক ইমেইল দিন।","danger")
            elif len(password) < MIN_PASSWORD:
                flash(f"পাসওয়ার্ড কমপক্ষে {MIN_PASSWORD} অক্ষরের হতে হবে।".translate(_BN_DIGITS),"danger")
            elif password != request.form.get("password2",""):
                flash("দুই জায়গার পাসওয়ার্ড মিলছে না।","danger")
            elif len(phone) > 30:
                flash("ফোন নম্বর ৩০ অক্ষরের মধ্যে দিন।","danger")
            elif User.query.filter_by(email=email).first():
                flash("এই ইমেইলটি আগে ব্যবহার করা হয়েছে।","warning")
            else:
                u=User(full_name=name,email=email,phone=phone or None,
                       password_hash=generate_password_hash(password))
                db.session.add(u); db.session.flush()
                # no mail server configured and verification not enforced => don't nag with a banner nobody can act on
                db.session.add(UserPrefs(user_id=u.id, email_verified=(not mail_configured() and not env_bool("REQUIRE_EMAIL_VERIFICATION"))))
                db.session.commit()
                session.clear(); session.permanent=True; session["user_id"]=u.id
                g.pop("_current_user", None)
                if mail_configured() or env_bool("REQUIRE_EMAIL_VERIFICATION"):
                    try: send_verification_email(u)
                    except Exception: current_app.logger.exception("যাচাই-ইমেইল পাঠানো যায়নি")
                flash("নিবন্ধন সম্পন্ন। এখন যেকোনো কমিউনিটিতে যোগ দিন।","success")
                return redirect(url_for("communities"))
        return render_template("auth.html", mode="register", form=form)

    @app.route("/login", methods=["GET","POST"])
    def login():
        if current_user():
            return redirect(url_for("dashboard"))
        nxt = safe_next(request.values.get("next"))
        form = request.form if request.method == "POST" else {}
        if request.method=="POST":
            email=request.form.get("email","").strip().lower()
            if login_throttled(email):
                flash("অনেকবার ভুল চেষ্টা হয়েছে। ১৫ মিনিট পর আবার চেষ্টা করুন।","warning")
                return render_template("auth.html",mode="login",form=form,next=nxt), 429
            u=User.query.filter_by(email=email).first()
            if u and check_password_hash(u.password_hash,request.form.get("password","")):
                session.clear(); session.permanent=True; session["user_id"]=u.id
                return redirect(nxt or url_for("dashboard"))
            login_failed(email)
            flash("ইমেইল অথবা পাসওয়ার্ড সঠিক নয়।","danger")
        return render_template("auth.html",mode="login",form=form,next=nxt)

    @app.post("/logout")
    def logout():
        session.clear(); return redirect(url_for("index"))

    @app.route("/profile", methods=["GET", "POST"])
    @login_required
    def profile_edit():
        user = current_user()
        if request.method == "POST":
            name = request.form.get("full_name", "").strip()
            phone = request.form.get("phone", "").strip()
            if not name or len(name) > 120 or len(phone) > 30:
                flash("নাম আবশ্যক এবং ফোন নম্বর ৩০ অক্ষরের মধ্যে দিন।", "danger")
            else:
                user.full_name = name
                user.phone = phone or None
                db.session.commit()
                flash("প্রোফাইল আপডেট হয়েছে।", "success")
                return redirect(url_for("member_profile", user_id=user.id))
        return render_template("profile_edit.html", user=user)

    @app.get("/members/<int:user_id>")
    def member_profile(user_id):
        user = db.get_or_404(User, user_id)
        book_count = Book.query.filter(Book.owner_id == user.id, Book.status != "deleted").count()
        completed_count = BookRequest.query.join(Book).filter(
            or_(Book.owner_id == user.id, BookRequest.requester_id == user.id),
            BookRequest.status == "completed").count()
        communities = CommunityMember.query.filter_by(user_id=user.id).join(Community).filter(Community.is_active.is_(True)).all()
        reviews = TransactionReview.query.filter_by(reviewee_id=user.id).order_by(TransactionReview.created_at.desc()).limit(30).all()
        average_rating, rating_count = user_rating(user.id)
        member_books = Book.query.join(Community).filter(Book.owner_id == user.id, Book.status == "available",
            Community.is_active.is_(True)).order_by(Book.created_at.desc()).limit(8).all()
        return render_template("member_profile.html", user=user, book_count=book_count,
                               completed_count=completed_count, memberships=communities,
                               reviews=reviews, average_rating=average_rating, rating_count=rating_count,
                               member_books=member_books, badges=badges_for(user.id))

    @app.get("/communities")
    def communities():
        items = Community.query.filter_by(is_active=True).order_by(Community.name).all()
        book_counts, member_counts = community_counts()
        joined_ids = set()
        if current_user():
            joined_ids = {m.community_id for m in CommunityMember.query.filter_by(user_id=current_user().id).all()}
        return render_template("communities.html", communities=items, book_counts=book_counts,
                               member_counts=member_counts, joined_ids=joined_ids)

    @app.get("/communities/<slug>")
    def community_detail(slug):
        c=Community.query.filter_by(slug=slug,is_active=True).first_or_404()
        user=current_user()
        joined=bool(user and CommunityMember.query.filter_by(user_id=user.id,community_id=c.id).first())
        q=request.args.get("q","").strip()[:120]
        category=request.args.get("category","").strip()[:80]
        query=Book.query.filter_by(community_id=c.id,status="available")
        if q:
            like=f"%{like_escape(q)}%"
            query=query.filter(or_(Book.title.ilike(like,escape="\\"),Book.author.ilike(like,escape="\\")))
        if category: query=query.filter(Book.category==category)
        books=query.order_by(Book.created_at.desc()).all()
        category_rows=db.session.query(Book.category,db.func.count(Book.id)).filter(
            Book.community_id==c.id,Book.status=="available").group_by(Book.category).order_by(db.func.count(Book.id).desc()).all()
        member_count=CommunityMember.query.filter_by(community_id=c.id).count()
        total_books=Book.query.filter_by(community_id=c.id,status="available").count()
        admins=CommunityMember.query.filter_by(community_id=c.id,role="community_admin").join(User).limit(4).all()
        recent_members=CommunityMember.query.filter_by(community_id=c.id).order_by(CommunityMember.joined_at.desc()).limit(8).all()
        announcements=Announcement.query.filter_by(community_id=c.id).order_by(Announcement.created_at.desc()).limit(5).all()
        return render_template("community.html",community=c,joined=joined,books=books,member_count=member_count,announcements=announcements,
            total_books=total_books,q=q,category=category,categories=[(r[0],r[1]) for r in category_rows],
            admins=admins,recent_members=recent_members)

    @app.post("/communities/<slug>/join")
    @login_required
    def join_community(slug):
        c=Community.query.filter_by(slug=slug,is_active=True).first_or_404()
        if not CommunityMember.query.filter_by(user_id=current_user().id,community_id=c.id).first():
            db.session.add(CommunityMember(user_id=current_user().id,community_id=c.id))
            log_activity(c, "member_joined", f"নতুন সদস্য যোগ দিয়েছেন: {current_user().full_name}")
            db.session.commit()
            flash("কমিউনিটিতে যোগদান সম্পন্ন হয়েছে। এখন বই যুক্ত করতে পারবেন।","success")
        else: flash("আপনি ইতিমধ্যে সদস্য।","info")
        return redirect(url_for("community_detail",slug=slug))

    @app.post("/communities/<slug>/leave")
    @login_required
    def leave_community(slug):
        c=Community.query.filter_by(slug=slug,is_active=True).first_or_404()
        user=current_user()
        m=CommunityMember.query.filter_by(user_id=user.id,community_id=c.id).first()
        if not m:
            flash("আপনি এই কমিউনিটির সদস্য নন।","info")
        elif m.role=="community_admin" and CommunityMember.query.filter_by(community_id=c.id,role="community_admin").count()<=1:
            flash("আপনি এই কমিউনিটির শেষ অ্যাডমিন; আগে অন্য কাউকে অ্যাডমিন করুন।","warning")
        elif Book.query.filter(Book.community_id==c.id,Book.owner_id==user.id,Book.status!="deleted").first():
            flash("এই কমিউনিটিতে আপনার বই আছে। আগে বইগুলো মুছুন বা সরান, তারপর কমিউনিটি ছাড়ুন।","warning")
        else:
            db.session.delete(m); log_activity(c,"member_left",f"সদস্য কমিউনিটি ছেড়েছেন: {user.full_name}")
            db.session.commit(); flash("আপনি কমিউনিটি ছেড়েছেন।","success")
        return redirect(url_for("community_detail",slug=slug))

    @app.get("/books")
    def books():
        q=request.args.get("q","").strip()[:120]
        kind=request.args.get("kind","")
        community_id=request.args.get("community_id",type=int)
        category=request.args.get("category","").strip()[:80]
        language=request.args.get("language","").strip()[:50]
        condition=request.args.get("condition","")
        sort=request.args.get("sort","newest")
        query=Book.query.join(Community).filter(Book.status=="available",Community.is_active.is_(True))
        if q:
            like=f"%{like_escape(q)}%"
            query=query.filter(or_(Book.title.ilike(like,escape="\\"),Book.author.ilike(like,escape="\\"),Book.publisher.ilike(like,escape="\\")))
        if kind in KINDS: query=query.filter(Book.listing_type==kind)
        else: kind=""
        if community_id: query=query.filter(Book.community_id==community_id)
        if category: query=query.filter(Book.category==category)
        if language: query=query.filter(Book.language==language)
        if condition in CONDITIONS: query=query.filter(Book.condition==condition)
        else: condition=""
        if sort=="title": query=query.order_by(Book.title.asc(),Book.id.desc())
        elif sort=="price": query=query.order_by(Book.price.asc().nullslast(),Book.created_at.desc())
        else: sort="newest"; query=query.order_by(Book.created_at.desc())
        pagination=query.paginate(page=max(1,request.args.get("page",1,type=int)),per_page=24,error_out=False)
        categories=[x[0] for x in db.session.query(Book.category).join(Community).filter(Book.status=="available",Community.is_active.is_(True),Book.category.isnot(None)).distinct().order_by(Book.category).all()]
        languages=[x[0] for x in db.session.query(Book.language).join(Community).filter(Book.status=="available",Community.is_active.is_(True),Book.language.isnot(None)).distinct().order_by(Book.language).all()]
        return render_template("books.html",books=pagination.items,pagination=pagination,
            communities=Community.query.filter_by(is_active=True).order_by(Community.name).all(),
            q=q,kind=kind,selected=community_id,category=category,language=language,
            condition=condition,sort=sort,categories=categories,languages=languages)

    @app.get("/books/all")
    def books_list():
        """Plain table of every public book across all active communities."""
        q=request.args.get("q","").strip()[:120]
        category=request.args.get("category","").strip()[:80]
        community_id=request.args.get("community_id",type=int)
        sort=request.args.get("sort","title")
        query=Book.query.join(Community).filter(~Book.status.in_(list(NON_PUBLIC_STATUS)),Community.is_active.is_(True))
        if q:
            like=f"%{like_escape(q)}%"
            query=query.filter(or_(Book.title.ilike(like,escape="\\"),Book.author.ilike(like,escape="\\")))
        if category: query=query.filter(Book.category==category)
        if community_id: query=query.filter(Book.community_id==community_id)
        if sort=="author": query=query.order_by(Book.author.asc(),Book.title.asc())
        elif sort=="newest": query=query.order_by(Book.created_at.desc())
        else: sort="title"; query=query.order_by(Book.title.asc(),Book.id.asc())
        pagination=query.paginate(page=max(1,request.args.get("page",1,type=int)),per_page=50,error_out=False)
        categories=[x[0] for x in db.session.query(Book.category).join(Community).filter(~Book.status.in_(list(NON_PUBLIC_STATUS)),Community.is_active.is_(True)).distinct().order_by(Book.category).all()]
        return render_template("books_list.html",books=pagination.items,pagination=pagination,
            communities=Community.query.filter_by(is_active=True).order_by(Community.name).all(),
            q=q,category=category,selected=community_id,sort=sort,categories=categories)

    @app.get("/books/<int:book_id>")
    def book_detail(book_id):
        b=db.get_or_404(Book,book_id)
        user=current_user()
        if b.status in NON_PUBLIC_STATUS and (not user or (user.id!=b.owner_id and user.role!="super_admin")): abort(404)
        owner_rating, owner_rating_count = user_rating(b.owner_id)
        owner_completed = BookRequest.query.join(Book).filter(
            or_(Book.owner_id == b.owner_id, BookRequest.requester_id == b.owner_id),
            BookRequest.status == "completed").count()
        my_request = None; pending_for_book = 0
        if user:
            my_request = BookRequest.query.filter(BookRequest.book_id==b.id, BookRequest.requester_id==user.id,
                BookRequest.status.in_(ACTIVE_REQUEST)).order_by(BookRequest.created_at.desc()).first()
            if user.id == b.owner_id:
                pending_for_book = BookRequest.query.filter_by(book_id=b.id, status="pending").count()
        related = Book.query.join(Community).filter(Book.id!=b.id, Book.status=="available", Community.is_active.is_(True),
            or_(Book.author==b.author, Book.category==b.category)).order_by(Book.created_at.desc()).limit(12).all()
        related.sort(key=lambda x: x.author != b.author)   # same-author books first (stable)
        other_copies=Book.query.join(Community).filter(Book.id!=b.id, Book.owner_id!=b.owner_id, Book.status=="available",
            Community.is_active.is_(True), db.func.lower(db.func.trim(Book.title))==b.title.strip().casefold(),
            db.func.lower(db.func.trim(Book.author))==b.author.strip().casefold()).order_by(Book.created_at.desc()).limit(12).all()
        notes=BookNote.query.filter_by(book_id=b.id).order_by(BookNote.created_at.desc()).limit(50).all()
        note_avg=db.session.query(db.func.avg(BookNote.rating)).filter(BookNote.book_id==b.id).scalar()
        my_note=next((n for n in notes if user and n.user_id==user.id), None) if user else None
        is_fav=bool(user and Favorite.query.filter_by(user_id=user.id,book_id=b.id).first())
        fav_count=Favorite.query.filter_by(book_id=b.id).count()
        return render_template("book_detail.html",other_copies=other_copies,notes=notes,note_avg=note_avg,my_note=my_note,is_fav=is_fav,fav_count=fav_count,book=b,owner_rating=owner_rating,owner_rating_count=owner_rating_count,
            owner_completed=owner_completed,my_request=my_request,pending_for_book=pending_for_book,related=related[:4])

    @app.route("/books/new",methods=["GET","POST"])
    @login_required
    def add_book():
        memberships=CommunityMember.query.filter_by(user_id=current_user().id).all()
        my_communities=[m.community for m in memberships if m.community.is_active]
        categories=active_category_names()
        def show(): return render_template("add_book.html",communities=my_communities,categories=categories,form=request.form)
        if request.method=="POST":
            cid=request.form.get("community_id",type=int)
            c=db.session.get(Community,cid) if cid else None
            if not c or not c.is_active or not CommunityMember.query.filter_by(user_id=current_user().id,community_id=cid).first():
                flash("বই যুক্ত করতে আগে কমিউনিটির সদস্য হতে হবে।","danger")
                return redirect(url_for("communities"))
            try: data=parse_book_form(request.form,categories)
            except ValueError as e:
                flash(str(e),"danger"); return show()
            try: image=save_image(request.files.get("image"))
            except ValueError as e:
                flash(str(e),"danger"); return show()
            duplicate=find_duplicate(current_user().id,data["title"],data["author"])
            if duplicate:
                flash(f"আপনি এই নাম ও লেখকের বইটি আগেই যুক্ত করেছেন (বই আইডি: {duplicate.id})। একই বই দুইবার যুক্ত করা যায় না — প্রয়োজনে বিদ্যমান বইটি সম্পাদনা করুন। (অন্য সদস্যরা নিজেদের কপি যুক্ত করতে পারবেন।)".translate(_BN_DIGITS), "warning")
                return show()
            b=Book(community_id=cid,owner_id=current_user().id,image_url=image,**data)
            db.session.add(b); db.session.flush()
            if not b.image_url:
                cu=(request.form.get("cover_url") or "").strip()
                if cu.startswith("https://") and len(cu)<=500 and cu.split("/")[2] in COVER_HOSTS: b.image_url=cu
            log_activity(c, "book_added", f"নতুন বই যুক্ত: {b.title}")
            db.session.commit()
            wanted=notify_wishlist_matches(b)
            db.session.commit()
            flash("বই যুক্ত হয়েছে।","success")
            if wanted: flash(f"সুখবর! এই বইটি {wanted}জন সদস্য খুঁজছেন — ‘খুঁজছি’ পাতায় দেখে যোগাযোগ করতে পারেন।".translate(_BN_DIGITS),"info")
            return redirect(url_for("book_detail",book_id=b.id))
        return show()

    @app.route("/books/<int:book_id>/edit",methods=["GET","POST"])
    @login_required
    def edit_book(book_id):
        b=db.get_or_404(Book,book_id)
        user=current_user()
        if b.owner_id!=user.id and user.role!="super_admin": abort(403)
        if b.status in {"blocked", "deleted"} and user.role!="super_admin": abort(403)
        categories=active_category_names()
        if b.category not in categories: categories=categories+[b.category]
        def show(): return render_template("edit_book.html",book=b,categories=categories,form=request.form if request.method=="POST" else None)
        if request.method=="POST":
            active = BookRequest.query.filter(BookRequest.book_id==b.id, BookRequest.status.in_(ACTIVE_REQUEST)).first()
            try: data=parse_book_form(request.form,categories,current_language=b.language)
            except ValueError as e:
                flash(str(e),"danger"); return show()
            if active and data["listing_type"]!=b.listing_type:
                flash("চলমান অনুরোধ থাকলে লেনদেনের ধরন বদলানো যাবে না।","warning"); return show()
            duplicate=find_duplicate(b.owner_id,data["title"],data["author"],exclude_id=b.id)
            if duplicate:
                flash(f"এই মালিকের তালিকায় একই নাম ও লেখকের আরেকটি বই আছে (বই আইডি: {duplicate.id})।".translate(_BN_DIGITS),"warning"); return show()
            new_status=request.form.get("status",b.status)
            if b.status in {"available","hidden"}:
                if new_status not in {"available","hidden"}:
                    flash("বইয়ের স্ট্যাটাস এই ফর্ম থেকে পরিবর্তন করা যাবে না।", "danger"); return show()
                if active and new_status!=b.status:
                    flash("বইটির অনুরোধ বা ধার কার্যক্রম চলমান থাকায় স্ট্যাটাস বদলানো যাবে না।", "warning"); return show()
            else:
                new_status=b.status   # locked: set by a transaction or an admin
            try:
                image=save_image(request.files.get("image"))
            except ValueError as e:
                flash(str(e),"danger"); return show()
            for k,v in data.items(): setattr(b,k,v)
            b.status=new_status
            if image: b.image_url=image
            db.session.commit(); flash("বই আপডেট হয়েছে।","success")
            return redirect(url_for("book_detail",book_id=b.id))
        return show()

    @app.post("/books/<int:book_id>/delete")
    @login_required
    def delete_book(book_id):
        b=db.get_or_404(Book,book_id)
        user=current_user()
        if b.owner_id!=user.id and user.role!="super_admin": abort(403)
        if BookRequest.query.filter(BookRequest.book_id==b.id, BookRequest.status.in_(ACTIVE_REQUEST)).first():
            flash("চলমান অনুরোধ বা ধার থাকায় বইটি এখন মোছা যাবে না।","warning")
            return redirect(url_for("book_detail",book_id=b.id))
        b.status="deleted"      # soft delete keeps request/review history intact
        log_activity(b.community,"book_deleted",f"বই সরানো হয়েছে: {b.title}")
        db.session.commit(); flash("বইটি আপনার তালিকা থেকে সরানো হয়েছে।","success")
        return redirect(url_for("dashboard"))

    # ------------------------------------------------ requests
    @app.post("/books/<int:book_id>/request")
    @login_required
    def request_book(book_id):
        b=db.get_or_404(Book,book_id)
        if b.owner_id==current_user().id or b.status!="available" or not b.community.is_active:
            flash("এই বইয়ের জন্য এখন অনুরোধ পাঠানো যাচ্ছে না।","warning")
            return redirect(url_for("book_detail",book_id=b.id))
        expected={"borrow":"borrow","swap":"swap","sell":"buy","giveaway":"claim"}[b.listing_type]
        if request.form.get("request_type")!=expected: abort(400)
        active = BookRequest.query.filter(BookRequest.book_id==b.id,
            BookRequest.requester_id==current_user().id,
            BookRequest.status.in_(ACTIVE_REQUEST)).first()
        if active:
            flash("এই বইয়ের বিষয়ে আপনার একটি চলমান অনুরোধ রয়েছে।", "info")
        elif BookRequest.query.filter_by(requester_id=current_user().id,status="pending").count() >= 15:
            flash("একসঙ্গে সর্বোচ্চ ১৫টি অপেক্ষমাণ অনুরোধ রাখা যায়। কিছু অনুরোধ বাতিল করুন বা উত্তরের অপেক্ষা করুন।", "warning")
        else:
            due_raw=request.form.get("due_date", "").strip()
            due=None
            if expected=="borrow" and due_raw:
                try: due=date.fromisoformat(due_raw)
                except ValueError: due=None
                if not due or due <= date.today() or due > date.today()+timedelta(days=180):
                    flash("ফেরতের তারিখ আজকের পরবর্তী ১৮০ দিনের মধ্যে দিন।", "danger")
                    return redirect(url_for("book_detail",book_id=b.id))
            if expected!="borrow": due=None
            db.session.add(BookRequest(book_id=b.id,requester_id=current_user().id,request_type=expected,
                note=request.form.get("note","").strip()[:1500],due_date=due))
            notify(b.owner_id,"request",f"নতুন অনুরোধ: {b.title}",f"{current_user().full_name} আপনার বইটির জন্য অনুরোধ পাঠিয়েছেন।",
                   url_for("dashboard"),send_sms=True)
            db.session.commit(); flash("বইয়ের মালিকের কাছে অনুরোধ পাঠানো হয়েছে।", "success")
        return redirect(url_for("dashboard"))

    @app.post("/requests/<int:req_id>/respond")
    @login_required
    def respond(req_id):
        r=db.get_or_404(BookRequest,req_id)
        if r.book.owner_id!=current_user().id and current_user().role!="super_admin": abort(403)
        action=request.form.get("action")
        if action=="cancel":      # owner withdraws an accepted request before the handover starts
            if r.status!="accepted" or r.owner_handover or r.requester_handover:
                flash("এই অনুরোধ এখন আর বাতিল করা যাবে না।","warning")
            else:
                r.status="cancelled"
                if r.book.status=="requested": r.book.status="available"
                notify(r.requester_id,"request",f"অনুরোধ বাতিল: {r.book.title}","বইয়ের মালিক গৃহীত অনুরোধটি বাতিল করেছেন।",url_for("dashboard"))
                db.session.commit(); flash("অনুরোধ বাতিল হয়েছে; বইটি আবার পাওয়া যাচ্ছে।","success")
        elif r.status!="pending": flash("অনুরোধটি আর অপেক্ষমাণ নেই।","warning")
        elif action=="accept":
            changed=Book.query.filter_by(id=r.book_id,status="available").update({"status":"requested"})
            if changed:
                r.status="accepted"
                notify(r.requester_id,"request",f"অনুরোধ গৃহীত: {r.book.title}","এখন বই হস্তান্তরের সময় ও স্থান নিয়ে মালিকের সাথে কথা বলুন।",url_for("dashboard"),send_sms=True)
                for other in BookRequest.query.filter(BookRequest.book_id==r.book_id, BookRequest.id!=r.id, BookRequest.status=="pending").all():
                    notify(other.requester_id,"request",f"অনুরোধ বন্ধ: {r.book.title}","বইটি অন্য সদস্যের অনুরোধে সংরক্ষিত হয়েছে।",url_for("dashboard"),send_email=False)
                BookRequest.query.filter(BookRequest.book_id==r.book_id, BookRequest.id!=r.id,
                    BookRequest.status=="pending").update({"status":"declined"}, synchronize_session=False)
                db.session.commit(); flash("অনুরোধ গ্রহণ হয়েছে। অন্য অপেক্ষমাণ অনুরোধগুলো বন্ধ করা হয়েছে।","success")
            else: db.session.rollback(); flash("বইটি ইতিমধ্যে অন্য অনুরোধে সংরক্ষিত।","warning")
        elif action=="decline":
            r.status="declined"
            notify(r.requester_id,"request",f"অনুরোধ প্রত্যাখ্যাত: {r.book.title}","মালিক এবার অনুরোধটি গ্রহণ করতে পারেননি। অন্য বই খুঁজে দেখুন।",url_for("dashboard"))
            db.session.commit(); flash("অনুরোধ প্রত্যাখ্যান করা হয়েছে।","info")
        return redirect(url_for("dashboard"))

    @app.post("/requests/<int:req_id>/cancel")
    @login_required
    def cancel_request(req_id):
        r=db.get_or_404(BookRequest,req_id)
        if r.requester_id!=current_user().id: abort(403)
        if r.status=="pending":
            r.status="cancelled"
            notify(r.book.owner_id,"request",f"অনুরোধ প্রত্যাহার: {r.book.title}",f"{current_user().full_name} অনুরোধটি বাতিল করেছেন।",url_for("dashboard"),send_email=False)
            db.session.commit(); flash("আপনার অনুরোধ বাতিল হয়েছে।","success")
        elif r.status=="accepted" and not (r.owner_handover or r.requester_handover):
            r.status="cancelled"
            if r.book.status=="requested": r.book.status="available"
            notify(r.book.owner_id,"request",f"অনুরোধ প্রত্যাহার: {r.book.title}",f"{current_user().full_name} গৃহীত অনুরোধটি বাতিল করেছেন; বইটি আবার উপলভ্য।",url_for("dashboard"))
            db.session.commit(); flash("অনুরোধ বাতিল হয়েছে; বইটি আবার সবার জন্য উপলভ্য।","success")
        else:
            flash("এই অনুরোধ এখন আর বাতিল করা যাবে না।","warning")
        return redirect(url_for("dashboard"))

    @app.post("/requests/<int:req_id>/handover")
    @login_required
    def handover(req_id):
        r=db.get_or_404(BookRequest,req_id)
        if r.status!="accepted": abort(400)
        if current_user().id==r.book.owner_id: r.owner_handover=True
        elif current_user().id==r.requester_id: r.requester_handover=True
        else: abort(403)
        other_id = r.requester_id if current_user().id==r.book.owner_id else r.book.owner_id
        if not (r.owner_handover and r.requester_handover):
            notify(other_id,"handover",f"হস্তান্তর নিশ্চিত: {r.book.title}",f"{current_user().full_name} হস্তান্তর নিশ্চিত করেছেন — আপনিও নিশ্চিত করুন।",url_for("dashboard"),send_email=False)
        if r.owner_handover and r.requester_handover:
            if r.request_type=="borrow":
                r.status="borrowed"; r.book.status="borrowed"
                if not r.due_date and r.book.borrow_days:
                    r.due_date=date.today()+timedelta(days=r.book.borrow_days)
            else:
                r.status="completed"
                r.book.status="sold" if r.request_type=="buy" else "given"
            for uid_ in (r.book.owner_id, r.requester_id):
                if r.status=="borrowed":
                    notify(uid_,"handover",f"ধার শুরু: {r.book.title}",("ফেরতের তারিখ: "+r.due_date.strftime("%d-%m-%Y").translate(_BN_DIGITS)) if r.due_date else "ফেরতের তারিখ ঠিক করে নিন।",url_for("dashboard"),send_email=False)
                else:
                    notify(uid_,"handover",f"লেনদেন সম্পন্ন: {r.book.title}","মতামত দিয়ে আপনার অভিজ্ঞতা জানান।",url_for("transaction_review",req_id=r.id),send_email=False)
        db.session.commit(); flash("হস্তান্তর নিশ্চিতকরণ সংরক্ষিত হয়েছে।","success")
        return redirect(url_for("dashboard"))

    @app.post("/requests/<int:req_id>/return")
    @login_required
    def return_book(req_id):
        r=db.get_or_404(BookRequest,req_id)
        if r.status!="borrowed": abort(400)
        if current_user().id==r.book.owner_id: r.owner_return=True
        elif current_user().id==r.requester_id: r.requester_return=True
        else: abort(403)
        other_id = r.requester_id if current_user().id==r.book.owner_id else r.book.owner_id
        if not (r.owner_return and r.requester_return):
            notify(other_id,"handover",f"ফেরত নিশ্চিত: {r.book.title}",f"{current_user().full_name} ফেরত নিশ্চিত করেছেন — আপনিও নিশ্চিত করুন।",url_for("dashboard"),send_email=False)
        if r.owner_return and r.requester_return:
            r.status="completed"; r.book.status="available"
            for uid_ in (r.book.owner_id, r.requester_id):
                notify(uid_,"handover",f"বই ফেরত সম্পন্ন: {r.book.title}","মতামত দিয়ে আপনার অভিজ্ঞতা জানান।",url_for("transaction_review",req_id=r.id),send_email=False)
            for fav in Favorite.query.filter_by(book_id=r.book_id).limit(100).all():
                if fav.user_id not in (r.book.owner_id, r.requester_id):
                    notify(fav.user_id,"favorite",f"প্রিয় বইটি আবার পাওয়া যাচ্ছে: {r.book.title}","",url_for("book_detail",book_id=r.book_id))
        db.session.commit(); flash("ফেরত নিশ্চিতকরণ সংরক্ষিত হয়েছে।","success")
        return redirect(url_for("dashboard"))

    @app.route("/requests/<int:req_id>/review", methods=["GET", "POST"])
    @login_required
    def transaction_review(req_id):
        transaction = db.get_or_404(BookRequest, req_id)
        uid = current_user().id
        if transaction.status != "completed" or uid not in {transaction.book.owner_id, transaction.requester_id}:
            abort(403)
        reviewee_id = transaction.requester_id if uid == transaction.book.owner_id else transaction.book.owner_id
        existing = TransactionReview.query.filter_by(request_id=transaction.id, reviewer_id=uid).first()
        if existing:
            flash("এই লেনদেনের জন্য আপনি ইতিমধ্যে মতামত দিয়েছেন।", "info")
            return redirect(url_for("member_profile", user_id=reviewee_id))
        if request.method == "POST":
            rating = request.form.get("rating", type=int)
            comment = request.form.get("comment", "").strip()
            if rating not in {1, 2, 3, 4, 5} or len(comment) > 1000:
                flash("১ থেকে ৫-এর মধ্যে রেটিং দিন; মন্তব্য সর্বোচ্চ ১০০০ অক্ষরের হবে।", "danger")
            else:
                db.session.add(TransactionReview(request_id=transaction.id, reviewer_id=uid,
                    reviewee_id=reviewee_id, rating=rating, comment=comment or None))
                notify(reviewee_id,"review",f"নতুন মতামত ({rating}/৫)".translate(_BN_DIGITS),comment[:200],url_for("member_profile",user_id=reviewee_id),send_email=False)
                try:
                    db.session.commit()
                    flash("আপনার লেনদেনের মতামত প্রকাশিত হয়েছে।", "success")
                except Exception:
                    db.session.rollback()
                    flash("এই লেনদেনের মতামত আগে জমা হয়েছে অথবা সংরক্ষণ করা যায়নি।", "warning")
                return redirect(url_for("member_profile", user_id=reviewee_id))
        return render_template("review_form.html", transaction=transaction, reviewee=db.session.get(User, reviewee_id))

    @app.get("/dashboard")
    @login_required
    def dashboard():
        uid=current_user().id
        memberships=CommunityMember.query.filter_by(user_id=uid).all()
        my_books=Book.query.filter(Book.owner_id==uid,Book.status!="deleted").order_by(Book.created_at.desc()).all()
        incoming=BookRequest.query.join(Book).filter(Book.owner_id==uid).order_by(BookRequest.created_at.desc()).limit(150).all()
        outgoing=BookRequest.query.filter_by(requester_id=uid).order_by(BookRequest.created_at.desc()).limit(150).all()
        reviewed={x[0] for x in db.session.query(TransactionReview.request_id).filter(TransactionReview.reviewer_id==uid).all()}
        avg, cnt = user_rating(uid)
        stats = dict(
            books=len(my_books),
            pending=sum(1 for r in incoming if r.status=="pending"),
            active=sum(1 for r in incoming+outgoing if r.status in ("accepted","borrowed")),
            done=sum(1 for r in incoming+outgoing if r.status=="completed"),
            rating=avg, rating_count=cnt)
        return render_template("dashboard.html",memberships=memberships,my_books=my_books,incoming=incoming,
                               outgoing=outgoing,stats=stats,reviewed=reviewed)

    # ------------------------------------------------ super admin
    @app.get("/admin")
    @login_required
    @super_admin_required
    def admin():
        uq=request.args.get("uq","").strip()[:80]; bq=request.args.get("bq","").strip()[:80]
        users_q=User.query
        if uq:
            like=f"%{like_escape(uq)}%"
            users_q=users_q.filter(or_(User.full_name.ilike(like,escape="\\"),User.email.ilike(like,escape="\\")))
        books_q=Book.query.filter(Book.status!="deleted")
        if bq:
            like=f"%{like_escape(bq)}%"
            books_q=books_q.filter(or_(Book.title.ilike(like,escape="\\"),Book.author.ilike(like,escape="\\")))
        book_counts, member_counts = community_counts()
        return render_template("admin.html",communities=Community.query.order_by(Community.name).all(),
            users=users_q.order_by(User.created_at.desc()).limit(60).all(),
            user_count=User.query.count(),
            books_count=Book.query.filter(Book.status!="deleted").count(),request_count=BookRequest.query.count(),
            open_reports=ContentReport.query.filter_by(status="open").count(),
            categories=BookCategory.query.order_by(BookCategory.name).all(),
            admin_books=books_q.order_by(Book.created_at.desc()).limit(150).all(),
            book_counts=book_counts, member_counts=member_counts, uq=uq, bq=bq)

    @app.post("/admin/categories")
    @login_required
    @super_admin_required
    def create_category():
        name=request.form.get("name","").strip()[:80]
        if not name:
            flash("ক্যাটাগরির নাম লিখুন।", "danger")
        elif BookCategory.query.filter(db.func.lower(BookCategory.name)==name.lower()).first():
            flash("এই ক্যাটাগরিটি আগে থেকেই আছে।", "warning")
        else:
            db.session.add(BookCategory(name=name)); db.session.commit()
            flash("নতুন ক্যাটাগরি যোগ হয়েছে।", "success")
        return redirect(url_for("admin"))

    @app.post("/admin/categories/<int:category_id>/toggle")
    @login_required
    @super_admin_required
    def toggle_category(category_id):
        category=db.get_or_404(BookCategory,category_id)
        category.is_active=not category.is_active
        db.session.commit()
        flash("ক্যাটাগরির অবস্থা পরিবর্তন হয়েছে।", "success")
        return redirect(url_for("admin"))

    @app.post("/admin/communities/<int:community_id>/toggle")
    @login_required
    @super_admin_required
    def toggle_community(community_id):
        c=db.get_or_404(Community,community_id)
        c.is_active=not c.is_active
        log_activity(c,"community_toggled","কমিউনিটি " + ("সক্রিয় করা হয়েছে" if c.is_active else "নিষ্ক্রিয় করা হয়েছে"))
        db.session.commit()
        flash(f"‘{c.name}’ এখন " + ("সক্রিয়।" if c.is_active else "নিষ্ক্রিয়; সদস্যরা নতুন বই যুক্ত করতে বা কমিউনিটি দেখতে পারবেন না।"), "success")
        return redirect(url_for("admin"))

    @app.post("/admin/books/<int:book_id>/moderate")
    @login_required
    @super_admin_required
    def moderate_book(book_id):
        book=db.get_or_404(Book,book_id)
        action=request.form.get("action")
        if action=="block":
            book.status="blocked"
            flash("বইটি ব্লক করা হয়েছে; সাধারণ সদস্যরা এটি দেখতে বা অনুরোধ করতে পারবেন না।", "success")
        elif action=="unblock":
            if book.status!="blocked":
                flash("বইটি বর্তমানে ব্লক অবস্থায় নেই।", "warning")
                return redirect(url_for("admin"))
            book.status="available"
            flash("বইটি আনব্লক করে আবার প্রকাশ করা হয়েছে।", "success")
        elif action=="delete":
            # Soft delete preserves historical requests, messages and reports.
            book.status="deleted"
            flash("বইটি লাইব্রেরি থেকে সরানো হয়েছে। পুরোনো লেনদেনের রেকর্ড সংরক্ষিত আছে।", "success")
        else:
            abort(400)
        db.session.commit()
        return redirect(request.form.get("back") if safe_next(request.form.get("back")) else url_for("admin"))

    # ------------------------------------------------ bulk upload
    @app.get("/books/bulk-template")
    @login_required
    def bulk_book_template():
        wb=Workbook(); ws=wb.active; ws.title="বইয়ের তালিকা"
        headers=["কমিউনিটি (নাম)","বইয়ের নাম*","লেখক*","প্রকাশক","প্রকাশের বছর","ভাষা","ক্যাটাগরি","অবস্থা (new/like_new/good/fair)","লেনদেন (borrow/swap/sell/giveaway)","মূল্য (বিক্রি হলে)","ধারের দিন","বিবরণ"]
        ws.append(headers)
        for cell in ws[1]:
            cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="198754")
        ws.freeze_panes="A2"; ws.auto_filter.ref="A1:L501"
        for col,width in {"A":24,"B":30,"C":24,"D":22,"E":16,"F":14,"G":24,"H":25,"I":30,"J":18,"K":15,"L":40}.items(): ws.column_dimensions[col].width=width
        cats=active_category_names()
        catws=wb.create_sheet("ক্যাটাগরি তালিকা")
        for value in cats: catws.append([value])
        dv=DataValidation(type="list",formula1="'ক্যাটাগরি তালিকা'!$A$1:$A$%d"%max(1,len(cats)),allow_blank=True); ws.add_data_validation(dv); dv.add("G2:G501")
        dv_cond=DataValidation(type="list",formula1='"new,like_new,good,fair"',allow_blank=True); ws.add_data_validation(dv_cond); dv_cond.add("H2:H501")
        dv_kind=DataValidation(type="list",formula1='"borrow,swap,sell,giveaway"',allow_blank=True); ws.add_data_validation(dv_kind); dv_kind.add("I2:I501")
        help_ws=wb.create_sheet("নির্দেশনা")
        help_rows=[["কলাম","কী লিখবেন"],
            ["বইয়ের নাম*, লেখক*","আবশ্যক।"],
            ["অবস্থা","new = নতুন, like_new = প্রায় নতুন, good = ভালো, fair = মোটামুটি (বাংলা নামও চলবে)। ফাঁকা রাখলে ‘ভালো’।"],
            ["লেনদেন","borrow = ধার, swap = বিনিময়, sell = বিক্রি, giveaway = উপহার (বাংলা নামও চলবে)। ফাঁকা রাখলে ‘ধার’।"],
            ["মূল্য","শুধু ‘sell/বিক্রি’ হলে আবশ্যক (টাকায়)।"],
            ["ধারের দিন","শুধু ধারের জন্য, ১–১৮০।"],
            ["ক্যাটাগরি","‘ক্যাটাগরি তালিকা’ শিট থেকে বেছে নিন। ফাঁকা রাখলে ‘অন্যান্য’।"],
            ["কমিউনিটি (নাম)","এই কলাম উপেক্ষা করা হয়; আপলোডের সময় কমিউনিটি নির্বাচন করবেন।"],
            ["সীমা","একবারে সর্বোচ্চ ৫০০টি বই; একটি সারিতেও ভুল থাকলে কোনো বই যোগ হবে না।"]]
        for row in help_rows: help_ws.append(row)
        help_ws.column_dimensions["A"].width=26; help_ws.column_dimensions["B"].width=95
        for cell in help_ws[1]: cell.font=Font(bold=True)
        for row in help_ws.iter_rows(min_row=2):
            for cell in row: cell.alignment=Alignment(wrap_text=True,vertical="top")
        out=BytesIO(); wb.save(out); out.seek(0)
        return send_file(out,as_attachment=True,download_name="Boibondhu_Bulk_Book_Template.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    @app.route("/books/bulk-upload",methods=["GET","POST"])
    @login_required
    def bulk_book_upload():
        memberships=CommunityMember.query.filter_by(user_id=current_user().id).all()
        allowed={m.community_id for m in memberships if m.community.is_active}
        if request.method=="GET": return render_template("bulk_upload.html",communities=[m.community for m in memberships if m.community.is_active])
        cid=request.form.get("community_id",type=int)
        if cid not in allowed: abort(403)
        file=request.files.get("file")
        if not file or not file.filename.lower().endswith(".xlsx"):
            flash("Excel .xlsx ফাইল নির্বাচন করুন।", "danger"); return redirect(url_for("bulk_book_upload"))
        cond_rev={v:k for k,v in CONDITIONS.items()}; kind_rev={v:k for k,v in KINDS.items()}
        try:
            wb=load_workbook(file,read_only=True,data_only=True)
            ws=wb["বইয়ের তালিকা"] if "বইয়ের তালিকা" in wb.sheetnames else wb.active
            rows=[]
            for line,row in enumerate(ws.iter_rows(min_row=2,max_row=3002,values_only=True),start=2):
                if any(v not in (None,"") for v in list(row)[:12]):
                    rows.append((line,row))
                    if len(rows)>500: raise ValueError("একবারে সর্বোচ্চ ৫০০টি বই আপলোড করা যাবে।")
            wb.close()
            valid=[]; errors=[]; seen=set()
            category_names={x.name for x in BookCategory.query.filter_by(is_active=True).all()} or set(DEFAULT_CATEGORIES)
            existing_pairs={(t.strip().casefold(), a.strip().casefold()) for t,a in
                db.session.query(Book.title,Book.author).filter(Book.owner_id==current_user().id,Book.status!="deleted").all()}
            for line,row in rows:
                vals=list(row)+[None]*12; community_name,title,author,publisher,year,language,category,condition,kind,price,days,description=vals[:12]
                title=str(title or "").strip(); author=str(author or "").strip(); category=str(category or "").strip() or "অন্যান্য"
                condition=str(condition or "").strip() or "good"; kind=str(kind or "").strip() or "borrow"
                condition=cond_rev.get(condition,condition.lower()); kind=kind_rev.get(kind,kind.lower())
                language=(str(language or "").strip() or "বাংলা")[:50]
                if not title or not author: errors.append(f"সারি {line}: বইয়ের নাম ও লেখক আবশ্যক।"); continue
                if len(title)>255 or len(author)>200: errors.append(f"সারি {line}: বইয়ের নাম/লেখক বেশি বড়।"); continue
                if condition not in CONDITIONS or kind not in KINDS: errors.append(f"সারি {line}: অবস্থা বা লেনদেনের ধরন ভুল।"); continue
                if category not in category_names: errors.append(f"সারি {line}: অজানা ক্যাটাগরি—আগে অ্যাডমিন থেকে যোগ করুন।"); continue
                try:
                    y=int(float(year)) if year not in (None,"") else None
                    if y is not None and not 1000<=y<=2100: raise ValueError()
                    pr=Decimal(str(price)) if price not in (None,"") else None
                    if kind=="sell" and (pr is None or not pr.is_finite() or pr<0 or pr>Decimal("99999999.99")): raise ValueError()
                    if kind!="sell": pr=None
                    bd=int(float(days)) if days not in (None,"") else None
                    if kind=="borrow" and bd is not None and not 1<=bd<=180: raise ValueError()
                    if kind!="borrow": bd=None
                except Exception: errors.append(f"সারি {line}: বছর, মূল্য বা ধারের দিনের মান সঠিক নয়।"); continue
                key=(title.casefold(),author.casefold())
                if key in seen: errors.append(f"সারি {line}: একই ফাইলে বইটি একাধিকবার আছে।"); continue
                if key in existing_pairs: errors.append(f"সারি {line}: আপনার তালিকায় একই নাম ও লেখকের বই আগে থেকেই আছে। ডুপ্লিকেট যোগ করা হয়নি।"); continue
                seen.add(key)
                valid.append(dict(title=title,author=author,publisher=(str(publisher).strip()[:150] or None) if publisher else None,edition_year=y,language=language,category=category,condition=condition,listing_type=kind,price=pr,borrow_days=bd,description=str(description or "").strip()[:3000]))
            if errors:
                for msg in errors[:20]: flash(msg,"danger")
                if len(errors)>20: flash(f"আরও {len(errors)-20}টি ত্রুটি আছে।".translate(_BN_DIGITS), "danger")
                flash(f"কোনো বই যোগ করা হয়নি। বৈধ সারি: {len(valid)}, ভুল সারি: {len(errors)}। Excel সংশোধন করে আবার আপলোড করুন।".translate(_BN_DIGITS), "warning")
                return redirect(url_for("bulk_book_upload"))
            if not valid: flash("Excel ফাইলে কোনো বই পাওয়া যায়নি।", "warning"); return redirect(url_for("bulk_book_upload"))
            community=db.get_or_404(Community,cid)
            new_books=[Book(community_id=cid,owner_id=current_user().id,**data) for data in valid]
            db.session.add_all(new_books); db.session.flush()
            log_activity(community,"books_bulk_added",f"Excel থেকে {len(valid)}টি বই যুক্ত")
            for nb in new_books[:100]: notify_wishlist_matches(nb)
            db.session.commit(); flash(f"সফলভাবে {len(valid)}টি বই যুক্ত হয়েছে।".translate(_BN_DIGITS), "success")
            return redirect(url_for("dashboard"))
        except ValueError as e: db.session.rollback(); flash(str(e),"danger")
        except Exception: db.session.rollback(); current_app.logger.exception("Bulk book upload failed"); flash("Excel ফাইল পড়া যায়নি। টেমপ্লেট ব্যবহার করে আবার চেষ্টা করুন।", "danger")
        return redirect(url_for("bulk_book_upload"))

    @app.post("/admin/communities")
    @login_required
    @super_admin_required
    def create_community():
        name=request.form.get("name","").strip(); area=request.form.get("area","").strip()
        if not name or not area:
            flash("কমিউনিটির নাম ও এলাকা দিন।","danger"); return redirect(url_for("admin"))
        if len(name)>150 or len(area)>150:
            flash("কমিউনিটির নাম ও এলাকা ১৫০ অক্ষরের মধ্যে দিন।","danger"); return redirect(url_for("admin"))
        slug=slugify(name)
        if Community.query.filter_by(slug=slug).first(): slug += "-"+uuid.uuid4().hex[:5]
        c=Community(name=name,slug=slug,area=area,description=request.form.get("description","").strip()[:1000])
        db.session.add(c); db.session.flush()
        db.session.add(CommunityMember(user_id=current_user().id,community_id=c.id,role="community_admin"))
        db.session.flush(); log_activity(c, "community_created", "কমিউনিটি তৈরি করা হয়েছে")
        db.session.commit(); flash("কমিউনিটি তৈরি হয়েছে।","success")
        return redirect(url_for("admin"))

    # ------------------------------------------------ wishlist
    @app.get("/wishlist")
    def wishlist():
        q=request.args.get("q","").strip()[:120]
        mine=bool(request.args.get("mine")) and bool(current_user())
        query=Wishlist.query.filter_by(is_active=True)
        if mine: query=query.filter(Wishlist.user_id==current_user().id)
        if q:
            like=f"%{like_escape(q)}%"
            query=query.filter(or_(Wishlist.title.ilike(like,escape="\\"),Wishlist.author.ilike(like,escape="\\")))
        items=query.order_by(Wishlist.created_at.desc()).limit(200).all()
        return render_template("wishlist.html",items=items,q=q,mine=mine)

    @app.route("/wishlist/new", methods=["GET","POST"])
    @login_required
    def wishlist_new():
        memberships=CommunityMember.query.filter_by(user_id=current_user().id).all()
        form = request.form if request.method=="POST" else {}
        if request.method=="POST":
            title=request.form.get("title","").strip(); author=request.form.get("author","").strip()
            cid=request.form.get("community_id",type=int)
            active_wishes = Wishlist.query.filter_by(user_id=current_user().id, is_active=True).count()
            if not title or len(title)>255 or len(author)>200:
                flash("বইয়ের নাম দিন; লেখকের নাম ২০০ অক্ষরের মধ্যে রাখুন।","danger")
            elif active_wishes >= 10:
                flash("একসঙ্গে সর্বোচ্চ ১০টি সক্রিয় বই-খোঁজার পোস্ট রাখতে পারবেন।", "warning")
            elif cid and not CommunityMember.query.filter_by(user_id=current_user().id,community_id=cid).first():
                abort(403)
            else:
                db.session.add(Wishlist(user_id=current_user().id,community_id=cid or None,title=title,author=author or None,note=request.form.get("note","").strip()[:1200]))
                db.session.commit(); flash("আপনার বই খোঁজার পোস্ট প্রকাশিত হয়েছে।","success")
                found=Book.query.join(Community).filter(Book.status=="available",Community.is_active.is_(True),
                    Book.title.ilike(f"%{like_escape(title)}%",escape="\\")).count()
                if found: flash(f"ভালো খবর: এই নামে এখনই {found}টি বই পাওয়া যাচ্ছে — ‘বই খুঁজুন’ পাতায় দেখুন।".translate(_BN_DIGITS),"info")
                return redirect(url_for("wishlist"))
        return render_template("wishlist_new.html",memberships=memberships,form=form)

    @app.post("/wishlist/<int:item_id>/close")
    @login_required
    def wishlist_close(item_id):
        item=db.get_or_404(Wishlist,item_id)
        if item.user_id!=current_user().id and current_user().role!="super_admin": abort(403)
        item.is_active=False; db.session.commit(); flash("পোস্টটি বন্ধ করা হয়েছে।","success")
        return redirect(url_for("wishlist"))

    # ------------------------------------------------ messages (conversation threads)
    @app.get("/messages")
    @login_required
    def messages():
        uid = current_user().id
        rows = DirectMessage.query.filter(or_(DirectMessage.sender_id==uid, DirectMessage.recipient_id==uid)).order_by(DirectMessage.created_at.desc()).limit(500).all()
        read_ids = {x[0] for x in db.session.query(MessageRead.message_id).filter(
            MessageRead.message_id.in_([m.id for m in rows] or [0])).all()}
        convos = {}
        for m in rows:                       # newest first, so the first message seen is the latest
            other = m.recipient if m.sender_id == uid else m.sender
            c = convos.setdefault(other.id, {"user": other, "last": m, "unread": 0})
            if m.recipient_id == uid and m.id not in read_ids:
                c["unread"] += 1
        return render_template("messages.html", conversations=list(convos.values()))

    @app.get("/messages/<int:other_id>")
    @login_required
    def message_thread(other_id):
        uid = current_user().id
        other = db.get_or_404(User, other_id)
        if other.id == uid:
            return redirect(url_for("messages"))
        rows = DirectMessage.query.filter(or_(
            and_(DirectMessage.sender_id==uid, DirectMessage.recipient_id==other.id),
            and_(DirectMessage.sender_id==other.id, DirectMessage.recipient_id==uid))
        ).order_by(DirectMessage.created_at.desc()).limit(300).all()
        rows.reverse()
        ids = [m.id for m in rows] or [0]
        read_ids = {x[0] for x in db.session.query(MessageRead.message_id).filter(MessageRead.message_id.in_(ids)).all()}
        fresh = [m for m in rows if m.recipient_id == uid and m.id not in read_ids]
        if fresh:
            try:
                for m in fresh: db.session.add(MessageRead(message_id=m.id, reader_id=uid))
                db.session.commit()
            except Exception:
                db.session.rollback()
        ctx_book = None
        book_id = request.args.get("book", type=int)
        if book_id:
            candidate = db.session.get(Book, book_id)
            if candidate and candidate.owner_id == other.id and candidate.status not in NON_PUBLIC_STATUS:
                ctx_book = candidate
        return render_template("thread.html", other=other, messages=rows, read_ids=read_ids,
                               draft=request.args.get("draft", "")[:300], ctx_book=ctx_book)

    @app.post("/messages/send")
    @login_required
    def message_send():
        recipient_id=request.form.get("recipient_id",type=int)
        body=request.form.get("body","").strip()
        book_id=request.form.get("book_id",type=int)
        recipient=db.session.get(User,recipient_id) if recipient_id else None
        book=db.session.get(Book,book_id) if book_id else None
        recent_count = DirectMessage.query.filter(
            DirectMessage.sender_id == current_user().id,
            DirectMessage.created_at >= utcnow() - timedelta(hours=1)
        ).count()
        back_to_book = request.form.get("back") == "book" and book is not None
        if not recipient or recipient.id==current_user().id or not body or len(body)>2000:
            flash("বার্তা পাঠানো যায়নি। প্রাপকের তথ্য ও বার্তা যাচাই করুন।","danger")
        elif recent_count >= 30:
            flash("এক ঘণ্টায় সর্বোচ্চ ৩০টি বার্তা পাঠানো যাবে। পরে আবার চেষ্টা করুন।", "warning")
        elif book_id and (not book or recipient.id!=book.owner_id):
            abort(400)
        else:
            db.session.add(DirectMessage(sender_id=current_user().id,recipient_id=recipient.id,book_id=book.id if book else None,body=body))
            notify(recipient.id,"message",f"নতুন বার্তা: {current_user().full_name}",body[:160],url_for("message_thread",other_id=current_user().id),dedupe=True)
            db.session.commit(); flash("বার্তা পাঠানো হয়েছে।","success")
        if back_to_book: return redirect(url_for("book_detail", book_id=book.id))
        if recipient and recipient.id != current_user().id: return redirect(url_for("message_thread", other_id=recipient.id))
        return redirect(url_for("messages"))

    @app.post("/reports/book/<int:book_id>")
    @login_required
    def report_book(book_id):
        book=db.get_or_404(Book,book_id)
        if book.owner_id==current_user().id:
            flash("নিজের বইয়ের বিরুদ্ধে অভিযোগ করা যাবে না।","warning")
        else:
            reason=request.form.get("reason","").strip()
            if reason not in REPORT_REASONS: abort(400)
            open_reports = ContentReport.query.filter_by(reporter_id=current_user().id, status="open").count()
            duplicate=ContentReport.query.filter_by(reporter_id=current_user().id,book_id=book.id,status="open").first()
            if duplicate:
                flash("এই বই সম্পর্কে আপনার একটি অভিযোগ ইতিমধ্যে খোলা আছে।","info")
            elif open_reports >= 5:
                flash("একসঙ্গে সর্বোচ্চ ৫টি খোলা অভিযোগ রাখতে পারবেন।", "warning")
            else:
                db.session.add(ContentReport(reporter_id=current_user().id,community_id=book.community_id,book_id=book.id,reason=reason,details=request.form.get("details","").strip()[:1200]))
                for adm in CommunityMember.query.filter_by(community_id=book.community_id,role="community_admin").all():
                    notify(adm.user_id,"report",f"নতুন অভিযোগ: {book.title}",f"কারণ: {reason}",url_for("community_manage",slug=book.community.slug))
                db.session.commit(); flash("অভিযোগটি কমিউনিটি অ্যাডমিনের কাছে পাঠানো হয়েছে।","success")
        return redirect(url_for("book_detail",book_id=book.id))

    # ------------------------------------------------ community admin
    @app.route("/community/<slug>/manage", methods=["GET","POST"])
    @login_required
    @community_admin_required
    def community_manage(slug):
        community=Community.query.filter_by(slug=slug).first_or_404()
        if request.method=="POST":
            action=request.form.get("action")
            if action in {"make_admin","make_member","remove_member"}:
                membership=CommunityMember.query.filter_by(id=request.form.get("membership_id",type=int),community_id=community.id).first_or_404()
                if membership.user_id==current_user().id and current_user().role!="super_admin":
                    flash("নিজের প্রশাসনিক ভূমিকা এখান থেকে পরিবর্তন করা যাবে না।","warning")
                elif action=="remove_member":
                    if membership.role == "community_admin" and CommunityMember.query.filter_by(community_id=community.id, role="community_admin").count() <= 1:
                        flash("কমিউনিটির শেষ অ্যাডমিনকে সরানো যাবে না। আগে অন্য একজনকে অ্যাডমিন করুন।", "warning")
                    elif Book.query.filter(Book.community_id==community.id,Book.owner_id==membership.user_id,Book.status!="deleted").first():
                        flash("এই সদস্যের বই কমিউনিটিতে থাকায় তাকে এখন সরানো যাবে না।","warning")
                    else:
                        removed_name = membership.user.full_name
                        db.session.delete(membership); log_activity(community, "member_removed", f"সদস্য অপসারণ: {removed_name}")
                        db.session.commit(); flash("সদস্যকে কমিউনিটি থেকে সরানো হয়েছে।","success")
                else:
                    if action == "make_member" and membership.role == "community_admin" and CommunityMember.query.filter_by(community_id=community.id, role="community_admin").count() <= 1:
                        flash("কমিউনিটির শেষ অ্যাডমিনকে সাধারণ সদস্য করা যাবে না।", "warning")
                    else:
                        membership.role="community_admin" if action=="make_admin" else "member"
                        log_activity(community, "role_changed", f"{membership.user.full_name}-এর ভূমিকা পরিবর্তন: {membership.role}")
                        db.session.commit(); flash("সদস্যের ভূমিকা আপডেট হয়েছে।","success")
            elif action in {"hide_book","show_book"}:
                book=Book.query.filter_by(id=request.form.get("book_id",type=int),community_id=community.id).first_or_404()
                if book.status in {"borrowed","sold","given","requested","blocked","deleted"}:
                    flash("এই বইটি এখন মডারেট করা যাবে না।","warning")
                elif action=="hide_book" and book.status=="available":
                    book.status="mod_hidden"      # owners cannot undo an admin hide
                    log_activity(community, "book_moderated", f"বই লুকানো হয়েছে: {book.title}")
                    db.session.commit(); flash("বইটি লুকানো হয়েছে।","success")
                elif action=="show_book" and book.status=="mod_hidden":
                    book.status="available"
                    log_activity(community, "book_moderated", f"বই আবার প্রকাশ: {book.title}")
                    db.session.commit(); flash("বইটি আবার প্রকাশ করা হয়েছে।","success")
                else:
                    flash("বইয়ের বর্তমান অবস্থায় এই কাজ প্রযোজ্য নয়।","warning")
            elif action in {"resolve_report","dismiss_report"}:
                report=ContentReport.query.filter_by(id=request.form.get("report_id",type=int),community_id=community.id).first_or_404()
                report.status="resolved" if action=="resolve_report" else "dismissed"
                report.resolution_note=request.form.get("resolution_note","").strip()[:500]
                log_activity(community, "report_reviewed", f"অভিযোগ #{report.id} {REPORT_STATUS[report.status]}")
                db.session.commit(); flash("অভিযোগের অবস্থা আপডেট হয়েছে।","success")
            return redirect(url_for("community_manage",slug=slug))
        members=CommunityMember.query.filter_by(community_id=community.id).join(User).order_by(CommunityMember.joined_at.desc()).all()
        books=Book.query.filter(Book.community_id==community.id,Book.status!="deleted").order_by(Book.created_at.desc()).all()
        reports=ContentReport.query.filter_by(community_id=community.id).order_by(ContentReport.created_at.desc()).limit(100).all()
        activities=ActivityLog.query.filter_by(community_id=community.id).order_by(ActivityLog.created_at.desc()).limit(100).all()
        announcements=Announcement.query.filter_by(community_id=community.id).order_by(Announcement.created_at.desc()).limit(50).all()
        return render_template("community_manage.html",announcements=announcements,community=community,members=members,books=books,reports=reports,activities=activities)

    # ------------------------------------------------ CLI
    @app.cli.command("init-db")
    def init_db():
        db.create_all()
        for name in DEFAULT_CATEGORIES:
            if not BookCategory.query.filter_by(name=name).first(): db.session.add(BookCategory(name=name))
        db.session.commit()
        print("Database tables created and default categories ensured.")

    @app.cli.command("create-admin")
    def create_admin():
        db.create_all()
        email=os.getenv("ADMIN_EMAIL","").lower()
        password=os.getenv("ADMIN_PASSWORD","")
        if not email or not password: raise SystemExit("Set ADMIN_EMAIL and ADMIN_PASSWORD in .env")
        if User.query.filter_by(email=email).first():
            print("Admin already exists."); return
        u=User(full_name=os.getenv("ADMIN_NAME","Boibondhu Super Admin"),email=email,
               password_hash=generate_password_hash(password),role="super_admin")
        db.session.add(u); db.session.commit()
        print("Super admin created.")

    from extras import init_extras        # v1.8 features (routes, PWA, backup, reminders, language)
    init_extras(app, globals())
    return app

app=create_app()
if __name__=="__main__":
    app.run(host="0.0.0.0",port=int(os.getenv("PORT","5000")),debug=False)

"""বইবন্ধু v1.8 — অতিরিক্ত ফিচার: পাসওয়ার্ড রিসেট, ইমেইল যাচাই, নোটিফিকেশন, ফেভারিট, পর্যালোচনা,
ঘোষণা, ISBN খোঁজ, PWA, দ্বিভাষিক সাইট, ব্যাকআপ ও ডিউ-ডেট রিমাইন্ডার।

app.py থেকে `init_extras(app, globals())` দিয়ে লোড হয় (circular import এড়াতে app.py-এর নামগুলো ns থেকে নেওয়া হয়)।
"""
import os, re, time, json, shutil, sqlite3, subprocess, threading
from pathlib import Path
from datetime import date, datetime, timedelta

import requests
from flask import (render_template, request, redirect, url_for, flash, session, abort, current_app,
                   jsonify, make_response, send_from_directory, g)
from werkzeug.security import generate_password_hash, check_password_hash


def init_extras(app, ns):
    db = ns["db"]; csrf = ns["csrf"]
    User = ns["User"]; Book = ns["Book"]; BookRequest = ns["BookRequest"]; Community = ns["Community"]
    CommunityMember = ns["CommunityMember"]
    UserPrefs = ns["UserPrefs"]; Notification = ns["Notification"]; Favorite = ns["Favorite"]
    Announcement = ns["Announcement"]; BookNote = ns["BookNote"]; ReminderLog = ns["ReminderLog"]
    login_required = ns["login_required"]; super_admin_required = ns["super_admin_required"]
    community_admin_required = ns["community_admin_required"]
    current_user = ns["current_user"]; notify = ns["notify"]; flush_outbox = ns["flush_outbox"]
    utcnow = ns["utcnow"]; safe_next = ns["safe_next"]; log_activity = ns["log_activity"]
    MIN_PASSWORD = ns["MIN_PASSWORD"]; _BN_DIGITS = ns["_BN_DIGITS"]
    env_bool = ns["env_bool"]; mail_configured = ns["mail_configured"]; abs_url = ns["abs_url"]
    make_reset_token = ns["make_reset_token"]; read_reset_token = ns["read_reset_token"]
    read_verify_token = ns["read_verify_token"]; send_verification_email = ns["send_verification_email"]
    _deliver_async = ns["_deliver_async"]; rate_limited = ns["rate_limited"]
    get_prefs = ns["get_prefs"]; is_verified = ns["is_verified"]; COVER_HOSTS = ns["COVER_HOSTS"]
    like_escape = ns["like_escape"]
    BookCategory = ns["BookCategory"]; DEFAULT_CATEGORIES = ns["DEFAULT_CATEGORIES"]
    root = Path(app.root_path)

    def local_url(target, default="/"):
        """Same-site redirect target only (accepts absolute URLs on our own host, e.g. Referer)."""
        from urllib.parse import urlparse
        if not target: return default
        u = urlparse(target)
        if u.netloc and u.netloc != request.host: return default
        path = u.path + (("?" + u.query) if u.query else "")
        return path if path.startswith("/") and not path.startswith("//") and "\\" not in path else default

    # ------------------------------------------------------------------ tables / one-time backfill
    def bootstrap():
        """For hosts without a shell (e.g. Render free): seed categories and create the first super admin
        from ADMIN_EMAIL / ADMIN_PASSWORD when no super admin exists yet. Safe to run on every start."""
        if BookCategory.query.count() == 0:
            for n in DEFAULT_CATEGORIES: db.session.add(BookCategory(name=n))
            db.session.commit()
        email = os.getenv("ADMIN_EMAIL", "").strip().lower(); pw = os.getenv("ADMIN_PASSWORD", "")
        if email and pw and not User.query.filter_by(role="super_admin").first() and not User.query.filter_by(email=email).first():
            if len(pw) < MIN_PASSWORD:
                app.logger.warning("ADMIN_PASSWORD অন্তত %s অক্ষরের হতে হবে; অ্যাডমিন তৈরি হয়নি।", MIN_PASSWORD); return
            u = User(full_name=os.getenv("ADMIN_NAME", "Boibondhu Super Admin"), email=email,
                     password_hash=generate_password_hash(pw), role="super_admin")
            db.session.add(u); db.session.flush(); db.session.add(UserPrefs(user_id=u.id, email_verified=True))
            db.session.commit(); app.logger.info("প্রথম সুপার অ্যাডমিন তৈরি হয়েছে: %s", email)

    def ensure_tables():
        """Adds the new v1.8 tables (never alters old ones). Existing members are marked verified once."""
        db.create_all()
        bootstrap()
        if UserPrefs.query.count() == 0 and User.query.count() > 0:
            for u in User.query.all():
                db.session.add(UserPrefs(user_id=u.id, email_verified=True))
            db.session.commit()
            app.logger.info("v1.8: বিদ্যমান সদস্যদের ইমেইল 'যাচাইকৃত' ধরা হয়েছে।")

    with app.app_context():
        try:
            ensure_tables()
        except Exception:
            db.session.rollback()
            app.logger.exception("ডাটাবেস প্রস্তুত করা যায়নি — DATABASE_URL পরীক্ষা করুন, তারপর `flask --app app init-db` চালান।")
    app.extensions["boibondhu_ensure_tables"] = ensure_tables

    # ------------------------------------------------------------------ gating & maintenance
    GATED = {"add_book", "bulk_book_upload", "request_book", "create_community", "wishlist_new"}
    state = {"last": 0.0, "running": False}

    @app.before_request
    def extras_before():
        ep = request.endpoint or ""
        if request.method == "POST" and ep in GATED and env_bool("REQUIRE_EMAIL_VERIFICATION"):
            u = current_user()
            if u and not is_verified(u):
                flash("এই কাজের আগে ইমেইল যাচাই করুন। আপনার ইনবক্স দেখুন বা নিচের বাটনে নতুন লিংক চান।", "warning")
                return redirect(url_for("verify_notice"))
        if "lang" not in session and session.get("user_id"):
            p_ = UserPrefs.query.filter_by(user_id=session["user_id"]).first()
            if p_ and p_.lang == "en": session["lang"] = "en"
        # lazy hourly maintenance (reminders + backup) so small deployments need no cron job
        if env_bool("MAINTENANCE", True) and not app.testing and ep not in {"static", "healthz"}:
            now = time.time()
            if now - state["last"] > 3600 and not state["running"]:
                state["last"] = now; state["running"] = True
                threading.Thread(target=run_maintenance, daemon=True).start()

    def run_maintenance():
        try:
            with app.app_context():
                send_due_reminders()
                if env_bool("BACKUP_AUTO", True):
                    auto_backup()
        except Exception:
            app.logger.exception("রক্ষণাবেক্ষণ কাজ ব্যর্থ")
        finally:
            state["running"] = False

    # ------------------------------------------------------------------ due-date reminders
    def send_due_reminders():
        """3 days before, on the due date, and every 3 days when overdue. Each is sent once (ReminderLog)."""
        today = date.today(); sent = 0
        rows = BookRequest.query.filter(BookRequest.status == "borrowed", BookRequest.due_date.isnot(None)).all()
        for r in rows:
            left = (r.due_date - today).days
            if left == 3: kind = "due3"
            elif left == 0: kind = "due0"
            elif left < 0: kind = f"over{(-left) // 3}"
            else: continue
            if ReminderLog.query.filter_by(request_id=r.id, kind=kind).first(): continue
            ds = r.due_date.strftime("%d-%m-%Y").translate(_BN_DIGITS)
            link = "/dashboard"
            if kind == "due3":
                notify(r.requester_id, "reminder", f"৩ দিন পর ফেরত দিতে হবে: {r.book.title}", f"ফেরতের তারিখ {ds}।", link, send_sms=True)
            elif kind == "due0":
                notify(r.requester_id, "reminder", f"আজ ফেরতের তারিখ: {r.book.title}", "বইটি মালিকের কাছে ফিরিয়ে দিন।", link, send_sms=True)
                notify(r.book.owner_id, "reminder", f"আজ বই ফেরত আসার কথা: {r.book.title}", f"{r.requester.full_name}-এর ফেরতের তারিখ আজ।", link, send_email=False)
            else:
                days = (-left); dn = str(days).translate(_BN_DIGITS)
                notify(r.requester_id, "reminder", f"ফেরতের তারিখ পেরিয়ে গেছে: {r.book.title}", f"{dn} দিন দেরি হয়েছে। দয়া করে দ্রুত ফেরত দিন।", link, send_sms=True)
                if kind == "over0" or kind == "over1":
                    notify(r.book.owner_id, "reminder", f"বই ফেরতে দেরি: {r.book.title}", f"{r.requester.full_name}-এর {dn} দিন দেরি হয়েছে।", link, send_email=False)
            db.session.add(ReminderLog(request_id=r.id, kind=kind)); sent += 1
        db.session.commit()
        flush_outbox(app)      # needs `g`; CLI and the maintenance thread both run inside an app context
        return sent

    # ------------------------------------------------------------------ backups
    def backup_dir():
        d = Path(os.getenv("BACKUP_DIR") or (root / "backups")); d.mkdir(parents=True, exist_ok=True); return d

    def backup_database():
        """SQLite: consistent online copy. PostgreSQL: pg_dump (must be installed). Returns the file path."""
        url = current_app.config["SQLALCHEMY_DATABASE_URI"]
        stamp = utcnow().strftime("%Y%m%d-%H%M%S")
        if url.startswith("sqlite"):
            path = db.engine.url.database
            if not path or path == ":memory:": raise RuntimeError("মেমরি-ডাটাবেস ব্যাকআপ করা যায় না")
            if not os.path.isabs(path):
                inst = Path(current_app.instance_path) / path
                path = str(inst if inst.exists() else root / path)
            out = backup_dir() / f"boibondhu-{stamp}.db"
            src = sqlite3.connect(path); dst = sqlite3.connect(out)
            try: src.backup(dst)
            finally: dst.close(); src.close()
        else:
            if not shutil.which("pg_dump"): raise RuntimeError("pg_dump পাওয়া যায়নি; PostgreSQL client tools ইনস্টল করুন")
            out = backup_dir() / f"boibondhu-{stamp}.sql"
            pg_url = url.replace("postgresql+psycopg://", "postgresql://", 1)
            subprocess.run(["pg_dump", "--no-owner", "-f", str(out), pg_url], check=True, timeout=600)
        keep = int(os.getenv("BACKUP_KEEP", "14"))
        files = sorted(backup_dir().glob("boibondhu-*"), key=lambda p: p.stat().st_mtime, reverse=True)
        for old in files[keep:]:
            try: old.unlink()
            except OSError: pass
        return out

    def auto_backup():
        """At most one automatic backup per ~24 hours."""
        files = sorted(backup_dir().glob("boibondhu-*"), key=lambda p: p.stat().st_mtime, reverse=True)
        if files and time.time() - files[0].stat().st_mtime < 23 * 3600: return None
        out = backup_database(); app.logger.info("স্বয়ংক্রিয় ব্যাকআপ: %s", out); return out

    @app.post("/admin/backup")
    @super_admin_required
    def admin_backup():
        try:
            out = backup_database()
            flash(f"ব্যাকআপ তৈরি হয়েছে: {out.name} (সার্ভারের backups ফোল্ডারে)।", "success")
        except Exception as e:
            app.logger.exception("backup failed"); flash(f"ব্যাকআপ ব্যর্থ: {e}", "danger")
        return redirect(url_for("admin"))

    @app.cli.command("backup-db")
    def cli_backup():
        print("Backup:", backup_database())

    @app.cli.command("send-reminders")
    def cli_reminders():
        print("Reminders sent:", send_due_reminders())

    @app.cli.command("ensure-tables")
    def cli_tables():
        ensure_tables(); print("OK")

    # ------------------------------------------------------------------ password reset
    @app.route("/forgot", methods=["GET", "POST"])
    def forgot_password():
        if request.method == "POST":
            email = request.form.get("email", "").strip().lower()[:180]
            ip = request.remote_addr or "?"
            if rate_limited(("forgot-ip", ip), 8, 3600) or rate_limited(("forgot-mail", email), 3, 3600):
                flash("অনেকবার চেষ্টা হয়েছে। এক ঘণ্টা পরে আবার চেষ্টা করুন।", "warning")
                return redirect(url_for("forgot_password"))
            u = User.query.filter_by(email=email).first() if "@" in email else None
            if u:
                link = abs_url(url_for("reset_password", token=make_reset_token(u)))
                _deliver_async(app, [("mail", (u.email, "বইবন্ধু: পাসওয়ার্ড রিসেট",
                    f"আসসালামু আলাইকুম {u.full_name},\n\nপাসওয়ার্ড রিসেট করতে নিচের লিংকে যান (১ ঘণ্টা পর্যন্ত কার্যকর):\n{link}\n\nআপনি অনুরোধ না করে থাকলে এই মেইল উপেক্ষা করুন — আপনার পাসওয়ার্ড বদলাবে না।\n\n— বইবন্ধু"))])
            # same answer whether or not the account exists (no account enumeration)
            flash("ইমেইলটি নিবন্ধিত থাকলে পাসওয়ার্ড রিসেটের লিংক পাঠানো হয়েছে। ইনবক্স ও স্প্যাম ফোল্ডার দেখুন।", "info")
            return redirect(url_for("forgot_password"))
        return render_template("forgot.html")

    @app.route("/reset/<token>", methods=["GET", "POST"])
    def reset_password(token):
        from itsdangerous import BadData
        try:
            data = read_reset_token(token)
            u = db.session.get(User, data["u"])
            if not u or u.password_hash[-12:] != data["h"]: raise BadData("stale")
        except BadData:
            flash("রিসেট লিংকটি অবৈধ বা মেয়াদোত্তীর্ণ। নতুন লিংক চেয়ে নিন।", "danger")
            return redirect(url_for("forgot_password"))
        if request.method == "POST":
            pw = request.form.get("password", "")
            if len(pw) < MIN_PASSWORD:
                flash(f"পাসওয়ার্ড কমপক্ষে {MIN_PASSWORD} অক্ষরের হতে হবে।".translate(_BN_DIGITS), "danger")
            elif pw != request.form.get("password2", ""):
                flash("দুই জায়গার পাসওয়ার্ড মিলছে না।", "danger")
            else:
                u.password_hash = generate_password_hash(pw)
                p = get_prefs(u.id); p.email_verified = True      # they proved control of the mailbox
                db.session.commit(); session.clear()
                flash("পাসওয়ার্ড বদলানো হয়েছে। নতুন পাসওয়ার্ড দিয়ে লগইন করুন।", "success")
                return redirect(url_for("login"))
        return render_template("reset.html", token=token)

    @app.post("/profile/password")
    @login_required
    def change_password():
        u = current_user()
        old, new = request.form.get("old_password", ""), request.form.get("password", "")
        if not check_password_hash(u.password_hash, old):
            flash("বর্তমান পাসওয়ার্ড ভুল।", "danger")
        elif len(new) < MIN_PASSWORD:
            flash(f"নতুন পাসওয়ার্ড কমপক্ষে {MIN_PASSWORD} অক্ষরের হতে হবে।".translate(_BN_DIGITS), "danger")
        elif new != request.form.get("password2", ""):
            flash("দুই জায়গার নতুন পাসওয়ার্ড মিলছে না।", "danger")
        else:
            u.password_hash = generate_password_hash(new); db.session.commit()
            flash("পাসওয়ার্ড বদলানো হয়েছে।", "success")
        return redirect(url_for("profile_edit"))

    # ------------------------------------------------------------------ e-mail verification
    @app.get("/verify/<token>")
    def verify_email(token):
        from itsdangerous import BadData
        try:
            data = read_verify_token(token)
            u = db.session.get(User, data["u"])
            if not u or u.email != data["e"]: raise BadData("stale")
        except BadData:
            flash("যাচাই-লিংকটি অবৈধ বা মেয়াদোত্তীর্ণ। নতুন লিংক চেয়ে নিন।", "danger")
            return redirect(url_for("verify_notice") if current_user() else url_for("login"))
        get_prefs(u.id).email_verified = True; db.session.commit()
        flash("ইমেইল যাচাই সম্পন্ন হয়েছে। ধন্যবাদ!", "success")
        return redirect(url_for("dashboard") if current_user() else url_for("login"))

    @app.get("/verify")
    @login_required
    def verify_notice():
        return render_template("verify.html", verified=is_verified(current_user()))

    @app.post("/verify/resend")
    @login_required
    def verify_resend():
        u = current_user()
        if is_verified(u):
            flash("আপনার ইমেইল আগেই যাচাই করা আছে।", "info")
        elif rate_limited(("verify", u.id), 3, 3600):
            flash("এক ঘণ্টায় সর্বোচ্চ ৩বার পাঠানো যায়। পরে চেষ্টা করুন।", "warning")
        else:
            send_verification_email(u)
            flash("যাচাই-লিংক পাঠানো হয়েছে।" if mail_configured() else "যাচাই-লিংক সার্ভারের কনসোলে দেখানো হয়েছে (SMTP কনফিগার নেই)।", "success")
        return redirect(url_for("verify_notice"))

    # ------------------------------------------------------------------ notifications
    @app.get("/notifications")
    @login_required
    def notifications():
        items = Notification.query.filter_by(user_id=current_user().id).order_by(Notification.created_at.desc()).limit(100).all()
        return render_template("notifications.html", items=items)

    @app.post("/notifications/read-all")
    @login_required
    def notifications_read_all():
        Notification.query.filter_by(user_id=current_user().id, is_read=False).update({"is_read": True})
        db.session.commit()
        return redirect(url_for("notifications"))

    @app.get("/notifications/<int:nid>/go")
    @login_required
    def notification_go(nid):
        n = Notification.query.filter_by(id=nid, user_id=current_user().id).first_or_404()
        n.is_read = True; db.session.commit()
        return redirect(local_url(n.url, url_for("notifications")))

    @app.post("/profile/prefs")
    @login_required
    def save_prefs():
        p = get_prefs(current_user().id)
        p.notify_email = request.form.get("notify_email") == "on"
        p.notify_sms = request.form.get("notify_sms") == "on" and bool(current_user().phone)
        if request.form.get("notify_sms") == "on" and not current_user().phone:
            flash("SMS চালু করতে আগে ফোন নম্বর দিন।", "warning")
        db.session.commit(); flash("নোটিফিকেশন সেটিংস সংরক্ষিত হয়েছে।", "success")
        return redirect(url_for("profile_edit"))

    # ------------------------------------------------------------------ favorites
    @app.post("/books/<int:book_id>/favorite")
    @login_required
    def toggle_favorite(book_id):
        b = db.get_or_404(Book, book_id)
        f = Favorite.query.filter_by(user_id=current_user().id, book_id=b.id).first()
        if f:
            db.session.delete(f); flash("প্রিয় তালিকা থেকে সরানো হয়েছে।", "info")
        else:
            db.session.add(Favorite(user_id=current_user().id, book_id=b.id)); flash("প্রিয় তালিকায় যোগ হয়েছে।", "success")
        db.session.commit()
        return redirect(local_url(request.form.get("next"), url_for("book_detail", book_id=b.id)))

    @app.get("/favorites")
    @login_required
    def favorites():
        rows = Favorite.query.filter_by(user_id=current_user().id).join(Book).join(Community) \
            .filter(Book.status != "deleted", Community.is_active.is_(True)).order_by(Favorite.created_at.desc()).all()
        return render_template("favorites.html", books=[f.book for f in rows])

    # ------------------------------------------------------------------ book notes (পাঠ-পর্যালোচনা)
    @app.post("/books/<int:book_id>/notes")
    @login_required
    def add_note(book_id):
        b = db.get_or_404(Book, book_id)
        u = current_user()
        rating = request.form.get("rating", type=int); body = request.form.get("body", "").strip()
        if b.status in {"deleted", "blocked", "mod_hidden"} and u.role != "super_admin": abort(404)
        if b.owner_id == u.id:
            flash("নিজের বইয়ের পর্যালোচনা লেখা যায় না।", "warning")
        elif rating not in {1, 2, 3, 4, 5} or not (10 <= len(body) <= 1500):
            flash("১–৫ রেটিং দিন এবং ১০ থেকে ১৫০০ অক্ষরের মধ্যে পর্যালোচনা লিখুন।", "danger")
        elif rate_limited(("note", u.id), 10, 3600):
            flash("এক ঘণ্টায় সর্বোচ্চ ১০টি পর্যালোচনা লেখা যায়।", "warning")
        else:
            n = BookNote.query.filter_by(book_id=b.id, user_id=u.id).first()
            if n: n.rating, n.body = rating, body
            else: db.session.add(BookNote(book_id=b.id, user_id=u.id, rating=rating, body=body))
            db.session.commit(); flash("আপনার পর্যালোচনা সংরক্ষিত হয়েছে।", "success")
        return redirect(url_for("book_detail", book_id=b.id) + "#notes")

    @app.post("/notes/<int:note_id>/delete")
    @login_required
    def delete_note(note_id):
        n = db.get_or_404(BookNote, note_id); u = current_user()
        is_comm_admin = CommunityMember.query.filter_by(user_id=u.id, community_id=n.book.community_id, role="community_admin").first()
        if n.user_id != u.id and u.role != "super_admin" and not is_comm_admin: abort(403)
        bid = n.book_id; db.session.delete(n); db.session.commit()
        flash("পর্যালোচনাটি মুছে ফেলা হয়েছে।", "info")
        return redirect(url_for("book_detail", book_id=bid) + "#notes")

    # ------------------------------------------------------------------ community announcements
    @app.post("/communities/<slug>/announcements")
    @community_admin_required
    def post_announcement(slug):
        c = Community.query.filter_by(slug=slug).first_or_404()
        title = request.form.get("title", "").strip(); body = request.form.get("body", "").strip()
        if not (3 <= len(title) <= 150) or not (3 <= len(body) <= 3000):
            flash("শিরোনাম (৩–১৫০) ও বিবরণ (৩–৩০০০ অক্ষর) দিন।", "danger")
        elif rate_limited(("ann", current_user().id), 10, 3600):
            flash("এক ঘণ্টায় সর্বোচ্চ ১০টি ঘোষণা দেওয়া যায়।", "warning")
        else:
            db.session.add(Announcement(community_id=c.id, author_id=current_user().id, title=title, body=body))
            log_activity(c, "announcement", f"ঘোষণা: {title}")
            members = CommunityMember.query.filter_by(community_id=c.id).limit(1000).all()
            for m in members:
                if m.user_id != current_user().id:
                    notify(m.user_id, "announcement", f"{c.name}: {title}", body[:200], url_for("community_detail", slug=c.slug))
            db.session.commit(); flash(f"ঘোষণা প্রকাশিত হয়েছে; {len(members)-1}জন সদস্যকে জানানো হয়েছে।".translate(_BN_DIGITS), "success")
        return redirect(url_for("community_manage", slug=slug) + "#announcements")

    @app.post("/communities/<slug>/announcements/<int:ann_id>/delete")
    @community_admin_required
    def delete_announcement(slug, ann_id):
        c = Community.query.filter_by(slug=slug).first_or_404()
        a = Announcement.query.filter_by(id=ann_id, community_id=c.id).first_or_404()
        db.session.delete(a); db.session.commit(); flash("ঘোষণা মুছে ফেলা হয়েছে।", "info")
        return redirect(url_for("community_manage", slug=slug) + "#announcements")

    # ------------------------------------------------------------------ a member's full book list
    @app.get("/members/<int:user_id>/books")
    def member_books(user_id):
        owner = db.get_or_404(User, user_id)
        q = request.args.get("q", "").strip()[:100]
        kind = request.args.get("kind", "")
        query = Book.query.join(Community).filter(Book.owner_id == owner.id, Community.is_active.is_(True),
                                                  Book.status.notin_(["hidden", "mod_hidden", "blocked", "deleted"]))
        if q:
            like = f"%{like_escape(q)}%"
            query = query.filter(db.or_(Book.title.ilike(like, escape="\\"), Book.author.ilike(like, escape="\\")))
        if kind in ns["KINDS"]: query = query.filter(Book.listing_type == kind)
        books = query.order_by(Book.status.asc(), Book.created_at.desc()).limit(300).all()
        return render_template("member_books.html", owner=owner, books=books, q=q, kind=kind)

    # ------------------------------------------------------------------ ISBN lookup
    @app.get("/api/isbn/<isbn>")
    @login_required
    def isbn_lookup(isbn):
        code = re.sub(r"[\s-]", "", isbn)
        if not re.fullmatch(r"\d{9}[\dXx]|\d{13}", code): return jsonify(error="ISBN ১০ বা ১৩ সংখ্যার হতে হবে।"), 400
        if rate_limited(("isbn", current_user().id), 40, 3600): return jsonify(error="অনেকবার খোঁজা হয়েছে; পরে চেষ্টা করুন।"), 429
        out = {"isbn": code}
        try:
            r = requests.get("https://openlibrary.org/api/books", params={"bibkeys": f"ISBN:{code}", "format": "json", "jscmd": "data"}, timeout=6)
            d = (r.json() or {}).get(f"ISBN:{code}")
            if d:
                out.update(title=d.get("title", ""), author=", ".join(a["name"] for a in d.get("authors", [])[:3]),
                           publisher=", ".join(p["name"] for p in d.get("publishers", [])[:1]),
                           year=_year(d.get("publish_date", "")),
                           cover_url=(d.get("cover") or {}).get("large") or (d.get("cover") or {}).get("medium", ""),
                           description="")
        except Exception:
            app.logger.warning("OpenLibrary lookup failed", exc_info=True)
        if not out.get("title"):
            try:
                r = requests.get("https://www.googleapis.com/books/v1/volumes", params={"q": f"isbn:{code}", "maxResults": 1}, timeout=6)
                items = (r.json() or {}).get("items") or []
                if items:
                    v = items[0].get("volumeInfo", {})
                    out.update(title=v.get("title", ""), author=", ".join(v.get("authors", [])[:3]), publisher=v.get("publisher", ""),
                               year=_year(v.get("publishedDate", "")), description=(v.get("description") or "")[:1500],
                               cover_url=((v.get("imageLinks") or {}).get("thumbnail") or "").replace("http://", "https://"),
                               language=v.get("language", ""))
            except Exception:
                app.logger.warning("Google Books lookup failed", exc_info=True)
        cover = out.get("cover_url", "")
        if cover and (not cover.startswith("https://") or cover.split("/")[2] not in COVER_HOSTS): out["cover_url"] = ""
        if not out.get("title"): return jsonify(error="এই ISBN-এর তথ্য পাওয়া যায়নি। হাতে লিখে দিন।"), 404
        return jsonify(out)

    def _year(s):
        m = re.search(r"(1[0-9]{3}|20[0-9]{2})", s or ""); return int(m.group(1)) if m else None

    # ------------------------------------------------------------------ PWA
    @app.get("/manifest.webmanifest")
    def manifest():
        m = {"name": "বইবন্ধু", "short_name": "বইবন্ধু", "description": "কমিউনিটিভিত্তিক বই শেয়ারিং — ধার, বিনিময়, বিক্রি ও উপহার।",
             "start_url": "/?source=pwa", "scope": "/", "display": "standalone", "orientation": "portrait",
             "background_color": "#f6f3ec", "theme_color": "#0f5d46", "lang": "bn",
             "icons": [{"src": "/static/icons/icon-192.png", "sizes": "192x192", "type": "image/png"},
                       {"src": "/static/icons/icon-512.png", "sizes": "512x512", "type": "image/png"},
                       {"src": "/static/icons/maskable-512.png", "sizes": "512x512", "type": "image/png", "purpose": "maskable"}],
             "shortcuts": [{"name": "বই খুঁজুন", "url": "/books"}, {"name": "বই যুক্ত করুন", "url": "/books/new"}]}
        r = make_response(json.dumps(m, ensure_ascii=False)); r.mimetype = "application/manifest+json"; return r

    @app.get("/sw.js")
    def service_worker():
        r = make_response(send_from_directory(root / "static", "sw.js", mimetype="application/javascript"))
        r.headers["Cache-Control"] = "no-cache"; r.headers["Service-Worker-Allowed"] = "/"; return r

    @app.get("/offline")
    def offline():
        return render_template("offline.html")

    # ------------------------------------------------------------------ language (Bengali / English)
    @app.get("/lang/<code>")
    def set_language(code):
        if code in {"bn", "en"}:
            session["lang"] = code; session.permanent = True
            if current_user():
                p = get_prefs(current_user().id); p.lang = code; db.session.commit()
        return redirect(local_url(request.args.get("next") or request.referrer, "/"))

    from i18n_en import translate_html

    @app.after_request
    def translate_response(resp):
        if session.get("lang") == "en" and resp.mimetype == "text/html" and resp.status_code != 304 and not resp.direct_passthrough:
            try:
                resp.set_data(translate_html(resp.get_data(as_text=True)))
            except Exception:
                app.logger.exception("translation failed")
        return resp

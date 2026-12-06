"""Quick smoke test: python tests/smoke_test.py  (uses an in-memory SQLite DB)."""
import os, sys, re
os.environ["DATABASE_URL"] = "sqlite://"
os.environ["SECRET_KEY"] = "test-secret-key-for-smoke-tests-only-0123456789"
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import app as A
a = A.app; a.config["WTF_CSRF_ENABLED"] = False
def check(cond, msg):
    print(("OK   " if cond else "FAIL ") + msg)
    if not cond: check.failed = True
check.failed = False
with a.app_context():
    A.db.create_all()
    for n in A.DEFAULT_CATEGORIES: A.db.session.add(A.BookCategory(name=n))
    adm = A.User(full_name="Admin", email="a@x.com", password_hash=A.generate_password_hash("adminpass12345"), role="super_admin")
    A.db.session.add(adm); A.db.session.commit()
c = a.test_client()
def login(cl, email, pw): return cl.post("/login", data={"email": email, "password": pw})
for url in ["/", "/books", "/communities", "/wishlist", "/login", "/register", "/healthz", "/nope"]:
    r = c.get(url); check(r.status_code in (200, 404), f"GET {url} -> {r.status_code}")
login(c, "a@x.com", "adminpass12345")
c.post("/admin/communities", data={"name": "Test", "area": "Dhaka", "description": "d"})
with a.app_context(): slug = A.Community.query.first().slug
check(c.get("/admin").status_code == 200, "admin page")
check(c.get(f"/community/{slug}/manage").status_code == 200, "community manage page")
u = a.test_client()
r = u.post("/register", data={"full_name": "Rahim", "email": "r@x.com", "password": "longpassword1", "password2": "longpassword1"})
check(r.status_code == 302, "register")
u.post(f"/communities/{slug}/join")
r = u.post("/books/new", data={"community_id": 1, "title": "Test Book", "author": "Auth", "condition": "good", "listing_type": "borrow", "category": "উপন্যাস", "language": "বাংলা"})
check(r.status_code == 302, "add book")
r = u.post("/books/new", data={"community_id": 1, "title": "test book", "author": "auth", "condition": "good", "listing_type": "borrow", "category": "উপন্যাস", "language": "বাংলা"})
check(r.status_code == 200, "same owner duplicate rejected")
for url in ["/books/1", "/books/1/edit", "/dashboard", "/messages", "/profile", "/members/2", f"/communities/{slug}", "/books?q=test", "/books/bulk-upload", "/books/bulk-template"]:
    check(u.get(url).status_code == 200, f"member GET {url}")
b = a.test_client(); login(b, "a@x.com", "adminpass12345")
check(b.post("/books/1/request", data={"request_type": "borrow"}).status_code == 302, "request book")
check(b.get("/messages/2").status_code == 200, "message thread")
check(u.get("/admin").status_code == 403, "member blocked from admin")

# ---- v1.8 features
for url in ["/forgot", "/manifest.webmanifest", "/sw.js", "/offline", "/lang/en"]:
    check(c.get(url).status_code in (200, 302), f"v1.8 GET {url}")
for url in ["/notifications", "/favorites", "/verify"]:
    check(u.get(url).status_code == 200, f"v1.8 member GET {url}")
check(b.post("/books/1/favorite").status_code == 302, "favorite toggle")
check(b.post("/books/1/notes", data={"rating": 5, "body": "খুব ভালো একটি বই, সবাইকে পড়তে বলব।"}).status_code == 302, "book note")
check("খুব ভালো" in b.get("/books/1").get_data(as_text=True), "note shown on book page")
check(b.get("/api/isbn/123").status_code == 400, "isbn validation")
check(b.post(f"/communities/{slug}/announcements", data={"title": "ঘোষণা", "body": "সবাইকে স্বাগতম"}).status_code == 302, "announcement")
check(u.get("/notifications").get_data(as_text=True).count("notif") > 0, "member received notification")
with a.app_context():
    usr = A.User.query.filter_by(email="r@x.com").first()
    with a.test_request_context("/"):
        tok = A.make_reset_token(usr)
    check(u.get(f"/reset/{tok}").status_code == 200, "reset link valid")
    check(u.get("/reset/garbage").status_code == 302, "reset link invalid")
check(c.get("/lang/en", follow_redirects=True).get_data(as_text=True).count('lang="en"') >= 1, "english mode")
check(u.get("/members/2/books").status_code == 200, "member book list page")
check(u.get("/members/1/books?q=Test&kind=borrow").status_code == 200, "member book list filter")
sys.exit(1 if check.failed else 0)

"""SQLite → PostgreSQL এ ডেটা সরানোর স্ক্রিপ্ট।

ব্যবহার (আগে PostgreSQL ডাটাবেস ও ব্যবহারকারী বানিয়ে নিন):

    python scripts/migrate_sqlite_to_postgres.py \
        --sqlite instance/boibondhu.db \
        --postgres "postgresql://user:pass@host:5432/boibondhu"

ধাপ: (১) পুরোনো SQLite ফাইলের ব্যাকআপ নিন  (২) স্ক্রিপ্ট চালান  (৩) .env-এ DATABASE_URL বদলে নতুন Postgres URL দিন
(৪) অ্যাপ চালু করে দেখুন। স্ক্রিপ্ট টার্গেটে টেবিল তৈরি করে সব সারি কপি করে এবং id-sequence ঠিক করে।
টার্গেটের টেবিলে আগে থেকে ডেটা থাকলে থেমে যায় (--force দিলে আগে মুছে ফেলে)।
"""
import argparse, os, sys
from pathlib import Path

ap = argparse.ArgumentParser()
ap.add_argument("--sqlite", required=True, help="SQLite ফাইলের পথ")
ap.add_argument("--postgres", required=True, help="PostgreSQL URL")
ap.add_argument("--force", action="store_true", help="টার্গেটের বিদ্যমান ডেটা মুছে কপি করুন")
args = ap.parse_args()

src_path = Path(args.sqlite).resolve()
if not src_path.exists(): sys.exit(f"SQLite ফাইল পাওয়া যায়নি: {src_path}")
pg = args.postgres
if pg.startswith("postgres://"): pg = pg.replace("postgres://", "postgresql+psycopg://", 1)
elif pg.startswith("postgresql://"): pg = pg.replace("postgresql://", "postgresql+psycopg://", 1)

os.environ["DATABASE_URL"] = pg                     # app.py এই URL দিয়েই টেবিল-কাঠামো তৈরি করবে
os.environ.setdefault("SECRET_KEY", os.urandom(16).hex())
os.environ["MAINTENANCE"] = "false"
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import sqlalchemy as sa
import app as A

with A.app.app_context():
    A.db.create_all()
    dst = A.db.engine
    src = sa.create_engine(f"sqlite:///{src_path}")
    src_tables = set(sa.inspect(src).get_table_names())
    tables = list(A.db.metadata.sorted_tables)      # foreign-key অনুযায়ী সাজানো
    with dst.begin() as d:
        existing = [t.name for t in tables if d.execute(sa.select(sa.func.count()).select_from(t)).scalar()]
        if existing and not args.force:
            sys.exit("টার্গেটে ডেটা আছে: " + ", ".join(existing) + "\n(মুছে কপি করতে --force দিন)")
        if existing:
            for t in reversed(tables): d.execute(t.delete())
        total = 0
        for t in tables:
            if t.name not in src_tables: print(f"  - {t.name}: সোর্সে নেই (বাদ)"); continue
            cols = [c.name for c in t.columns]
            src_cols = {c["name"] for c in sa.inspect(src).get_columns(t.name)}
            use = [c for c in cols if c in src_cols]
            with src.connect() as s:
                rows = [dict(r._mapping) for r in s.execute(sa.select(*[sa.column(c) for c in use]).select_from(sa.table(t.name)))]
            if rows:
                d.execute(t.insert(), [{k: r[k] for k in use} for r in rows])
            total += len(rows); print(f"  ✓ {t.name}: {len(rows)} সারি")
        # id sequence ঠিক করা
        for t in tables:
            if "id" in t.c and t.c.id.primary_key:
                d.execute(sa.text(f"SELECT setval(pg_get_serial_sequence('\"{t.name}\"','id'), COALESCE((SELECT MAX(id) FROM \"{t.name}\"),1), (SELECT MAX(id) FROM \"{t.name}\") IS NOT NULL)"))
    print(f"সম্পন্ন — মোট {total} সারি কপি হয়েছে। এখন .env-এ DATABASE_URL বদলান।")

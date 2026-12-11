from dotenv import load_dotenv
import os
import psycopg

load_dotenv(
    dotenv_path=r"C:\Users\9260r\RajSons_Partnership_Management\.env"
)

db_name = os.getenv("DB_NAME")

if db_name != "rajsons_partnership_db":
    raise RuntimeError(
        "Safety check failed: unexpected database. No changes made."
    )

columns = [
    ("short_description", "TEXT"),
    ("full_description", "TEXT"),
    ("size_dimensions", "VARCHAR(255)"),
    ("mrp", "NUMERIC(14,2)"),
    ("wholesale_price", "NUMERIC(14,2)"),
    ("price_tiers", "TEXT"),
    ("min_order_quantity", "NUMERIC(14,3) DEFAULT 1"),
    ("thumbnail_image", "VARCHAR(255)"),
    ("gallery_images", "TEXT"),
    ("status", "VARCHAR(20) DEFAULT 'published'"),
    ("in_stock", "BOOLEAN DEFAULT TRUE"),
    ("featured", "BOOLEAN DEFAULT FALSE"),
    ("is_new", "BOOLEAN DEFAULT FALSE"),
    ("is_active", "BOOLEAN DEFAULT TRUE")
]

with psycopg.connect(
    host=os.getenv("DB_HOST"),
    port=os.getenv("DB_PORT"),
    dbname=db_name,
    user=os.getenv("DB_USER"),
    password=os.getenv("DB_PASSWORD")
) as conn:

    for column_name, column_type in columns:
        conn.execute(
            f"""
            ALTER TABLE products
            ADD COLUMN IF NOT EXISTS {column_name} {column_type}
            """
        )

    rows = conn.execute("""
        SELECT column_name
        FROM information_schema.columns
        WHERE table_schema = 'public'
          AND table_name = 'products'
        ORDER BY ordinal_position
    """).fetchall()

    print("\nPRODUCT TABLE UPDATED")
    print("Total columns:", len(rows))
    for row in rows:
        print("-", row[0])

print("\nMigration completed successfully.")

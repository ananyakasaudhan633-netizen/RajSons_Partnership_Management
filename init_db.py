
import os
import psycopg
from dotenv import load_dotenv

load_dotenv()

DB_CONFIG = {
    "host": os.getenv("DB_HOST"),
    "port": os.getenv("DB_PORT"),
    "dbname": os.getenv("DB_NAME"),
    "user": os.getenv("DB_USER"),
    "password": os.getenv("DB_PASSWORD"),
}

tables = [

    # 1. Business partners
    """
    CREATE TABLE IF NOT EXISTS partners (
        id SERIAL PRIMARY KEY,
        name VARCHAR(150) NOT NULL,
        phone VARCHAR(20),
        email VARCHAR(150),
        investment NUMERIC(14,2) DEFAULT 0,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """,

    # 2. Product categories
    """
    CREATE TABLE IF NOT EXISTS categories (
        id SERIAL PRIMARY KEY,
        name VARCHAR(150) UNIQUE NOT NULL,
        description TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """,

    # 3. Category-wise partner profit sharing
    """
    CREATE TABLE IF NOT EXISTS category_partner_shares (
        id SERIAL PRIMARY KEY,
        category_id INTEGER REFERENCES categories(id),
        partner_id INTEGER REFERENCES partners(id),
        share_percentage NUMERIC(5,2) NOT NULL
            CHECK (share_percentage >= 0 AND share_percentage <= 100),
        UNIQUE(category_id, partner_id)
    )
    """,

    # 4. Products
    """
    CREATE TABLE IF NOT EXISTS products (
        id SERIAL PRIMARY KEY,
        product_name VARCHAR(200) NOT NULL,
        item_code VARCHAR(100) UNIQUE,
        category_id INTEGER REFERENCES categories(id),
        purchase_price NUMERIC(14,2) DEFAULT 0,
        selling_price NUMERIC(14,2) DEFAULT 0,
        current_stock NUMERIC(14,2) DEFAULT 0,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """,

    # 5. Original uploaded documents
    """
    CREATE TABLE IF NOT EXISTS documents (
        id SERIAL PRIMARY KEY,
        original_filename VARCHAR(255) NOT NULL,
        stored_path TEXT NOT NULL,
        file_type VARCHAR(30),
        uploaded_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        document_date DATE,
        processing_status VARCHAR(30) DEFAULT 'pending'
    )
    """,

    # 6. Invoices
    """
    CREATE TABLE IF NOT EXISTS invoices (
        id SERIAL PRIMARY KEY,
        document_id INTEGER REFERENCES documents(id),
        invoice_number VARCHAR(100),
        invoice_type VARCHAR(20) NOT NULL
            CHECK (invoice_type IN ('purchase', 'sale')),
        invoice_date DATE NOT NULL,
        party_name VARCHAR(200),
        total_amount NUMERIC(14,2) DEFAULT 0,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """,

    # 7. Invoice line items
    """
    CREATE TABLE IF NOT EXISTS invoice_items (
        id SERIAL PRIMARY KEY,
        invoice_id INTEGER REFERENCES invoices(id) ON DELETE CASCADE,
        product_id INTEGER REFERENCES products(id),
        description TEXT,
        quantity NUMERIC(14,2) NOT NULL DEFAULT 0,
        unit_price NUMERIC(14,2) NOT NULL DEFAULT 0,
        line_total NUMERIC(14,2) NOT NULL DEFAULT 0
    )
    """,

    # 8. Business expenses
    """
    CREATE TABLE IF NOT EXISTS expenses (
        id SERIAL PRIMARY KEY,
        category_id INTEGER REFERENCES categories(id),
        description TEXT NOT NULL,
        amount NUMERIC(14,2) NOT NULL,
        expense_date DATE NOT NULL,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """,

    # 9. Complete edit/delete history
    """
    CREATE TABLE IF NOT EXISTS audit_logs (
        id SERIAL PRIMARY KEY,
        entity_type VARCHAR(100) NOT NULL,
        entity_id INTEGER NOT NULL,
        action VARCHAR(30) NOT NULL,
        old_data JSONB,
        new_data JSONB,
        reason TEXT,
        performed_by VARCHAR(150),
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """
]


def create_tables():
    try:
        with psycopg.connect(**DB_CONFIG) as conn:
            for query in tables:
                conn.execute(query)

        print("All database tables created successfully!")

    except Exception as error:
        print("Database Error:", error)


if __name__ == "__main__":
    create_tables()

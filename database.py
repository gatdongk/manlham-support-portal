import os
import sqlite3

import psycopg
from psycopg.rows import dict_row


# DATABASE CONFIGURATION

DATABASE_URL = os.environ.get("DATABASE_URL")
USE_POSTGRES = bool(DATABASE_URL)

DATABASE = DATABASE_URL if USE_POSTGRES else "manlham_support.db"

PLACEHOLDER = "%s" if USE_POSTGRES else "?"


def get_connection():
    if USE_POSTGRES:
        return psycopg.connect(
            DATABASE_URL,
            row_factory=dict_row
        )

    connection = sqlite3.connect(DATABASE)
    connection.row_factory = sqlite3.Row
    return connection


# CREATE SERVICE REQUEST TABLE

def create_table():
    connection = get_connection()

    if USE_POSTGRES:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS service_requests (
                id SERIAL PRIMARY KEY,
                full_name TEXT NOT NULL,
                phone TEXT NOT NULL,
                email TEXT,
                location TEXT NOT NULL,
                service TEXT NOT NULL,
                description TEXT NOT NULL,
                status TEXT DEFAULT 'Pending',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)
    else:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS service_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_name TEXT NOT NULL,
                phone TEXT NOT NULL,
                email TEXT,
                location TEXT NOT NULL,
                service TEXT NOT NULL,
                description TEXT NOT NULL,
                status TEXT DEFAULT 'Pending',
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

    connection.commit()
    connection.close()


# SAVE SERVICE REQUEST

def save_request(full_name, phone, email,
                 location, service, description):

    connection = get_connection()

    connection.execute(f"""
        INSERT INTO service_requests (
            full_name,
            phone,
            email,
            location,
            service,
            description
        )
        VALUES ({PLACEHOLDER}, {PLACEHOLDER}, {PLACEHOLDER},
                {PLACEHOLDER}, {PLACEHOLDER}, {PLACEHOLDER})
    """, (
        full_name,
        phone,
        email,
        location,
        service,
        description
    ))

    connection.commit()
    connection.close()


# GET ALL SERVICE REQUESTS

def get_all_requests():
    connection = get_connection()

    requests = connection.execute("""
        SELECT * FROM service_requests
        ORDER BY id DESC
    """).fetchall()

    connection.close()

    if USE_POSTGRES:
        for item in requests:
            if item["created_at"] is not None:
                item["created_at"] = item["created_at"].isoformat(
                    sep=" ",
                    timespec="seconds"
                )

    return requests


# CREATE ADMIN TABLE

def create_admin_table():
    connection = get_connection()

    if USE_POSTGRES:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS admins (
                id SERIAL PRIMARY KEY,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL
            )
        """)
    else:
        connection.execute("""
            CREATE TABLE IF NOT EXISTS admins (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL
            )
        """)

    connection.commit()
    connection.close()


# CREATE ADMIN ACCOUNT

def create_admin(username, password):
    from werkzeug.security import generate_password_hash

    connection = get_connection()

    password_hash = generate_password_hash(password)

    connection.execute(f"""
        INSERT INTO admins (username, password_hash)
        VALUES ({PLACEHOLDER}, {PLACEHOLDER})
    """, (username, password_hash))

    connection.commit()
    connection.close()


# VERIFY ADMIN LOGIN

def verify_admin(username, password):
    from werkzeug.security import check_password_hash

    connection = get_connection()

    admin = connection.execute(f"""
        SELECT * FROM admins
        WHERE username = {PLACEHOLDER}
    """, (username,)).fetchone()

    connection.close()

    if admin and check_password_hash(
        admin["password_hash"],
        password
    ):
        return True

    return False


# UPDATE SERVICE REQUEST STATUS

def update_request_status(request_id, status):
    allowed_statuses = ["Pending", "In Progress", "Completed"]

    if status not in allowed_statuses:
        return False

    connection = get_connection()

    connection.execute(f"""
        UPDATE service_requests
        SET status = {PLACEHOLDER}
        WHERE id = {PLACEHOLDER}
    """, (status, request_id))

    connection.commit()
    connection.close()

    return True


# DELETE SERVICE REQUEST

def delete_request(request_id):
    connection = get_connection()

    connection.execute(f"""
        DELETE FROM service_requests
        WHERE id = {PLACEHOLDER}
    """, (request_id,))

    connection.commit()
    connection.close()


# EDIT SERVICE REQUEST

def edit_request(request_id, full_name, phone, email,
                 location, service, description):

    connection = get_connection()

    connection.execute(f"""
        UPDATE service_requests
        SET full_name = {PLACEHOLDER},
            phone = {PLACEHOLDER},
            email = {PLACEHOLDER},
            location = {PLACEHOLDER},
            service = {PLACEHOLDER},
            description = {PLACEHOLDER}
        WHERE id = {PLACEHOLDER}
    """, (
        full_name,
        phone,
        email,
        location,
        service,
        description,
        request_id
    ))

    connection.commit()
    connection.close()

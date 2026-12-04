import os

from dotenv import load_dotenv
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker, declarative_base

load_dotenv()

DATABASE_URL = os.getenv("DATABASE_URL")

engine = create_engine(DATABASE_URL) # Manage Conectivity to PostgresSQL

SessionLocal = sessionmaker(
    autocommit = False,
    autoflush=False,
    bind = engine
)  # Create Database Sessions

Base = declarative_base() # Parent Class for Our database Models


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

        
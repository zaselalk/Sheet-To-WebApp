import uuid
from datetime import datetime, timezone

from sqlalchemy import JSON, ForeignKey, LargeBinary, String, UniqueConstraint
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column, relationship


def utcnow() -> datetime:
    return datetime.now(timezone.utc)


class Base(DeclarativeBase):
    pass


class User(Base):
    __tablename__ = "users"
    id: Mapped[int] = mapped_column(primary_key=True)
    name: Mapped[str] = mapped_column(String(120))
    email: Mapped[str] = mapped_column(String(255), unique=True, index=True)
    hashed_password: Mapped[str] = mapped_column(String(255))
    created_at: Mapped[datetime] = mapped_column(default=utcnow)


class DraftParse(Base):
    """A parsed-but-not-yet-created upload, awaiting the review screen."""
    __tablename__ = "draft_parses"
    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=lambda: str(uuid.uuid4()))
    owner_id: Mapped[int] = mapped_column(ForeignKey("users.id"), index=True)
    filename: Mapped[str] = mapped_column(String(255))
    schema: Mapped[dict] = mapped_column(JSON)      # sheets metadata + relationships (no rows)
    rows: Mapped[dict] = mapped_column(JSON)        # table_name -> list[dict]
    created_at: Mapped[datetime] = mapped_column(default=utcnow)


class App(Base):
    __tablename__ = "apps"
    id: Mapped[int] = mapped_column(primary_key=True)
    owner_id: Mapped[int] = mapped_column(ForeignKey("users.id"), index=True)
    name: Mapped[str] = mapped_column(String(255))
    source_filename: Mapped[str] = mapped_column(String(255), default="")
    macro_detected: Mapped[bool] = mapped_column(default=False)
    schema_version: Mapped[int] = mapped_column(default=2)
    created_at: Mapped[datetime] = mapped_column(default=utcnow)

    tables: Mapped[list["AppTable"]] = relationship(
        back_populates="app", cascade="all, delete-orphan", order_by="AppTable.id")
    members: Mapped[list["AppMember"]] = relationship(
        back_populates="app", cascade="all, delete-orphan")


class AppMember(Base):
    __tablename__ = "app_members"
    __table_args__ = (UniqueConstraint("app_id", "user_id"),)
    id: Mapped[int] = mapped_column(primary_key=True)
    app_id: Mapped[int] = mapped_column(ForeignKey("apps.id"), index=True)
    user_id: Mapped[int] = mapped_column(ForeignKey("users.id"), index=True)
    role: Mapped[str] = mapped_column(String(20), default="viewer")  # owner|admin|editor|viewer
    app: Mapped["App"] = relationship(back_populates="members")


class AppTable(Base):
    __tablename__ = "app_tables"
    __table_args__ = (UniqueConstraint("app_id", "table_name"),)
    id: Mapped[int] = mapped_column(primary_key=True)
    app_id: Mapped[int] = mapped_column(ForeignKey("apps.id"), index=True)
    sheet_name: Mapped[str] = mapped_column(String(255))
    table_name: Mapped[str] = mapped_column(String(255))
    columns: Mapped[list] = mapped_column(JSON)          # column schema dicts
    relationships: Mapped[list] = mapped_column(JSON, default=list)
    app: Mapped["App"] = relationship(back_populates="tables")
    records: Mapped[list["Record"]] = relationship(
        back_populates="table", cascade="all, delete-orphan", order_by="Record.id")


class Record(Base):
    __tablename__ = "records"
    id: Mapped[int] = mapped_column(primary_key=True)
    app_table_id: Mapped[int] = mapped_column(ForeignKey("app_tables.id"), index=True)
    data: Mapped[dict] = mapped_column(JSON)
    created_at: Mapped[datetime] = mapped_column(default=utcnow)
    updated_at: Mapped[datetime] = mapped_column(default=utcnow, onupdate=utcnow)
    table: Mapped["AppTable"] = relationship(back_populates="records")

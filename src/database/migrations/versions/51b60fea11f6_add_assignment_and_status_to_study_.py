"""add assignment and status to study_programs

Revision ID: 51b60fea11f6
Revises: a559e313df08
Create Date: 2025-12-22 04:12:22.262634

"""
from typing import Sequence, Union

from alembic import op
import sqlalchemy as sa
from sqlalchemy import text


# revision identifiers, used by Alembic.
revision: str = '51b60fea11f6'
down_revision: Union[str, Sequence[str], None] = 'a559e313df08'
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None



def _column_exists(conn, table_name: str, column_name: str) -> bool:
    q = text("""
        SELECT 1
        FROM information_schema.columns
        WHERE table_schema='public'
          AND table_name=:t
          AND column_name=:c
        LIMIT 1
    """)
    return conn.execute(q, {"t": table_name, "c": column_name}).fetchone() is not None


def _constraint_exists(conn, constraint_name: str) -> bool:
    q = text("""
        SELECT 1
        FROM pg_constraint
        WHERE conname = :name
        LIMIT 1
    """)
    return conn.execute(q, {"name": constraint_name}).fetchone() is not None


def upgrade():
    conn = op.get_bind()

    # 1) assigned_teacher_id
    if not _column_exists(conn, "study_programs", "assigned_teacher_id"):
        op.add_column(
            "study_programs",
            sa.Column("assigned_teacher_id", sa.Integer(), nullable=True),
        )

    # FK assigned_teacher_id -> users.id
    if not _constraint_exists(conn, "fk_study_programs_assigned_teacher_id"):
        op.create_foreign_key(
            "fk_study_programs_assigned_teacher_id",
            "study_programs",
            "users",
            ["assigned_teacher_id"],
            ["id"],
            ondelete="SET NULL",
        )

    # 2) status
    if not _column_exists(conn, "study_programs", "status"):
        op.add_column(
            "study_programs",
            sa.Column("status", sa.String(length=20), nullable=True),
        )

    # проставим значение всем старым строкам
    conn.execute(text("""
        UPDATE public.study_programs
        SET status = 'draft'
        WHERE status IS NULL
    """))

    # теперь можно сделать NOT NULL
    op.alter_column("study_programs", "status", nullable=False)


def downgrade():
    conn = op.get_bind()

    # status
    if _column_exists(conn, "study_programs", "status"):
        op.drop_column("study_programs", "status")

    # fk
    if _constraint_exists(conn, "fk_study_programs_assigned_teacher_id"):
        op.drop_constraint(
            "fk_study_programs_assigned_teacher_id",
            "study_programs",
            type_="foreignkey",
        )

    # assigned_teacher_id
    if _column_exists(conn, "study_programs", "assigned_teacher_id"):
        op.drop_column("study_programs", "assigned_teacher_id")

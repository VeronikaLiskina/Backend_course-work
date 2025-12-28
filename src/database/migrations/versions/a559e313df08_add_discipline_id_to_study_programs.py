from alembic import op
import sqlalchemy as sa
from sqlalchemy import text

revision = "a559e313df08"
down_revision = "e7fdc465c2c7"
branch_labels = None
depends_on = None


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

    # 1) column discipline_id
    if not _column_exists(conn, "study_programs", "discipline_id"):
        op.add_column("study_programs", sa.Column("discipline_id", sa.Integer(), nullable=True))

    # 2) заполняем discipline_id для существующих программ (ПРИМЕР)
    # ВАЖНО: подстрой значения под твой выбор!
    conn.execute(text("""
        UPDATE public.study_programs
        SET discipline_id = CASE id
          WHEN 1 THEN 1
          WHEN 2 THEN 3
          WHEN 3 THEN 2
        END
        WHERE discipline_id IS NULL AND id IN (1,2,3)
    """))

    # 3) FK
    if not _constraint_exists(conn, "fk_study_programs_discipline_id"):
        op.create_foreign_key(
            "fk_study_programs_discipline_id",
            "study_programs",
            "disciplines",
            ["discipline_id"],
            ["id"],
            ondelete="CASCADE",
        )

    # 4) UNIQUE
    if not _constraint_exists(conn, "uq_study_programs_discipline_id"):
        op.create_unique_constraint(
            "uq_study_programs_discipline_id",
            "study_programs",
            ["discipline_id"],
        )

    # 5) NOT NULL (только после заполнения!)
    op.alter_column("study_programs", "discipline_id", nullable=False)


def downgrade():
    conn = op.get_bind()

    if _constraint_exists(conn, "uq_study_programs_discipline_id"):
        op.drop_constraint("uq_study_programs_discipline_id", "study_programs", type_="unique")

    if _constraint_exists(conn, "fk_study_programs_discipline_id"):
        op.drop_constraint("fk_study_programs_discipline_id", "study_programs", type_="foreignkey")

    # колонку можно дропать только если она есть
    if _column_exists(conn, "study_programs", "discipline_id"):
        op.drop_column("study_programs", "discipline_id")
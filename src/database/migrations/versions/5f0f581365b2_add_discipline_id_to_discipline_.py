"""add discipline_id to discipline_partitions

Revision ID: 5f0f581365b2
Revises: 51b60fea11f6
Create Date: 2025-12-26 02:47:43.956544
"""

from typing import Sequence, Union

from alembic import op
import sqlalchemy as sa


# revision identifiers, used by Alembic.
revision: str = "5f0f581365b2"
down_revision: Union[str, Sequence[str], None] = "51b60fea11f6"
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None


def upgrade() -> None:
    # 1. Добавляем колонку правильного типа (INTEGER)
    op.add_column(
        "discipline_partitions",
        sa.Column("discipline_id", sa.Integer(), nullable=True),
        schema="public",
    )

    # 2. Внешний ключ
    op.create_foreign_key(
        "fk_discipline_partitions_discipline_id_disciplines",
        source_table="discipline_partitions",
        referent_table="disciplines",
        local_cols=["discipline_id"],
        remote_cols=["id"],
        source_schema="public",
        referent_schema="public",
        ondelete="CASCADE",
    )

    # 3. Индекс
    op.create_index(
        "ix_discipline_partitions_discipline_id",
        "discipline_partitions",
        ["discipline_id"],
        unique=False,
        schema="public",
    )


def downgrade() -> None:
    op.drop_index(
        "ix_discipline_partitions_discipline_id",
        table_name="discipline_partitions",
        schema="public",
    )
    op.drop_constraint(
        "fk_discipline_partitions_discipline_id_disciplines",
        "discipline_partitions",
        schema="public",
        type_="foreignkey",
    )
    op.drop_column("discipline_partitions", "discipline_id", schema="public")

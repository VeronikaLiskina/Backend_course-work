"""add status to study_programs

Revision ID: fd3da7bd9362
Revises: 5f0f581365b2
Create Date: 2025-12-26 19:29:41.851058

"""
from typing import Sequence, Union

from alembic import op
import sqlalchemy as sa


# revision identifiers, used by Alembic.
revision: str = 'fd3da7bd9362'
down_revision: Union[str, Sequence[str], None] = '5f0f581365b2'
branch_labels = None
depends_on = None


def upgrade() -> None:
    op.execute("""
        ALTER TABLE study_programs
        ADD COLUMN IF NOT EXISTS status VARCHAR(20) NOT NULL DEFAULT 'draft'
    """)
    op.execute("""
        ALTER TABLE study_programs
        ALTER COLUMN status DROP DEFAULT
    """)

def downgrade() -> None:
    op.drop_column("study_programs", "status")
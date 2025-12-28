from enum import Enum

from sqlalchemy import String, Integer, ForeignKey, SmallInteger
from sqlalchemy.orm import mapped_column, Mapped, relationship
from sqlalchemy.ext.hybrid import hybrid_property
from src.database.models.main import Base, int_pk
from sqlalchemy import text


class EducationForm(str, Enum):
    FULL_TIME = "full_time"
    PART_TIME = "part_time"
    DISTANCE = "distance"
    EVENING = "evening"


class TeacherDisciplineORM(Base):
    __tablename__ = "teacher_disciplines"

    id: Mapped[int_pk]

    user_id: Mapped[int] = mapped_column(Integer, ForeignKey("users.id"), nullable=False)
    discipline_id: Mapped[int] = mapped_column(Integer, ForeignKey("disciplines.id"), nullable=False)


class FacultyORM(Base):
    """ Факультет """
    __tablename__ = "faculties"

    id: Mapped[int_pk]
    title: Mapped[str] = mapped_column(String, nullable=False)

    head_user_id: Mapped[int] = mapped_column(
        ForeignKey("users.id"),
        nullable=True,  # Разрешено NULL
        unique=True     # Но уникально
    )


class DepartmentORM(Base):
    """ Кафедра """
    __tablename__ = "departments"

    id: Mapped[int_pk]

    title: Mapped[str] = mapped_column(
        String(255), nullable=False,
    )
    head_user_id: Mapped[int] = mapped_column(
        Integer, ForeignKey("users.id"), nullable=False
    )  

    head_user = relationship("UserORM", lazy="selectin")



class DisciplineORM(Base):
    """ Дисциплина """
    __tablename__ = "disciplines"

    id: Mapped[int_pk]

    title: Mapped[str] = mapped_column(
        String(255), nullable=False,
    )
    hours: Mapped[int] = mapped_column(
        SmallInteger, nullable=False
    )
    department_id: Mapped[int] = mapped_column(
        Integer, ForeignKey("departments.id"), nullable=False,
    )
    teacher_id: Mapped[int] = mapped_column(
        Integer, ForeignKey("users.id"), nullable=False,
    )


class DisciplinePartitionORM(Base):
    """ Раздел дисциплины """
    __tablename__ = "discipline_partitions"

    id: Mapped[int_pk]
    discipline_id: Mapped[int] = mapped_column(
        Integer, ForeignKey("disciplines.id"), nullable=False,
    )
    title: Mapped[str] = mapped_column(
        String(255), nullable=False,
    )
    hours: Mapped[int] = mapped_column(
        SmallInteger, nullable=False
    )
    work_types: Mapped[str] = mapped_column(String, nullable=False)
    content: Mapped[str] = mapped_column(String, nullable=False)

class StudyProgramORM(Base):
    __tablename__ = "study_programs"

    id: Mapped[int_pk]

    discipline_id: Mapped[int] = mapped_column(ForeignKey("disciplines.id"), nullable=False)
    discipline = relationship("DisciplineORM")

    goals: Mapped[str] = mapped_column(String, nullable=False)
    objectives: Mapped[str] = mapped_column(String, nullable=False)
    competencies: Mapped[str] = mapped_column(String, nullable=False)
    requirements: Mapped[str] = mapped_column(String, nullable=False)
    placement: Mapped[str] = mapped_column(String, nullable=False)
    work_types: Mapped[str] = mapped_column(String, nullable=False)
    literature: Mapped[str] = mapped_column(String, nullable=False)

    assigned_teacher_id: Mapped[int | None] = mapped_column(
        ForeignKey("users.id", ondelete="SET NULL"),
        nullable=True,
    )
    assigned_teacher = relationship("UserORM", foreign_keys=[assigned_teacher_id])

    status: Mapped[str] = mapped_column(
        String(20),
        nullable=False,
        server_default=text("'draft'"),  # дефолт на стороне БД (ВАЖНО)
    )
class StudyPlanORM(Base):
    """ Учебный план """
    __tablename__ = "study_plans"

    id: Mapped[int_pk]
    
    speciality_id: Mapped[int] = mapped_column(
        Integer, ForeignKey("specialities.id", ondelete="CASCADE"), nullable=False
    )
    
    discipline_id: Mapped[int] = mapped_column(
        Integer, ForeignKey("disciplines.id", ondelete="CASCADE"), nullable=False
    )
    
    year: Mapped[str] = mapped_column(
        String(20), nullable=False
    )
    
    education_form: Mapped[str] = mapped_column(
        String(50), nullable=False
    )
    
    semester: Mapped[int] = mapped_column(
        SmallInteger, nullable=False
    )
    
    # Часы по типам занятий
    lecture_hours: Mapped[int] = mapped_column(
        SmallInteger, default=0, nullable=False
    )
    
    practical_hours: Mapped[int] = mapped_column(
        SmallInteger, default=0, nullable=False
    )
    
    laboratory_hours: Mapped[int] = mapped_column(
        SmallInteger, default=0, nullable=False
    )
    
    consultation_hours: Mapped[int] = mapped_column(
        SmallInteger, default=0, nullable=False
    )
   
    @hybrid_property
    def total_hours(self) -> int:
        """Общее количество часов"""
        return (
            self.lecture_hours +
            self.practical_hours +
            self.laboratory_hours +
            self.consultation_hours
        )


class SpecialityORM(Base):
    """ Специальность """
    __tablename__ = "specialities"

    id: Mapped[int_pk]
    title: Mapped[str] = mapped_column(
        String(255), nullable=False
    )
    faculty_id: Mapped[int] = mapped_column(
        Integer, ForeignKey("faculties.id")
    )

    lectures: Mapped[int] = mapped_column(
        SmallInteger, nullable=False
    )
    practicals: Mapped[int] = mapped_column(
        SmallInteger, nullable=False
    )
    total_hours: Mapped[int] = mapped_column(
        SmallInteger, nullable=False
    )


class StudyDirectionORM(Base):
    """ Направление """
    __tablename__ = "study_directions"

    id: Mapped[int_pk]

    title: Mapped[str] = mapped_column(
        String(255), nullable=False
    )
    speciality_id: Mapped[int] = mapped_column(
        Integer, ForeignKey("specialities.id"), nullable=False
    )

import io
from typing import Optional

from fastapi import APIRouter, Depends, HTTPException, Query
from fastapi.responses import StreamingResponse
from sqlalchemy import select
from sqlalchemy.ext.asyncio import AsyncSession
from sqlalchemy.exc import IntegrityError
from src.api.auth import get_current_user
from starlette import status

from openpyxl import Workbook
from docx import Document

from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont



from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from datetime import datetime
from zoneinfo import ZoneInfo

from src.database.main import get_async_db
from src.database.models import (
    DepartmentORM, UserORM, FacultyORM, DisciplineORM, StudyDirectionORM,
    StudyPlanORM, DisciplinePartitionORM, StudyProgramORM, SpecialityORM,
    UserRoleORM, RoleORM
)

from src.api.schemas.university import (
    DepartmentSchema, FacultySchema, DisciplineSchema, StudyDirectionSchema,
    StudyPlanSchema, DisciplinePartitionSchema, StudyProgramSchema, SpecialitySchema,
    DepartmentCreateSchema, DepartmentUpdateSchema, StudyProgramUpdateSchema,
    UserCreateSchema, UserUpdateSchema, UserSchema,
    FacultyCreateSchema, FacultyUpdateSchema,
    StudyPlanCreateSchema, StudyPlanUpdateSchema,
    StudyDirectionCreateSchema, StudyDirectionUpdateSchema,
    DisciplineCreateSchema, DisciplineUpdateSchema,
    DisciplinePartitionCreateSchema, DisciplinePartitionUpdateSchema,
    StudyProgramCreateSchema, SpecialityCreateSchema, SpecialityUpdateSchema,
    StudyProgramResponseSchema, WorkloadRowSchema,
    StudyProgramDocumentSchema,
    AssignedTeacherSchema, AssignTeacherRequestSchema,
    RoleSchema,
)




# =============================================================================
# Fonts (safe registration)
# =============================================================================

def _try_register_fonts():
    """
    На Windows можно подключить Arial. На Linux/контейнере чаще всего нет.
    Делается fallback на встроенный Helvetica.
    """
    try:
        pdfmetrics.registerFont(TTFont("Arial", r"C:\Windows\Fonts\arial.ttf"))
        pdfmetrics.registerFont(TTFont("Arial-Bold", r"C:\Windows\Fonts\arialbd.ttf"))
        return "Arial"
    except Exception:
        return "Helvetica"


PDF_FONT = _try_register_fonts()


# =============================================================================
# Helpers / Mappers (ORM -> Schema)
# =============================================================================

async def get_user_role_id(db: AsyncSession, user_id: int) -> Optional[int]:
    return (
        await db.execute(
            select(UserRoleORM.role_id).where(UserRoleORM.user_id == user_id)
        )
    ).scalar_one_or_none()


async def to_user_schema(db: AsyncSession, u: UserORM) -> UserSchema:
    role_id = await get_user_role_id(db, u.id)
    return UserSchema(
        id=u.id,
        full_name=u.full_name,
        username=u.username,
        role_id=role_id,
    )


async def to_department_schema(db: AsyncSession, dept: DepartmentORM) -> DepartmentSchema:
    head_user = await db.get(UserORM, dept.head_user_id) if dept.head_user_id else None
    return DepartmentSchema(
        id=dept.id,
        title=dept.title,
        head_user_id=dept.head_user_id,
        head_user=(await to_user_schema(db, head_user)) if head_user else None,
    )


async def to_faculty_schema(db: AsyncSession, fac: FacultyORM) -> FacultySchema:
    head_user = await db.get(UserORM, fac.head_user_id) if fac.head_user_id else None
    return FacultySchema(
        id=fac.id,
        title=fac.title,
        head_user_id=fac.head_user_id,
        head_user=(await to_user_schema(db, head_user)) if head_user else None,
    )


async def _get_program_joined(db: AsyncSession, program_id: int):
    """
    Возвращает (program, discipline, teacher|None) одним запросом.
    """
    result = await db.execute(
        select(StudyProgramORM, DisciplineORM, UserORM)
        .join(DisciplineORM, DisciplineORM.id == StudyProgramORM.discipline_id)
        .outerjoin(UserORM, UserORM.id == StudyProgramORM.assigned_teacher_id)
        .where(StudyProgramORM.id == program_id)
    )
    return result.first()


def _to_program_schema(program: StudyProgramORM) -> StudyProgramSchema:
    return StudyProgramSchema(
        id=program.id,
        discipline_id=program.discipline_id,
        goals=program.goals,
        objectives=program.objectives,
        competencies=program.competencies,
        requirements=program.requirements,
        placement=program.placement,
        work_types=program.work_types,
        literature=program.literature,
        assigned_teacher_id=program.assigned_teacher_id,
        status=program.status or "draft",
    )

def _to_program_response_schema(
    program: StudyProgramORM,
    discipline: DisciplineORM,
    teacher: UserORM | None
) -> StudyProgramResponseSchema:

    assigned_teacher = None

    if program.status != "draft" and program.status != "approved" and teacher is not None:
        assigned_teacher = AssignedTeacherSchema(
            id=teacher.id,
            full_name=teacher.full_name,
        )

    return StudyProgramResponseSchema(
        id=program.id,
        discipline=discipline.title,
        goals=program.goals,
        objectives=program.objectives,
        competencies=program.competencies,
        requirements=program.requirements,
        placement=program.placement,
        work_types=program.work_types,
        literature=program.literature,
        status=program.status or "draft",
        assigned_teacher=assigned_teacher,
    )
def _plan_to_schema(plan: StudyPlanORM) -> StudyPlanSchema:
    return StudyPlanSchema(
        id=plan.id,
        year=plan.year,
        education_form=plan.education_form,
        speciality_id=plan.speciality_id,
        discipline_id=plan.discipline_id,
        semester=plan.semester,
        lecture_hours=plan.lecture_hours,
        practical_hours=plan.practical_hours,
        laboratory_hours=plan.laboratory_hours,
        consultation_hours=plan.consultation_hours,
        total_hours=plan.total_hours,
    )


def _apply_plan_data(plan: StudyPlanORM, data: StudyPlanCreateSchema | StudyPlanUpdateSchema) -> None:
    """
    Одинаковая логика заполнения полей для create и update.
    Для Update: меняем только то, что не None.
    """
    for field in (
        "year",
        "education_form",
        "speciality_id",
        "discipline_id",
        "semester",
        "lecture_hours",
        "practical_hours",
        "laboratory_hours",
        "consultation_hours",
    ):
        value = getattr(data, field, None)
        if value is not None:
            setattr(plan, field, value)


# =============================================================================
# Routers
# =============================================================================

router = APIRouter(prefix="/university")

department_router = APIRouter(prefix="/departments", tags=["Departments"])
user_router = APIRouter(prefix="/users", tags=["Users"])
faculty_router = APIRouter(prefix="/faculties", tags=["Faculties"])
study_plan_router = APIRouter(prefix="/study-plans", tags=["Study Plans"])
study_direction_router = APIRouter(prefix="/study-directions", tags=["Study Directions"])
discipline_router = APIRouter(prefix="/disciplines", tags=["Disciplines"])
discipline_partition_router = APIRouter(prefix="/discipline-partitions", tags=["Discipline Partitions"])
study_program_router = APIRouter(prefix="/study-programs", tags=["Study Programs"])
speciality_router = APIRouter(prefix="/specialities", tags=["Speciality"])
role_router = APIRouter(prefix="/roles", tags=["Roles"])


# =============================================================================
# Common endpoints
# =============================================================================

@router.get("/teachers", response_model=list[UserSchema])
async def get_teachers(db: AsyncSession = Depends(get_async_db)):
    result = await db.execute(
        select(UserORM, UserRoleORM.role_id)
        .join(UserRoleORM, UserRoleORM.user_id == UserORM.id)
        .join(RoleORM, RoleORM.id == UserRoleORM.role_id)
        .where(RoleORM.value == "teacher")
        .order_by(UserORM.id)
    )
    rows = result.all()
    return [
        UserSchema(id=u.id, full_name=u.full_name, username=u.username, role_id=role_id)
        for u, role_id in rows
    ]


@router.get("/workload", response_model=list[WorkloadRowSchema])
async def get_workload(
    db: AsyncSession = Depends(get_async_db),
    speciality_id: int = Query(...),
    discipline_id: int | None = Query(default=None),
):
    stmt = (
        select(StudyPlanORM, DisciplineORM.title)
        .join(DisciplineORM, DisciplineORM.id == StudyPlanORM.discipline_id)
        .where(StudyPlanORM.speciality_id == speciality_id)
    )
    if discipline_id is not None:
        stmt = stmt.where(StudyPlanORM.discipline_id == discipline_id)

    result = await db.execute(stmt)
    rows = result.all()

    return [
        WorkloadRowSchema(
            id=plan.id,
            discipline_id=plan.discipline_id,
            discipline=disc_title,
            semester=plan.semester,
            lecture_hours=plan.lecture_hours,
            practical_hours=plan.practical_hours,
            laboratory_hours=plan.laboratory_hours,
            consultation_hours=plan.consultation_hours,
            total_hours=plan.total_hours,
        )
        for plan, disc_title in rows
    ]


# =============================================================================
# Departments
# =============================================================================

@department_router.post("", response_model=DepartmentSchema, status_code=status.HTTP_201_CREATED)
async def create_department(data: DepartmentCreateSchema, db: AsyncSession = Depends(get_async_db)):
    head_user = await db.get(UserORM, data.head_user_id)
    if not head_user:
        raise HTTPException(status_code=404, detail="Head user not found")

    dept = DepartmentORM(**data.model_dump())
    db.add(dept)
    await db.commit()
    await db.refresh(dept)
    return await to_department_schema(db, dept)


@department_router.get("", response_model=list[DepartmentSchema])
async def get_departments(db: AsyncSession = Depends(get_async_db)):
    departments = (await db.execute(select(DepartmentORM).order_by(DepartmentORM.id))).scalars().all()
    return [await to_department_schema(db, d) for d in departments]


@department_router.get("/{department_id}", response_model=DepartmentSchema)
async def get_department(department_id: int, db: AsyncSession = Depends(get_async_db)):
    dept = await db.get(DepartmentORM, department_id)
    if not dept:
        raise HTTPException(status_code=404, detail="Department not found")
    return await to_department_schema(db, dept)


@department_router.put("/{department_id}", response_model=DepartmentSchema)
async def update_department(department_id: int, data: DepartmentUpdateSchema, db: AsyncSession = Depends(get_async_db)):
    dept = await db.get(DepartmentORM, department_id)
    if not dept:
        raise HTTPException(status_code=404, detail="Department not found")

    if data.title is not None:
        dept.title = data.title

    if data.head_user_id is not None:
        if data.head_user_id:
            head_user = await db.get(UserORM, data.head_user_id)
            if not head_user:
                raise HTTPException(status_code=404, detail="Head user not found")
            dept.head_user_id = data.head_user_id
        else:
            dept.head_user_id = None

    await db.commit()
    await db.refresh(dept)
    return await to_department_schema(db, dept)


@department_router.delete("/{department_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_department(department_id: int, db: AsyncSession = Depends(get_async_db)):
    dept = await db.get(DepartmentORM, department_id)
    if not dept:
        raise HTTPException(status_code=404, detail="Department not found")
    await db.delete(dept)
    await db.commit()


# =============================================================================
# Users
# =============================================================================

@user_router.get("", response_model=list[UserSchema])
async def get_users(db: AsyncSession = Depends(get_async_db)):
    result = await db.execute(
        select(UserORM, UserRoleORM.role_id)
        .outerjoin(UserRoleORM, UserRoleORM.user_id == UserORM.id)
        .order_by(UserORM.id)
    )
    rows = result.all()
    return [
        UserSchema(id=u.id, full_name=u.full_name, username=u.username, role_id=role_id)
        for u, role_id in rows
    ]


@user_router.get("/{user_id}", response_model=UserSchema)
async def get_user(user_id: int, db: AsyncSession = Depends(get_async_db)):
    u = await db.get(UserORM, user_id)
    if not u:
        raise HTTPException(status_code=404, detail="User not found")
    return await to_user_schema(db, u)

@user_router.post("", response_model=UserSchema, status_code=status.HTTP_201_CREATED)
async def create_user(data: UserCreateSchema, db: AsyncSession = Depends(get_async_db)):
    # username unique
    exists = (
        await db.execute(select(UserORM).where(UserORM.username == data.username))
    ).scalar_one_or_none()
    if exists:
        raise HTTPException(status_code=400, detail="Username already exists")

    # роль должна существовать
    role = (
        await db.execute(select(RoleORM).where(RoleORM.id == data.role_id))
    ).scalar_one_or_none()
    if not role:
        raise HTTPException(status_code=404, detail="Role not found")

    # создаём пользователя БЕЗ role_id
    user = UserORM(
        full_name=data.full_name,
        username=data.username,
        hashed_password=(data.password),
    )
    db.add(user)
    await db.flush()  # чтобы получить user.id

    # связываем с ролью
    db.add(UserRoleORM(user_id=user.id, role_id=role.id))

    await db.commit()
    await db.refresh(user)

    return UserSchema(
        id=user.id,
        full_name=user.full_name,
        username=user.username,
        role_id=role.id,
    )



@user_router.put("/{user_id}", response_model=UserSchema)
async def update_user(user_id: int, data: UserUpdateSchema, db: AsyncSession = Depends(get_async_db)):
    user = await db.get(UserORM, user_id)
    if not user:
        raise HTTPException(status_code=404, detail="User not found")

    if data.username is not None:
        exists = (
            await db.execute(
                select(UserORM).where(UserORM.username == data.username, UserORM.id != user_id)
            )
        ).scalar_one_or_none()
        if exists:
            raise HTTPException(status_code=400, detail="Username already exists")
        user.username = data.username

    if data.full_name is not None:
        user.full_name = data.full_name

    if getattr(data, "role_id", None) is not None:
        role = (await db.execute(select(RoleORM).where(RoleORM.id == data.role_id))).scalar_one_or_none()
        if not role:
            raise HTTPException(status_code=404, detail="Role not found")

        ur = (await db.execute(select(UserRoleORM).where(UserRoleORM.user_id == user.id))).scalar_one_or_none()
        if ur:
            ur.role_id = role.id
        else:
            db.add(UserRoleORM(user_id=user.id, role_id=role.id))

    await db.commit()
    await db.refresh(user)
    return await to_user_schema(db, user)


@user_router.delete("/{user_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_user(user_id: int, db: AsyncSession = Depends(get_async_db)):
    user = await db.get(UserORM, user_id)
    if not user:
        raise HTTPException(status_code=404, detail="User not found")

    user_roles = (await db.execute(select(UserRoleORM).where(UserRoleORM.user_id == user.id))).scalars().all()
    for ur in user_roles:
        await db.delete(ur)

    await db.delete(user)
    await db.commit()


# =============================================================================
# Faculties
# =============================================================================

@faculty_router.post("", response_model=FacultySchema, status_code=status.HTTP_201_CREATED)
async def create_faculty(data: FacultyCreateSchema, db: AsyncSession = Depends(get_async_db)):
    if data.head_user_id is not None:
        head_user = await db.get(UserORM, data.head_user_id)
        if not head_user:
            raise HTTPException(status_code=404, detail="Head user not found")

        exists = (
            await db.execute(select(FacultyORM).where(FacultyORM.head_user_id == data.head_user_id))
        ).scalar_one_or_none()
        if exists:
            raise HTTPException(status_code=400, detail="User is already head of another faculty")

    fac = FacultyORM(title=data.title, head_user_id=data.head_user_id)
    db.add(fac)
    await db.commit()
    await db.refresh(fac)
    return await to_faculty_schema(db, fac)


@faculty_router.get("", response_model=list[FacultySchema])
async def get_faculties(db: AsyncSession = Depends(get_async_db)):
    faculties = (await db.execute(select(FacultyORM).order_by(FacultyORM.id))).scalars().all()
    return [await to_faculty_schema(db, f) for f in faculties]


@faculty_router.get("/{faculty_id}", response_model=FacultySchema)
async def get_faculty(faculty_id: int, db: AsyncSession = Depends(get_async_db)):
    fac = await db.get(FacultyORM, faculty_id)
    if not fac:
        raise HTTPException(status_code=404, detail="Faculty not found")
    return await to_faculty_schema(db, fac)


@faculty_router.put("/{faculty_id}", response_model=FacultySchema)
async def update_faculty(faculty_id: int, data: FacultyUpdateSchema, db: AsyncSession = Depends(get_async_db)):
    fac = await db.get(FacultyORM, faculty_id)
    if not fac:
        raise HTTPException(status_code=404, detail="Faculty not found")

    if data.title is not None:
        fac.title = data.title

    if data.head_user_id is not None:
        if data.head_user_id:
            head_user = await db.get(UserORM, data.head_user_id)
            if not head_user:
                raise HTTPException(status_code=404, detail="Head user not found")

            exists = (
                await db.execute(
                    select(FacultyORM).where(
                        FacultyORM.head_user_id == data.head_user_id,
                        FacultyORM.id != faculty_id,
                    )
                )
            ).scalar_one_or_none()
            if exists:
                raise HTTPException(status_code=400, detail="User is already head of another faculty")
            fac.head_user_id = data.head_user_id
        else:
            fac.head_user_id = None

    await db.commit()
    await db.refresh(fac)
    return await to_faculty_schema(db, fac)


@faculty_router.delete("/{faculty_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_faculty(faculty_id: int, db: AsyncSession = Depends(get_async_db)):
    fac = await db.get(FacultyORM, faculty_id)
    if not fac:
        raise HTTPException(status_code=404, detail="Faculty not found")
    await db.delete(fac)
    await db.commit()


# =============================================================================
# Study Plans
# =============================================================================

@study_plan_router.post("", response_model=StudyPlanSchema, status_code=status.HTTP_201_CREATED)
async def create_study_plan(data: StudyPlanCreateSchema, db: AsyncSession = Depends(get_async_db)):
    if not await db.get(SpecialityORM, data.speciality_id):
        raise HTTPException(status_code=404, detail="Speciality not found")

    if not await db.get(DisciplineORM, data.discipline_id):
        raise HTTPException(status_code=404, detail="Discipline not found")

    plan = StudyPlanORM()
    _apply_plan_data(plan, data)

    db.add(plan)
    await db.commit()
    await db.refresh(plan)

    return _plan_to_schema(plan)


@study_plan_router.get("", response_model=list[StudyPlanSchema])
async def get_study_plans(db: AsyncSession = Depends(get_async_db)):
    plans = (await db.execute(select(StudyPlanORM))).scalars().all()
    return [
        StudyPlanSchema(
            id=p.id,
            year=p.year,
            education_form=p.education_form,
            speciality_id=p.speciality_id,
            discipline_id=p.discipline_id,
            semester=p.semester,
            lecture_hours=p.lecture_hours,
            practical_hours=p.practical_hours,
            laboratory_hours=p.laboratory_hours,
            consultation_hours=p.consultation_hours,
            total_hours=p.total_hours,
        )
        for p in plans
    ]


@study_plan_router.get("/{plan_id}", response_model=StudyPlanSchema)
async def get_study_plan(plan_id: int, db: AsyncSession = Depends(get_async_db)):
    plan = await db.get(StudyPlanORM, plan_id)
    if not plan:
        raise HTTPException(status_code=404, detail="Study plan not found")

    return StudyPlanSchema(
        id=plan.id,
        year=plan.year,
        education_form=plan.education_form,
        speciality_id=plan.speciality_id,
        discipline_id=plan.discipline_id,
        semester=plan.semester,
        lecture_hours=plan.lecture_hours,
        practical_hours=plan.practical_hours,
        laboratory_hours=plan.laboratory_hours,
        consultation_hours=plan.consultation_hours,
        total_hours=plan.total_hours,
    )

@study_plan_router.put("/{plan_id}", response_model=StudyPlanSchema)
async def update_study_plan(plan_id: int, data: StudyPlanUpdateSchema, db: AsyncSession = Depends(get_async_db)):
    plan = await db.get(StudyPlanORM, plan_id)
    if not plan:
        raise HTTPException(status_code=404, detail="Study plan not found")

    if data.speciality_id is not None and not await db.get(SpecialityORM, data.speciality_id):
        raise HTTPException(status_code=404, detail="Speciality not found")

    if data.discipline_id is not None and not await db.get(DisciplineORM, data.discipline_id):
        raise HTTPException(status_code=404, detail="Discipline not found")

    _apply_plan_data(plan, data)

    await db.commit()
    await db.refresh(plan)

    return _plan_to_schema(plan)



@study_plan_router.delete("/{plan_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_study_plan(plan_id: int, db: AsyncSession = Depends(get_async_db)):
    plan = await db.get(StudyPlanORM, plan_id)
    if not plan:
        raise HTTPException(status_code=404, detail="Study plan not found")
    await db.delete(plan)
    await db.commit()


# =============================================================================
# Study Directions
# =============================================================================

@study_direction_router.post("", response_model=StudyDirectionSchema, status_code=status.HTTP_201_CREATED)
async def create_study_direction(data: StudyDirectionCreateSchema, db: AsyncSession = Depends(get_async_db)):
    speciality = await db.get(SpecialityORM, data.speciality_id)
    if not speciality:
        raise HTTPException(status_code=404, detail="Speciality not found")

    direction = StudyDirectionORM(title=data.title, speciality_id=data.speciality_id)
    db.add(direction)
    await db.commit()
    await db.refresh(direction)

    return StudyDirectionSchema(id=direction.id, title=direction.title, speciality_id=direction.speciality_id)


@study_direction_router.get("", response_model=list[StudyDirectionSchema])
async def get_study_directions(db: AsyncSession = Depends(get_async_db)):
    directions = (await db.execute(select(StudyDirectionORM))).scalars().all()
    return [StudyDirectionSchema(id=d.id, title=d.title, speciality_id=d.speciality_id) for d in directions]


@study_direction_router.get("/{direction_id}", response_model=StudyDirectionSchema)
async def get_study_direction(direction_id: int, db: AsyncSession = Depends(get_async_db)):
    direction = await db.get(StudyDirectionORM, direction_id)
    if not direction:
        raise HTTPException(status_code=404, detail="Study direction not found")
    return StudyDirectionSchema(id=direction.id, title=direction.title, speciality_id=direction.speciality_id)


@study_direction_router.put("/{direction_id}", response_model=StudyDirectionSchema)
async def update_study_direction(direction_id: int, data: StudyDirectionUpdateSchema, db: AsyncSession = Depends(get_async_db)):
    direction = await db.get(StudyDirectionORM, direction_id)
    if not direction:
        raise HTTPException(status_code=404, detail="Study direction not found")

    if data.speciality_id is not None:
        speciality = await db.get(SpecialityORM, data.speciality_id)
        if not speciality:
            raise HTTPException(status_code=404, detail="Speciality not found")
        direction.speciality_id = data.speciality_id

    if data.title is not None:
        direction.title = data.title

    await db.commit()
    await db.refresh(direction)
    return StudyDirectionSchema(id=direction.id, title=direction.title, speciality_id=direction.speciality_id)


@study_direction_router.delete("/{direction_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_study_direction(direction_id: int, db: AsyncSession = Depends(get_async_db)):
    direction = await db.get(StudyDirectionORM, direction_id)
    if not direction:
        raise HTTPException(status_code=404, detail="Study direction not found")
    await db.delete(direction)
    await db.commit()


# =============================================================================
# Disciplines
# =============================================================================

@discipline_router.post("", response_model=DisciplineSchema, status_code=status.HTTP_201_CREATED)
async def create_discipline(data: DisciplineCreateSchema, db: AsyncSession = Depends(get_async_db)):
    if not await db.get(DepartmentORM, data.department_id):
        raise HTTPException(status_code=404, detail="Department not found")
    if not await db.get(UserORM, data.teacher_id):
        raise HTTPException(status_code=404, detail="Teacher not found")

    discipline = DisciplineORM(
        title=data.title,
        hours=data.hours,
        department_id=data.department_id,
        teacher_id=data.teacher_id,
    )
    db.add(discipline)
    await db.commit()
    await db.refresh(discipline)

    return DisciplineSchema(
        id=discipline.id,
        title=discipline.title,
        hours=discipline.hours,
        department_id=discipline.department_id,
        teacher_id=discipline.teacher_id,
    )


@discipline_router.get("", response_model=list[DisciplineSchema])
async def get_disciplines(db: AsyncSession = Depends(get_async_db), speciality_id: int | None = Query(default=None)):
    stmt = select(DisciplineORM)

    if speciality_id is not None:
        stmt = (
            select(DisciplineORM)
            .join(StudyPlanORM, StudyPlanORM.discipline_id == DisciplineORM.id)
            .where(StudyPlanORM.speciality_id == speciality_id)
            .distinct()
        )

    disciplines = (await db.execute(stmt)).scalars().all()
    return [
        DisciplineSchema(
            id=d.id,
            title=d.title,
            hours=d.hours,
            department_id=d.department_id,
            teacher_id=d.teacher_id,
        )
        for d in disciplines
    ]


@discipline_router.get("/{discipline_id}", response_model=DisciplineSchema)
async def get_discipline(discipline_id: int, db: AsyncSession = Depends(get_async_db)):
    discipline = await db.get(DisciplineORM, discipline_id)
    if not discipline:
        raise HTTPException(status_code=404, detail="Discipline not found")

    return DisciplineSchema(
        id=discipline.id,
        title=discipline.title,
        hours=discipline.hours,
        department_id=discipline.department_id,
        teacher_id=discipline.teacher_id,
    )


@discipline_router.put("/{discipline_id}", response_model=DisciplineSchema)
async def update_discipline(discipline_id: int, data: DisciplineUpdateSchema, db: AsyncSession = Depends(get_async_db)):
    discipline = await db.get(DisciplineORM, discipline_id)
    if not discipline:
        raise HTTPException(status_code=404, detail="Discipline not found")

    if data.department_id is not None:
        if not await db.get(DepartmentORM, data.department_id):
            raise HTTPException(status_code=404, detail="Department not found")
        discipline.department_id = data.department_id

    if data.teacher_id is not None:
        if not await db.get(UserORM, data.teacher_id):
            raise HTTPException(status_code=404, detail="Teacher not found")
        discipline.teacher_id = data.teacher_id

    for field in ("title", "hours"):
        value = getattr(data, field)
        if value is not None:
            setattr(discipline, field, value)

    await db.commit()
    await db.refresh(discipline)

    return DisciplineSchema(
        id=discipline.id,
        title=discipline.title,
        hours=discipline.hours,
        department_id=discipline.department_id,
        teacher_id=discipline.teacher_id,
    )


@discipline_router.delete("/{discipline_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_discipline(discipline_id: int, db: AsyncSession = Depends(get_async_db)):
    discipline = await db.get(DisciplineORM, discipline_id)
    if not discipline:
        raise HTTPException(status_code=404, detail="Discipline not found")
    await db.delete(discipline)
    await db.commit()


# =============================================================================
# Discipline Partitions
# =============================================================================

@discipline_partition_router.post("", response_model=DisciplinePartitionSchema, status_code=status.HTTP_201_CREATED)
async def create_discipline_partition(data: DisciplinePartitionCreateSchema, db: AsyncSession = Depends(get_async_db)):
    if data.discipline_id is not None:
        discipline = await db.get(DisciplineORM, data.discipline_id)
        if not discipline:
            raise HTTPException(status_code=404, detail="Discipline not found")

    partition = DisciplinePartitionORM(
        discipline_id=data.discipline_id,
        title=data.title,
        hours=data.hours,
        work_types=data.work_types,
        content=data.content,
    )
    db.add(partition)
    await db.commit()
    await db.refresh(partition)

    return DisciplinePartitionSchema(
        id=partition.id,
        discipline_id=partition.discipline_id,
        title=partition.title,
        hours=partition.hours,
        work_types=partition.work_types,
        content=partition.content,
    )


@discipline_partition_router.get("", response_model=list[DisciplinePartitionSchema])
async def get_discipline_partitions(db: AsyncSession = Depends(get_async_db)):
    partitions = (await db.execute(select(DisciplinePartitionORM).order_by(DisciplinePartitionORM.id))).scalars().all()
    return [
        DisciplinePartitionSchema(
            id=p.id,
            discipline_id=p.discipline_id,
            title=p.title,
            hours=p.hours,
            work_types=p.work_types,
            content=p.content,
        )
        for p in partitions
    ]


@discipline_partition_router.get("/{partition_id}", response_model=DisciplinePartitionSchema)
async def get_discipline_partition(partition_id: int, db: AsyncSession = Depends(get_async_db)):
    partition = await db.get(DisciplinePartitionORM, partition_id)
    if not partition:
        raise HTTPException(status_code=404, detail="Discipline partition not found")

    return DisciplinePartitionSchema(
        id=partition.id,
        discipline_id=partition.discipline_id,
        title=partition.title,
        hours=partition.hours,
        work_types=partition.work_types,
        content=partition.content,
    )


@discipline_partition_router.put("/{partition_id}", response_model=DisciplinePartitionSchema)
async def update_discipline_partition(partition_id: int, data: DisciplinePartitionUpdateSchema, db: AsyncSession = Depends(get_async_db)):
    partition = await db.get(DisciplinePartitionORM, partition_id)
    if not partition:
        raise HTTPException(status_code=404, detail="Discipline partition not found")

    if getattr(data, "discipline_id", None) is not None:
        discipline = await db.get(DisciplineORM, data.discipline_id)
        if not discipline:
            raise HTTPException(status_code=404, detail="Discipline not found")
        partition.discipline_id = data.discipline_id

    for field in ("title", "hours", "work_types", "content"):
        value = getattr(data, field, None)
        if value is not None:
            setattr(partition, field, value)

    await db.commit()
    await db.refresh(partition)

    return DisciplinePartitionSchema(
        id=partition.id,
        discipline_id=partition.discipline_id,
        title=partition.title,
        hours=partition.hours,
        work_types=partition.work_types,
        content=partition.content,
    )


@discipline_partition_router.delete("/{partition_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_discipline_partition(partition_id: int, db: AsyncSession = Depends(get_async_db)):
    partition = await db.get(DisciplinePartitionORM, partition_id)
    if not partition:
        raise HTTPException(status_code=404, detail="Discipline partition not found")
    await db.delete(partition)
    await db.commit()


# =============================================================================
# Specialities
# =============================================================================

@speciality_router.post("", response_model=SpecialitySchema, status_code=status.HTTP_201_CREATED)
async def create_speciality(data: SpecialityCreateSchema, db: AsyncSession = Depends(get_async_db)):
    fac = await db.get(FacultyORM, data.faculty_id)
    if not fac:
        raise HTTPException(status_code=404, detail="Faculty not found")

    sp = SpecialityORM(
        title=data.title,
        faculty_id=data.faculty_id,
        lectures=data.lectures,
        practicals=data.practicals,
        total_hours=data.lectures + data.practicals,
    )
    db.add(sp)
    await db.commit()
    await db.refresh(sp)

    return SpecialitySchema(
        id=sp.id,
        title=sp.title,
        faculty_id=sp.faculty_id,
        lectures=sp.lectures,
        practicals=sp.practicals,
        total_hours=sp.total_hours,
    )


@speciality_router.get("", response_model=list[SpecialitySchema])
async def get_specialities(db: AsyncSession = Depends(get_async_db)):
    specialities = (await db.execute(select(SpecialityORM).order_by(SpecialityORM.id))).scalars().all()
    return [
        SpecialitySchema(
            id=s.id,
            title=s.title,
            faculty_id=s.faculty_id,
            lectures=s.lectures,
            practicals=s.practicals,
            total_hours=s.total_hours,
        )
        for s in specialities
    ]


@speciality_router.put("/{speciality_id}", response_model=SpecialitySchema)
async def update_speciality(speciality_id: int, data: SpecialityUpdateSchema, db: AsyncSession = Depends(get_async_db)):
    sp = await db.get(SpecialityORM, speciality_id)
    if not sp:
        raise HTTPException(status_code=404, detail="Speciality not found")

    if data.faculty_id is not None:
        fac = await db.get(FacultyORM, data.faculty_id)
        if not fac:
            raise HTTPException(status_code=404, detail="Faculty not found")
        sp.faculty_id = data.faculty_id

    if data.title is not None:
        sp.title = data.title
    if data.lectures is not None:
        sp.lectures = data.lectures
    if data.practicals is not None:
        sp.practicals = data.practicals

    sp.total_hours = (sp.lectures or 0) + (sp.practicals or 0)

    await db.commit()
    await db.refresh(sp)

    return SpecialitySchema(
        id=sp.id,
        title=sp.title,
        faculty_id=sp.faculty_id,
        lectures=sp.lectures,
        practicals=sp.practicals,
        total_hours=sp.total_hours,
    )


@speciality_router.delete("/{speciality_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_speciality(speciality_id: int, db: AsyncSession = Depends(get_async_db)):
    sp = await db.get(SpecialityORM, speciality_id)
    if not sp:
        raise HTTPException(status_code=404, detail="Speciality not found")
    await db.delete(sp)
    await db.commit()


# =============================================================================
# Roles
# =============================================================================

@role_router.get("", response_model=list[RoleSchema])
async def get_roles(db: AsyncSession = Depends(get_async_db)):
    roles = (await db.execute(select(RoleORM).order_by(RoleORM.id))).scalars().all()
    return [RoleSchema(id=r.id, title=r.title, value=r.value) for r in roles]


# =============================================================================
# Study Program: document builder + exports
# =============================================================================

async def build_program_document(db: AsyncSession, program_id: int) -> dict:
    result = await db.execute(
        select(StudyProgramORM, DisciplineORM)
        .join(DisciplineORM, StudyProgramORM.discipline_id == DisciplineORM.id)
        .where(StudyProgramORM.id == program_id)
    )
    row = result.first()
    if not row:
        raise HTTPException(status_code=404, detail="Study program not found")

    program, discipline = row

    parts = (
        await db.execute(
            select(DisciplinePartitionORM)
            .where(DisciplinePartitionORM.discipline_id == discipline.id)
            .order_by(DisciplinePartitionORM.id)
        )
    ).scalars().all()

    partitions = [
        {
            "id": pt.id,
            "title": pt.title,
            "hours": pt.hours,
            "work_types": pt.work_types,
            "content": pt.content,
        }
        for pt in parts
    ]

    try:
        exported_at = datetime.now(ZoneInfo("Asia/Irkutsk")).strftime("%d.%m.%Y %H:%M:%S")
    except Exception:
        exported_at = datetime.now().strftime("%d.%m.%Y %H:%M:%S")

    return {
        "id": program.id,
        "discipline": discipline.title,
        "goals": program.goals,
        "objectives": program.objectives,
        "competencies": program.competencies,
        "requirements": program.requirements,
        "placement": program.placement,
        "work_types": program.work_types,
        "literature": program.literature,
        "partitions": partitions,
        "status": getattr(program, "status", None),
        "assigned_teacher_id": getattr(program, "assigned_teacher_id", None),
        "exported_at": exported_at, 
    }


def _export_program_xlsx_bytes(doc: dict) -> io.BytesIO:
    wb = Workbook()

    ws1 = wb.active
    ws1.title = "Программа"
    ws1.append(["Дисциплина", doc["discipline"]])
    ws1.append(["Дата и время экспорта", doc.get("exported_at", "")])  # ✅
    ws1.append(["Цели", doc.get("goals") or ""])
    ws1.append(["Задачи", doc.get("objectives") or ""])
    ws1.append(["Компетенции", doc.get("competencies") or ""])
    ws1.append(["Требования", doc.get("requirements") or ""])
    ws1.append(["Место", doc.get("placement") or ""])
    ws1.append(["Виды работ", doc.get("work_types") or ""])
    ws1.append(["Литература", doc.get("literature") or ""])

    ws2 = wb.create_sheet("Разделы")
    ws2.append(["№", "Раздел", "Часы", "Виды занятий", "Содержание"])
    for pt in doc["partitions"]:
        ws2.append([pt["id"], pt["title"], pt["hours"], pt["work_types"], pt["content"]])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


PDF_FONT = PDF_FONT              
PDF_FONT_BOLD = globals().get("PDF_FONT_BOLD", PDF_FONT) 

def _export_program_pdf_bytes(doc: dict) -> io.BytesIO:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4

    LEFT = 50
    RIGHT = 50
    TOP = 60
    BOTTOM = 60
    MAX_WIDTH = width - LEFT - RIGHT

    TITLE_SIZE = 18
    H_SIZE = 14
    TEXT_SIZE = 12

    LEADING = 16        
    H_LEADING = 18       
    GAP_SMALL = 8
    GAP_MED = 12
    GAP_BIG = 18

    y = height - TOP

    def new_page():
        nonlocal y
        c.showPage()
        y = height - TOP

    def ensure_space(min_y: int = BOTTOM):
        nonlocal y
        if y < min_y:
            new_page()

    def draw_wrapped(
        text: str,
        *,
        x: int = LEFT,
        font_name: str = PDF_FONT,
        font_size: int = TEXT_SIZE,
        leading: int = LEADING,
        max_width: int = None,
        space_after: int = 0
    ):
        nonlocal y
        if text is None:
            text = ""
        if max_width is None:
            max_width = MAX_WIDTH - (x - LEFT)

        c.setFont(font_name, font_size)
        lines = simpleSplit(str(text), font_name, font_size, max_width)

        for ln in lines:
            ensure_space()
            c.drawString(x, y, ln)
            y -= leading

        y -= space_after

    def heading(num: int, title: str):
        """Заголовок секции."""
        nonlocal y
        ensure_space(BOTTOM + 40)
        y -= GAP_SMALL
        c.setFont(PDF_FONT_BOLD, H_SIZE)
        c.drawString(LEFT, y, f"{num}. {title}")
        y -= H_LEADING
        y -= GAP_SMALL

    def spacer(px: int):
        nonlocal y
        y -= px

    c.setFont(PDF_FONT_BOLD, TITLE_SIZE)
    ensure_space(BOTTOM + 60)
    c.drawCentredString(width / 2, y, "УЧЕБНАЯ ПРОГРАММА ДИСЦИПЛИНЫ")
    y -= 26

    c.setFont(PDF_FONT, 13)
    discipline_title = doc.get("discipline", "")
    c.drawCentredString(width / 2, y, str(discipline_title))
    y -= GAP_BIG
    c.setFont(PDF_FONT, 10)
    c.drawCentredString(width / 2, y, f"Дата и время экспорта: {doc.get('exported_at', '')}")
    y -= GAP_BIG

    ensure_space(BOTTOM + 20)
    c.setLineWidth(0.7)
    c.line(LEFT, y, width - RIGHT, y)
    y -= GAP_BIG

    heading(1, "Цели дисциплины")
    draw_wrapped(doc.get("goals") or "", font_size=TEXT_SIZE, space_after=GAP_MED)

    heading(2, "Задачи дисциплины")
    draw_wrapped(doc.get("objectives") or "", font_size=TEXT_SIZE, space_after=GAP_MED)

    heading(3, "Компетенции")
    draw_wrapped(doc.get("competencies") or "", font_size=TEXT_SIZE, space_after=GAP_MED)

    heading(4, "Требования")
    draw_wrapped(doc.get("requirements") or "", font_size=TEXT_SIZE, space_after=GAP_MED)

    heading(5, "Место дисциплины в структуре ООП")
    draw_wrapped(doc.get("placement") or "", font_size=TEXT_SIZE, space_after=GAP_MED)

    heading(6, "Виды работ")
    draw_wrapped(doc.get("work_types") or "", font_size=TEXT_SIZE, space_after=GAP_MED)

    heading(7, "Разделы дисциплины")
    partitions = doc.get("partitions") or []
    if not partitions:
        draw_wrapped("Разделы не указаны.", font_size=TEXT_SIZE, space_after=GAP_MED)
    else:
        for pt in partitions:
            # Буллет с “висячим” отступом
            title = pt.get("title", "")
            hours = pt.get("hours", "")
            wt = pt.get("work_types", "")
            bullet = f"• {title} ({hours} ч; {wt})"

            draw_wrapped(
                bullet,
                x=LEFT + 10,
                font_name=PDF_FONT_BOLD,
                font_size=TEXT_SIZE,
                leading=LEADING,
                max_width=MAX_WIDTH - 10,
                space_after=2
            )

            content = (pt.get("content") or "").strip()
            if content:
                draw_wrapped(
                    content,
                    x=LEFT + 28,
                    font_name=PDF_FONT,
                    font_size=TEXT_SIZE,
                    leading=LEADING,
                    max_width=MAX_WIDTH - 28,
                    space_after=GAP_SMALL
                )
            else:
                spacer(GAP_SMALL)

        spacer(GAP_MED)

    heading(8, "Литература")
    draw_wrapped(doc.get("literature") or "", font_size=TEXT_SIZE, space_after=0)

   
    c.setFont(PDF_FONT, 9)
    c.drawRightString(width - RIGHT, 30, "Стр. 1")  # если нужно — убери

    c.save()
    buf.seek(0)
    return buf


def _export_program_docx_bytes(doc: dict) -> io.BytesIO:
    d = Document()

    section = d.sections[0]
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.0)

    style = d.styles["Normal"]
    style.font.name = "Times New Roman"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    style.font.size = Pt(12)

    pf = style.paragraph_format
    pf.line_spacing = 1.15
    pf.space_before = Pt(0)
    pf.space_after = Pt(6)
    pf.first_line_indent = Cm(0.75)

    def set_heading_style(paragraph, size_pt: int, bold: bool = True, space_before=10, space_after=6):
        """Подправить стиль заголовка, который вернул add_heading."""
        r = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
        r.font.name = "Times New Roman"
        r._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        r.font.size = Pt(size_pt)
        r.bold = bold
        paragraph.paragraph_format.space_before = Pt(space_before)
        paragraph.paragraph_format.space_after = Pt(space_after)
        paragraph.paragraph_format.first_line_indent = Cm(0)  # у заголовков без красной строки

    def add_section_title(num: int, title: str):
        p = d.add_heading(f"{num}. {title}", level=2)
        set_heading_style(p, size_pt=14, bold=True, space_before=12, space_after=6)
        return p

    def add_body(text: str):
        p = d.add_paragraph(text or "")
        return p

    title = d.add_heading("УЧЕБНАЯ ПРОГРАММА ДИСЦИПЛИНЫ", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_heading_style(title, size_pt=18, bold=True, space_before=0, space_after=4)

    subtitle = d.add_paragraph(doc.get("discipline") or "")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.runs[0] if subtitle.runs else subtitle.add_run()
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(14)
    run.bold = True
    subtitle.paragraph_format.space_after = Pt(12)
    exported = d.add_paragraph(f"Дата и время экспорта: {doc.get('exported_at', '')}")
    exported.alignment = WD_ALIGN_PARAGRAPH.CENTER
    exported.paragraph_format.space_after = Pt(12)
    exported.paragraph_format.first_line_indent = Cm(0)
   


    add_section_title(1, "Цели дисциплины")
    add_body(doc.get("goals") or "")

    add_section_title(2, "Задачи дисциплины")
    add_body(doc.get("objectives") or "")

    add_section_title(3, "Компетенции")
    add_body(doc.get("competencies") or "")

    add_section_title(4, "Требования")
    add_body(doc.get("requirements") or "")

    add_section_title(5, "Место дисциплины в структуре ООП")
    add_body(doc.get("placement") or "")

    add_section_title(6, "Виды работ")
    add_body(doc.get("work_types") or "")

    add_section_title(7, "Разделы дисциплины")

    partitions = doc.get("partitions") or []
    if not partitions:
        p = d.add_paragraph("Разделы не указаны.")
        p.paragraph_format.first_line_indent = Cm(0.75)
    else:
  
        for pt in partitions:
            pt_title = pt.get("title", "")
            hours = pt.get("hours", "")
            wt = pt.get("work_types", "")
            header_text = f"{pt_title} — {hours} ч ({wt})"


            bullet = d.add_paragraph(header_text, style="List Bullet")
            bullet.paragraph_format.space_before = Pt(4)
            bullet.paragraph_format.space_after = Pt(2)
            bullet.paragraph_format.first_line_indent = Cm(0) 

            if bullet.runs:
                bullet.runs[0].bold = True
                bullet.runs[0].font.size = Pt(12)

            content = (pt.get("content") or "").strip()
            if content:
                p = d.add_paragraph(content)
                p.paragraph_format.left_indent = Cm(0.8)
                p.paragraph_format.first_line_indent = Cm(0.75)
                p.paragraph_format.space_after = Pt(6)

    add_section_title(8, "Литература")
    add_body(doc.get("literature") or "")


    buf = io.BytesIO()
    d.save(buf)
    buf.seek(0)
    return buf


# =============================================================================
# Study Programs CRUD + actions + exports endpoints
# =============================================================================

@study_program_router.post("", response_model=StudyProgramSchema, status_code=status.HTTP_201_CREATED)
async def create_study_program(
    data: StudyProgramCreateSchema,
    db: AsyncSession = Depends(get_async_db),
):
    discipline = await db.get(DisciplineORM, data.discipline_id)
    if not discipline:
        raise HTTPException(status_code=404, detail="Discipline not found")

    teacher = None
    if data.assigned_teacher_id is not None:
        teacher = await db.get(UserORM, data.assigned_teacher_id)
        if not teacher:
            raise HTTPException(status_code=404, detail="Teacher not found")

    program = StudyProgramORM(
        discipline_id=data.discipline_id,
        goals=data.goals,
        objectives=data.objectives,
        competencies=data.competencies,
        requirements=data.requirements,
        placement=data.placement,
        work_types=data.work_types,
        literature=data.literature,
        assigned_teacher_id=(teacher.id if teacher else None),
        status=("assigned" if teacher else "draft"),
    )

    db.add(program)
    try:
        await db.commit()
    except IntegrityError:
        await db.rollback()
        raise HTTPException(status_code=400, detail="Study program for this discipline already exists")

    await db.refresh(program)
    return _to_program_schema(program)


@study_program_router.get("", response_model=list[StudyProgramResponseSchema])
async def get_study_programs(db: AsyncSession = Depends(get_async_db)):
    result = await db.execute(
        select(StudyProgramORM, DisciplineORM, UserORM)
        .join(DisciplineORM, StudyProgramORM.discipline_id == DisciplineORM.id)
        .outerjoin(UserORM, UserORM.id == StudyProgramORM.assigned_teacher_id)
        .order_by(StudyProgramORM.id)
    )
    rows = result.all()
    return [_to_program_response_schema(program, discipline, teacher) for program, discipline, teacher in rows]


@study_program_router.get("/by-discipline/{discipline_id}", response_model=StudyProgramResponseSchema)
async def get_study_program_by_discipline(discipline_id: int, db: AsyncSession = Depends(get_async_db)):
    result = await db.execute(
        select(StudyProgramORM, DisciplineORM, UserORM)
        .join(DisciplineORM, StudyProgramORM.discipline_id == DisciplineORM.id)
        .outerjoin(UserORM, UserORM.id == StudyProgramORM.assigned_teacher_id)
        .where(StudyProgramORM.discipline_id == discipline_id)
    )
    row = result.first()
    if not row:
        raise HTTPException(status_code=404, detail="Study program not found for this discipline")

    program, discipline, teacher = row
    return _to_program_response_schema(program, discipline, teacher)


@study_program_router.get("/{program_id}", response_model=StudyProgramResponseSchema)
async def get_study_program(program_id: int, db: AsyncSession = Depends(get_async_db)):
    row = await _get_program_joined(db, program_id)
    if not row:
        raise HTTPException(status_code=404, detail="Study program not found")

    program, discipline, teacher = row
    return _to_program_response_schema(program, discipline, teacher)

@study_program_router.put("/{program_id}", response_model=StudyProgramSchema)
async def update_study_program(
    program_id: int,
    data: StudyProgramUpdateSchema,
    db: AsyncSession = Depends(get_async_db),
):
    program = await db.get(StudyProgramORM, program_id)
    if not program:
        raise HTTPException(status_code=404, detail="Study program not found")

    patch = data.model_dump(exclude_unset=True)

    # 1) discipline
    if "discipline_id" in patch and patch["discipline_id"] is not None:
        discipline = await db.get(DisciplineORM, patch["discipline_id"])
        if not discipline:
            raise HTTPException(status_code=404, detail="Discipline not found")
        program.discipline_id = patch["discipline_id"]

    # 2) assigned_teacher_id + автостатусы
    if "assigned_teacher_id" in patch:
        if patch["assigned_teacher_id"] is None:
            program.assigned_teacher_id = None

        
            if program.status in ("assigned", "submitted"):
                program.status = "draft"

        else:
            teacher = await db.get(UserORM, patch["assigned_teacher_id"])
            if not teacher:
                raise HTTPException(status_code=404, detail="Teacher not found")

            program.assigned_teacher_id = teacher.id

            if program.status == "draft":
                program.status = "assigned"

  
    if "status" in patch and patch["status"] is not None:
        new_status = patch["status"]
        current_status = program.status

        allowed_statuses = {"draft", "assigned", "submitted", "approved"}
        if new_status not in allowed_statuses:
            raise HTTPException(status_code=400, detail="Invalid status value")

        if new_status == "approved":
            if current_status != "submitted":
                raise HTTPException(
                    status_code=400,
                    detail="Program can be approved only from 'submitted' status",
                )

     
            if program.assigned_teacher_id is None:
                raise HTTPException(
                    status_code=400,
                    detail="Assign a teacher before approving the program",
                )

            program.status = "approved"

       
        elif new_status == "submitted":
            if current_status not in ("draft", "assigned"):
                raise HTTPException(
                    status_code=400,
                    detail="Program can be submitted only from 'draft' or 'assigned'",
                )
            program.status = "submitted"

   
        elif new_status == "draft":
            program.status = "draft"

        elif new_status == "assigned":
            if program.assigned_teacher_id is None:
                raise HTTPException(
                    status_code=400,
                    detail="Assign a teacher before setting status to 'assigned'",
                )
            program.status = "assigned"


    for field in (
        "goals",
        "objectives",
        "competencies",
        "requirements",
        "placement",
        "work_types",
        "literature",
    ):
        if field in patch and patch[field] is not None:
            setattr(program, field, patch[field])

    await db.commit()
    await db.refresh(program)
    return _to_program_schema(program)


@study_program_router.delete("/{program_id}", status_code=status.HTTP_204_NO_CONTENT)
async def delete_study_program(program_id: int, db: AsyncSession = Depends(get_async_db)):
    program = await db.get(StudyProgramORM, program_id)
    if not program:
        raise HTTPException(status_code=404, detail="Study program not found")
    await db.delete(program)
    await db.commit()


@study_program_router.post("/{program_id}/assign-teacher", response_model=StudyProgramResponseSchema)
async def assign_teacher_to_program(
    program_id: int,
    payload: AssignTeacherRequestSchema,
    db: AsyncSession = Depends(get_async_db),
):
    program = await db.get(StudyProgramORM, program_id)
    if not program:
        raise HTTPException(status_code=404, detail="Study program not found")

    teacher = await db.get(UserORM, payload.teacher_id)
    if not teacher:
        raise HTTPException(status_code=404, detail="Teacher not found")

    program.assigned_teacher_id = teacher.id
    program.status = "assigned"

    await db.commit()
    await db.refresh(program)

    discipline = await db.get(DisciplineORM, program.discipline_id)
    if not discipline:
        raise HTTPException(status_code=500, detail="Discipline missing for program")

    return _to_program_response_schema(program, discipline, teacher)


@study_program_router.post("/{program_id}/send-for-approval", response_model=StudyProgramResponseSchema)
async def send_program_for_approval(program_id: int, db: AsyncSession = Depends(get_async_db)):
    row = await _get_program_joined(db, program_id)
    if not row:
        raise HTTPException(status_code=404, detail="Study program not found")

    program, discipline, teacher = row

    program.status = "submitted"
    await db.commit()
    await db.refresh(program)

    return _to_program_response_schema(program, discipline, teacher)


@study_program_router.get("/{program_id}/document", response_model=StudyProgramDocumentSchema)
async def get_study_program_document(program_id: int, db: AsyncSession = Depends(get_async_db)):
    return await build_program_document(db, program_id)


@study_program_router.get("/{program_id}/export/xlsx")
async def export_study_program_xlsx(program_id: int, db: AsyncSession = Depends(get_async_db)):
    doc = await build_program_document(db, program_id)
    buf = _export_program_xlsx_bytes(doc)
    filename = f"study_program_{program_id}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@study_program_router.get("/{program_id}/export/pdf")
async def export_study_program_pdf(program_id: int, db: AsyncSession = Depends(get_async_db)):
    doc = await build_program_document(db, program_id)
    buf = _export_program_pdf_bytes(doc)
    filename = f"study_program_{program_id}.pdf"
    return StreamingResponse(
        buf,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@study_program_router.get("/{program_id}/export/docx")
async def export_study_program_docx(program_id: int, db: AsyncSession = Depends(get_async_db)):
    doc = await build_program_document(db, program_id)
    buf = _export_program_docx_bytes(doc)
    filename = f"study_program_{program_id}.docx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

@router.get("/me", response_model=UserSchema)
async def me(user: UserSchema = Depends(get_current_user)):
    return user

# =============================================================================
# Include routers into main university router
# =============================================================================

router.include_router(department_router)
router.include_router(user_router)
router.include_router(faculty_router)
router.include_router(study_plan_router)
router.include_router(discipline_router)
router.include_router(discipline_partition_router)
router.include_router(speciality_router)
router.include_router(study_direction_router)
router.include_router(study_program_router)
router.include_router(role_router)

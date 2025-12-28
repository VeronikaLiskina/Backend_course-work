
from pydantic import ConfigDict

from typing import List, Literal, Optional 
from src.api.schemas.base import BaseRequest

from pydantic import Field
class BaseSchema(BaseRequest):
    model_config = ConfigDict(from_attributes=True)


class UserCreateSchema(BaseSchema):
    full_name: str
    username: str
    password: str
    role_id: int | None = Field(default=None, alias="roleId")


class UserSchema(BaseSchema):
    id: int
    full_name: str
    username: str
    role_id: int | None = Field(default=None, alias="roleId")


class UserUpdateSchema(BaseSchema):
    full_name: str | None = None
    username: str | None = None
    role_id: int | None = Field(default=None, alias="roleId")


class DepartmentBaseSchema(BaseSchema):
    title: str
    head_user_id: int


class DepartmentCreateSchema(DepartmentBaseSchema):
    pass


class DepartmentUpdateSchema(BaseSchema):
    title: str | None = None
    head_user_id: int | None = None


class DepartmentSchema(DepartmentBaseSchema):
    id: int
    head_user: UserSchema | None = None

    class Config:
        from_attributes = True


class DisciplineShortSchema(BaseSchema):
    id: int
    title: str



class DisciplineCreateSchema(BaseSchema):
    title: str
    hours: int
    department_id: int
    teacher_id: int


class DisciplineUpdateSchema(BaseSchema):
    title: str | None = None
    hours: int | None = None
    department_id: int | None = None
    teacher_id: int | None = None


class DisciplineSchema(BaseSchema):
    id: int
    title: str
    hours: int
    department_id: int
    teacher_id: int


class TeacherDisciplineSchema(BaseSchema):
    id: int
    user_id: int
    discipline_id: int
    user: UserSchema | None = None
    discipline: DisciplineSchema | None = None


class FacultyCreateSchema(BaseSchema):
    title: str
    head_user_id: int | None = None


class FacultyUpdateSchema(BaseSchema):
    title: str | None = None
    head_user_id: int | None = None


class FacultySchema(BaseSchema):
    id: int
    title: str
    head_user_id: int | None
    head_user: UserSchema | None = None


class DisciplinePartitionCreateSchema(BaseSchema):
    discipline_id: int
    title: str
    hours: int
    work_types: str
    content: str


class DisciplinePartitionUpdateSchema(BaseSchema):
    title: str | None = None
    discipline_id: int | None = None
    hours: int | None = None
    work_types: str | None = None
    content: str | None = None


class DisciplinePartitionSchema(BaseSchema):
    id: int
    discipline_id: Optional[int] = None 
    title: str
    hours: int
    work_types: str
    content: str


class SpecialityCreateSchema(BaseSchema):
    title: str
    faculty_id: int
    lectures: int
    practicals: int
    total_hours: int


class SpecialityUpdateSchema(BaseSchema):
    title: str | None = None
    faculty_id: int | None = None
    lectures: int | None = None
    practicals: int | None = None
    total_hours: int | None = None


class SpecialitySchema(BaseSchema):
    id: int
    title: str
    faculty_id: int
    lectures: int
    practicals: int
    total_hours: int
    faculty_id: int | None = None


class StudyDirectionCreateSchema(BaseSchema):
    title: str
    speciality_id: int


class StudyDirectionUpdateSchema(BaseSchema):
    title: str | None = None
    speciality_id: int | None = None


class StudyDirectionSchema(BaseSchema):
    id: int
    title: str
    speciality_id: int



class StudyPlanCreateSchema(BaseSchema):
    year: str
    education_form: str
    speciality_id: int
    discipline_id: int
    semester: int
    lecture_hours: int = 0
    practical_hours: int = 0
    laboratory_hours: int = 0
    consultation_hours: int = 0


class StudyPlanUpdateSchema(BaseSchema):
    year: str | None = None
    education_form: str | None = None
    speciality_id: int | None = None
    discipline_id: int | None = None
    semester: int | None = None
    lecture_hours: int | None = None
    practical_hours: int | None = None
    laboratory_hours: int | None = None
    consultation_hours: int | None = None


class StudyPlanSchema(BaseSchema):
    id: int
    year: str
    education_form: str
    speciality_id: int
    discipline_id: int
    semester: int
    lecture_hours: int
    practical_hours: int
    laboratory_hours: int
    consultation_hours: int
    total_hours: int


class WorkloadRowSchema(BaseSchema):
    id: int
    discipline_id: int
    discipline: str
    semester: int
    lecture_hours: int
    practical_hours: int
    laboratory_hours: int
    consultation_hours: int
    total_hours: int

class VolumeSchema(BaseSchema):
    year: str
    education_form: str
    semester: int
    lecture_hours: int
    practical_hours: int
    laboratory_hours: int
    consultation_hours: int
    total_hours: int

class PartitionSchema(BaseSchema):
    id: int
    discipline_id: int | None = None
    title: str
    hours: int
    work_types: str
    content: str



class RoleSchema(BaseSchema):
    id: int
    title: str
    value:str


class AssignedTeacherSchema(BaseSchema):
    id: int
    full_name: str


class AssignTeacherRequestSchema(BaseSchema):
    teacher_id: int



class StudyProgramCreateSchema(BaseSchema):
    discipline_id: int
    goals: str
    objectives: str
    competencies: str
    requirements: str
    placement: str
    work_types: str
    literature: str


    assigned_teacher_id: Optional[int] = None


class StudyProgramUpdateSchema(BaseSchema):
    discipline_id: Optional[int] = None

    goals: Optional[str] = None
    objectives: Optional[str] = None
    competencies: Optional[str] = None
    requirements: Optional[str] = None
    placement: Optional[str] = None
    work_types: Optional[str] = None
    literature: Optional[str] = None

    assigned_teacher_id: Optional[int] = None
    status: Optional[Literal["draft", "assigned", "submitted","approved"]] = None


class StudyProgramSchema(BaseSchema):
    id: int
    discipline_id: int
    goals: str
    objectives: str
    competencies: str
    requirements: str
    placement: str
    work_types: str
    literature: str

    assigned_teacher_id: Optional[int] = None
    status: str = "draft"



class StudyProgramResponseSchema(BaseSchema):
    id: int
    discipline: str

    goals: str
    objectives: str
    competencies: str
    requirements: str
    placement: str
    work_types: str
    literature: str

    status: str = "draft"
    assigned_teacher: Optional[AssignedTeacherSchema] = None

class StudyProgramDocumentSchema(BaseSchema):
    id: int
    discipline: str
    goals: str
    objectives: str
    competencies: str
    requirements: str
    placement: str
    work_types: str
    literature: str

    partitions: List[PartitionSchema] = Field(default_factory=list)

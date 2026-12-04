from pydantic import BaseModel, EmailStr, Field, ConfigDict


class EmployeeCreate(BaseModel):
    name: str = Field(description="Name of the Employee",min_length = 2, max_length = 100)
    email: EmailStr
    age: int = Field(description=  "Age of the employee", ge = 18, le = 100)
    department: str = Field(description = "Department of the employee", min_length = 2, max_length = 40)
    salary: int = Field(description = "Salary of the employee", ge=0)


class EmployeeUpdate(BaseModel):
    name: str | None = Field(default = None, description = "Name of the Employee", min_length = 2, max_length =100)
    email: EmailStr | None = None
    age: int = Field(default =None, description = "Age of the employee", ge=18, le =100)
    department: str | None = Field(default = None, description=  "Department of the employee", min_length =2, max_length = 40)
    salary: int | None = Field(default=None, description = "Salary of the employee", ge=0)


class EmployeeResponse(BaseModel):
    id: int
    name: str
    email: EmailStr
    department:str
    salary: int

    model_config = ConfigDict(from_attributes =True)


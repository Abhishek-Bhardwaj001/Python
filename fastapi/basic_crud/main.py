from fastapi import FastAPI, Depends, HTTPException, status
import pandas as pd

from database import engine
from sqlalchemy import text
from database import engine, Base, get_db
import models, schema, crud


app = FastAPI(
    title="Employee Management API",
    description="Basic CRUD API using FastAPI and PostgreSQL",
    version="1.0.0"
)


@app.get("/")
def home():
    return {"message": "Employee API is running"}


# CREATE EMPLOYEE
@app.post(
    "/employees",
    response_model=schema.EmployeeResponse,
    status_code=status.HTTP_201_CREATED
)
def create_employee(
    employee: schema.EmployeeCreate,
    db: Session = Depends(get_db)
):
    return crud.create_employee(db, employee)


# READ ALL EMPLOYEES
@app.get(
    "/employees",
    response_model=list[schema.EmployeeResponse]
)
def read_employees(
    skip: int = 0,
    limit: int = 100,
    db: Session = Depends(get_db)
):
    if skip < 0 or limit < 1 or limit > 100:
        raise HTTPException(
            status_code=400,
            detail="Invalid pagination parameters"
        )

    return crud.get_employees(db, skip, limit)


# READ ONE EMPLOYEE
@app.get(
    "/employees/{employee_id}",
    response_model=schema.EmployeeResponse
)
def read_employee(
    employee_id: int,
    db: Session = Depends(get_db)
):
    return crud.get_employee(db, employee_id)


# UPDATE EMPLOYEE (PARTIAL UPDATE)
@app.patch(
    "/employees/{employee_id}",
    response_model=schema.EmployeeResponse
)
def update_employee(
    employee_id: int,
    employee: schema.EmployeeUpdate,
    db: Session = Depends(get_db)
):
    return crud.update_employee(db, employee_id, employee)


# DELETE EMPLOYEE
@app.delete("/employees/{employee_id}")
def remove_employee(
    employee_id: int,
    db: Session = Depends(get_db)
):
    return crud.delete_employee(db, employee_id)
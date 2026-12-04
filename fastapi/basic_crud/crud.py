from sqlalchemy.orm import Session
from sqlalchemy.exc import IntegrityError
from fastapi import HTTPException


import models, schema


def create_employee(db: Session, employee: Schema.EmployeeCreate):
    db_employee = models.Employee(**employee.model_dump())

    db.add(db_employee)

    try:
        db.commit()
        db.refresh(db_employee)
    
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail = "Employee With this email already Exists"
        )
    return db_employee


def get_employees(db:Session, skip: int = 0, limit: int = 100):

    return (
        db.query(models.Employee)
        .offset(skip)
        .limit(limit)
        .all()
    )


def get_employee(db:Session, employee_id:int):

    employee = (
        db.query(models.Employee)
        .filter(models.Employee.id ==employee_id)
        .first()
    )

    if employee is None:
        raise HTTPException(
            status_code = 404,
            detail = "Employee Not Found"
        )
    return employee


def update_employee(db: Session, employee_id: int, employee_data: Schema.EmployeeUpdate):
    employee = get_employee(db, employee_id)

    update_data = employee_data.model_dump(exclude_unset = True)

    if any(update_data.get(field) is None for field in ("name", "email") if field in update_data):
        raise HTTPException(
            status_code =422,
            detail = "Name and email cannot be NULL"
        )
    
    for key, value in update_data.items():
        setattr(employee, key, value)
    
    try:
        db.commit()
        db.refresh(employee)
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail = "Email already exists or database constraint violated"
        )
    
    return employee


def delete_employee(db: Session, employee_id: int):

    employee = get_employee(db, employee_id)

    db.delete(employee)
    db.commit()

    return {"message": "Employee deleted successfully"}
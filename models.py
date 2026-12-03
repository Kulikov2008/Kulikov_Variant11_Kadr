from dataclasses import dataclass
from datetime import date
from typing import Optional

@dataclass
class Department:
    id: Optional[int] = None
    name: str = ""
    description: Optional[str] = None

@dataclass
class Position:
    id: Optional[int] = None
    title: str = ""
    salary: float = 0.0

@dataclass
class Employee:
    id: Optional[int] = None
    full_name: str = ""
    phone: Optional[str] = None
    email: Optional[str] = None
    hire_date: Optional[date] = None
    position_title: Optional[str] = None
    department_name: Optional[str] = None
    salary: Optional[float] = None
    order_number: Optional[str] = None

@dataclass
class Movement:
    id: Optional[int] = None
    work_book_id: Optional[int] = None
    movement_type: str = ""
    movement_date: Optional[date] = None
    order_number: Optional[str] = None
    comments: Optional[str] = None
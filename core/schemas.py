from typing import Literal
from pydantic import BaseModel, Field, field_validator

class TestCase(BaseModel):
    id: str
    requirement_id: str = "UNSPECIFIED"
    title: str
    preconditions: str = ""
    steps: list[str] = Field(min_length=1)
    test_data: str = ""
    expected_result: str
    priority: Literal["High", "Medium", "Low"] = "Medium"
    test_type: Literal["Positive", "Negative", "Boundary", "Other"] = "Other"
    actual_result: str = ""
    status: Literal["Passed", "Failed", "Blocked", "Not Run"] = "Not Run"

    @field_validator("steps")
    @classmethod
    def nonempty_steps(cls, value):
        cleaned = [str(x).strip() for x in value if str(x).strip()]
        if not cleaned: raise ValueError("Потрібен хоча б один крок")
        return cleaned

class GenerationResult(BaseModel):
    test_cases: list[TestCase]
    generation_time_seconds: float
    raw_response: str = ""

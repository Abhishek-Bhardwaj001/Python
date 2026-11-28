from pydantic import BaseModel
class payload_schema(BaseModel):
    Pclass:int
    Sex: int
    Age: int
    SibSp: int
    Parch: int
    Fare: int
    Embarked: int



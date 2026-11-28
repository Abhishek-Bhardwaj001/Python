from fastapi import FastAPI
import pandas as pd
from schema import payload_schema
from model_services import model
app = FastAPI(title="Titanic Prediction App",
description = "Titanic Survival Model Prediction",
version="0.0.1")

from fastapi.middleware.cors import CORSMiddleware

app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:5173"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)
@app.get("/health")

def health_check():
    return {"status": "Ok"}


@app.post("/predict")

def predict(payload: payload_schema):
    print(payload)
    input_data = pd.DataFrame([payload.model_dump()])
    predictions = model.predict(input_data)
    print(int(predictions[0]))
    return {
        "prediction": int(predictions[0])
    }

import { useState } from "react";
import { predictPassenger } from "../services/api";
function PassengerForm() {
    const [age, setAge] = useState<number>(0);
    const [pclass, setPvalue] = useState<number>(0);
    const [sex, setSex] = useState<number>(0);
    const [sibsp, setSibsp] = useState<number>(0);
    const [parch, setParch] = useState<number>(0);
    const [fair, setFare] = useState<number>(0);
    const [embarked, setEmbarked] = useState<number>(0);
    const [prediction, setPrediction] = useState<number | null>(null);
    const handleSubmit = async() => {
    const payload = {
            Pclass:pclass,
            Sex: sex,
            Age: age,
            SibSp: sibsp,
            Parch: parch,
            Fare: fair,
            Embarked: embarked
    };
 try {
    const result = await predictPassenger(payload);

    console.log("API result:", result);

   setPrediction(Number(result.prediction));
}
catch (error) {
    console.error(error);
}
    };
    return (
        <div>
            <label>Passenger Age</label>
            <
                input
                type = "number"
                value = {age}
                onChange = {(e) =>setAge(Number(e.target.value))}    
            />
            <label>Passenger Class</label>
            <
                input
                type = "number"
                value = {pclass}
                onChange = {(p) =>setPvalue(Number(p.target.value))}
                />
            <label>Gender</label>
            <
                input
                type = "number"
                value= {sex}
                onChange={(s) =>setSex(Number(s.target.value))}
                />
            <label>Number of Siblings/Spouse</label>
            <
                input
                type="number"
                value={sibsp}
                onChange={(b) =>setSibsp(Number(b.target.value))}
                />
            <label>Number of Parents</label>
            <
                input
                type = "number"
                value = {parch}
                onChange = {(a)=>setParch(Number(a.target.value))}
                />
            <label>Total Fair</label>
            <
                input
                type = "number"
                value={fair}
                onChange={(f)=>setFare(Number(f.target.value))}
                />
            <label>Embarked</label>
            <
                input
                type = "number"
                value={embarked}
                onChange={(em)=>setEmbarked(Number(em.target.value))}
                />
            <button onClick={handleSubmit}>
                Predict Survival
            </button>
            <h3>Raw Prediction: {String(prediction)}</h3>

            <h2>
                {prediction === 1
                    ? "Passenger Survived"
                    : prediction === 0
                    ? "Passenger Did Not Survive"
                    : "Waiting for prediction..."}
            </h2>
        </div>
    );
}

   
    
    
   
export default PassengerForm
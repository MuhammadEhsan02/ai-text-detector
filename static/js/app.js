const inputText = document.getElementById("inputText");
const analyzeButton = document.getElementById("analyzeButton");
const clearButton = document.getElementById("clearButton");
const message = document.getElementById("message");

const finalLabel = document.getElementById("finalLabel");
const finalMessage = document.getElementById("finalMessage");
const statCharacters = document.getElementById("statCharacters");
const statWords = document.getElementById("statWords");
const statSentences = document.getElementById("statSentences");

const classicalModel = document.getElementById("classicalModel");
const classicalPrediction = document.getElementById("classicalPrediction");
const classicalConfidenceText = document.getElementById("classicalConfidenceText");
const classicalConfidenceBar = document.getElementById("classicalConfidenceBar");

const transformerModel = document.getElementById("transformerModel");
const transformerPrediction = document.getElementById("transformerPrediction");
const transformerConfidenceText = document.getElementById("transformerConfidenceText");
const transformerConfidenceBar = document.getElementById("transformerConfidenceBar");

function setMessage(text, type) {
    message.textContent = text;
    message.className = `message ${type || ""}`.trim();
}

function formatConfidence(value) {
    if (value === null || value === undefined) {
        return "Not available";
    }
    return `${Number(value).toFixed(2)}%`;
}

function setConfidenceBar(element, value) {
    const width = value === null || value === undefined ? 0 : Math.max(0, Math.min(100, Number(value)));
    element.style.width = `${width}%`;
}

function renderModelResult(prefix, result) {
    const modelElement = prefix === "classical" ? classicalModel : transformerModel;
    const predictionElement = prefix === "classical" ? classicalPrediction : transformerPrediction;
    const confidenceElement = prefix === "classical" ? classicalConfidenceText : transformerConfidenceText;
    const barElement = prefix === "classical" ? classicalConfidenceBar : transformerConfidenceBar;

    modelElement.textContent = result.model_name || "Model unavailable";
    if (!result.available) {
        predictionElement.textContent = "Unavailable";
        confidenceElement.textContent = "Confidence: Not available";
        setConfidenceBar(barElement, 0);
        return;
    }

    predictionElement.textContent = result.prediction || "Unable to classify";
    confidenceElement.textContent = `Confidence: ${formatConfidence(result.confidence)}`;
    setConfidenceBar(barElement, result.confidence);
}

function resetResults() {
    finalLabel.textContent = "Not analyzed";
    finalMessage.textContent = "Enter text and run analysis.";
    statCharacters.textContent = "0";
    statWords.textContent = "0";
    statSentences.textContent = "0";
    renderModelResult("classical", { available: false, model_name: "Model not loaded" });
    renderModelResult("transformer", { available: false, model_name: "Model not loaded" });
}

async function analyzeText() {
    const text = inputText.value.trim();
    if (!text) {
        setMessage("Please enter text for analysis.", "error");
        return;
    }

    analyzeButton.disabled = true;
    analyzeButton.textContent = "Analyzing";
    setMessage("Analysis in progress.", "");

    try {
        const response = await fetch("/predict", {
            method: "POST",
            headers: {
                "Content-Type": "application/json"
            },
            body: JSON.stringify({ text })
        });

        const data = await response.json();
        if (!response.ok || data.status !== "success") {
            throw new Error(data.message || "Prediction failed.");
        }

        statCharacters.textContent = data.input_stats.characters;
        statWords.textContent = data.input_stats.words;
        statSentences.textContent = data.input_stats.sentences;

        renderModelResult("classical", data.classical);
        renderModelResult("transformer", data.transformer);

        finalLabel.textContent = data.final_decision.label;
        finalMessage.textContent = data.final_decision.message;
        setMessage("Analysis complete.", "success");
    } catch (error) {
        setMessage(error.message || "Prediction failed. Please try again.", "error");
    } finally {
        analyzeButton.disabled = false;
        analyzeButton.textContent = "Analyze Text";
    }
}

analyzeButton.addEventListener("click", analyzeText);

clearButton.addEventListener("click", () => {
    inputText.value = "";
    setMessage("", "");
    resetResults();
});

resetResults();

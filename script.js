const fileInput = document.getElementById("fileInput");
const fromFormat = document.getElementById("fromFormat");
const toFormat = document.getElementById("toFormat");
const convertBtn = document.getElementById("convertBtn");

const conversionMap = {
    pdf: ["docx", "txt", "html"],
    docx: ["pdf", "txt", "html"],
    txt: ["pdf", "docx"],
    png: ["jpg", "webp", "bmp", "pdf"],
    jpg: ["png", "webp", "bmp", "pdf"],
    jpeg: ["png", "webp", "bmp", "pdf"],
    webp: ["jpg", "png"],
    bmp: ["png", "jpg"],
    mp4: ["avi", "mov", "mkv", "mp3"],
    mov: ["mp4", "avi"],
    avi: ["mp4"],
    mp3: ["wav", "aac", "flac"],
    wav: ["mp3", "aac"],
    xlsx: ["csv", "pdf"],
    csv: ["xlsx", "pdf"],
    pptx: ["pdf"],
    html: ["pdf", "docx"]
};

// Update formats when file is selected
fileInput.addEventListener("change", function () {
    const file = this.files[0];
    if (!file) {
        return;
    }
    const extension = file.name.split(".").pop().toLowerCase();
    
    fromFormat.innerHTML = "";
    toFormat.innerHTML = "";
    
    const option = document.createElement("option");
    option.text = extension.toUpperCase();
    option.value = extension;
    fromFormat.appendChild(option);
    
    if (conversionMap[extension]) {
        conversionMap[extension].forEach(function (type) {
            const output = document.createElement("option");
            output.text = type.toUpperCase();
            output.value = type;
            toFormat.appendChild(output);
        });
        convertBtn.disabled = false;
    } else {
        const output = document.createElement("option");
        output.text = "No Supported Conversion";
        toFormat.appendChild(output);
        convertBtn.disabled = true;
    }
    
    // Clear status
    hideStatus();
});

// Create status elements dynamically if not present
let statusDiv = document.getElementById("statusMessage");
if (!statusDiv) {
    statusDiv = document.createElement("div");
    statusDiv.id = "statusMessage";
    statusDiv.style.marginTop = "20px";
    statusDiv.style.padding = "15px";
    statusDiv.style.borderRadius = "8px";
    statusDiv.style.textAlign = "center";
    statusDiv.style.fontWeight = "500";
    statusDiv.style.display = "none";
    document.querySelector(".upload-card").appendChild(statusDiv);
}

function showStatus(message, type) {
    statusDiv.innerHTML = message;
    statusDiv.style.display = "block";
    if (type === "success") {
        statusDiv.style.background = "#D1FAE5";
        statusDiv.style.color = "#065F46";
        statusDiv.style.border = "1px solid #A7F3D0";
    } else if (type === "error") {
        statusDiv.style.background = "#FEE2E2";
        statusDiv.style.color = "#991B1B";
        statusDiv.style.border = "1px solid #FCA5A5";
    } else {
        statusDiv.style.background = "#DBEAFE";
        statusDiv.style.color = "#1E40AF";
        statusDiv.style.border = "1px solid #BFDBFE";
    }
}

function hideStatus() {
    statusDiv.style.display = "none";
}

convertBtn.addEventListener("click", function () {
    const file = fileInput.files[0];
    if (!file) {
        showStatus("Please select a file first.", "error");
        return;
    }
    
    const target = toFormat.value;
    if (!target || target === "No Supported Conversion") {
        showStatus("No supported output format selected.", "error");
        return;
    }
    
    const formData = new FormData();
    formData.append("file", file);
    formData.append("toFormat", target);
    
    convertBtn.disabled = true;
    showStatus("Converting file... Please wait.", "info");
    
    fetch("/convert", {
        method: "POST",
        body: formData
    })
    .then(response => {
        if (!response.ok) {
            return response.json().then(err => { throw new Error(err.error || "Conversion failed"); });
        }
        return response.json();
    })
    .then(data => {
        convertBtn.disabled = false;
        showStatus(`🎉 Conversion successful! <a href="${data.download_url}" style="color: #1E40AF; text-decoration: underline; font-weight: bold;" download>Download Converted File</a>`, "success");
    })
    .catch(error => {
        convertBtn.disabled = false;
        showStatus(`❌ Error: ${error.message}`, "error");
    });
});
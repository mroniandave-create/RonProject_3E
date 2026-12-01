"use strict";

function formatSize(bytes) {
    if (bytes < 1024) { return bytes + " B"; }
    if (bytes < 1048576) { return (bytes / 1024).toFixed(1) + " KB"; }
    return (bytes / 1048576).toFixed(2) + " MB";
}

function baseName(name) {
    return name.replace(/\.[^.]+$/, "");
}

function setStatus(id, message) {
    document.getElementById(id).textContent = message;
}

function showDownload(id, blob, filename) {
    const area = document.getElementById(id);
    const url = URL.createObjectURL(blob);

    const button = document.createElement("button");
    button.type = "button";
    button.className = "download-button";
    button.textContent = "Download " + filename + " (" + formatSize(blob.size) + ")";

    button.addEventListener("click", function () {
        const link = document.createElement("a");
        link.href = url;
        link.download = filename;
        document.body.appendChild(link);
        link.click();
        link.remove();
    });

    area.textContent = "";
    area.appendChild(button);
}

if (window.pdfjsLib) {
    pdfjsLib.GlobalWorkerOptions.workerSrc =
        "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
}

function pageToLines(textContent) {
    const rows = new Map();

    textContent.items.forEach(function (item) {
        if (!item.str.trim()) {
            return;
        }
        const y = Math.round(item.transform[5]);
        if (!rows.has(y)) {
            rows.set(y, []);
        }
        rows.get(y).push({ x: item.transform[4], text: item.str });
    });

    return Array.from(rows.keys())
        .sort(function (a, b) { return b - a; })
        .map(function (y) {
            return rows.get(y)
                .sort(function (a, b) { return a.x - b.x; })
                .map(function (piece) { return piece.text; })
                .join(" ");
        });
}

async function pdfToDocx(file) {
    const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
    const children = [];
    let foundText = false;

    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
        setStatus("pdf-status", "Reading page " + pageNum + " of " + pdf.numPages + "...");
        const page = await pdf.getPage(pageNum);
        const lines = pageToLines(await page.getTextContent());

        if (lines.length > 0) {
            foundText = true;
        }

        lines.forEach(function (line) {
            children.push(new docx.Paragraph({ children: [new docx.TextRun(line)] }));
        });

        if (pageNum < pdf.numPages) {
            children.push(new docx.Paragraph({ children: [new docx.PageBreak()] }));
        }
    }

    if (!foundText) {
        throw new Error("No text found. This PDF may be a scan.");
    }

    return docx.Packer.toBlob(new docx.Document({ sections: [{ children: children }] }));
}

document.getElementById("pdf-form").addEventListener("submit", async function (event) {
    event.preventDefault();
    const file = document.getElementById("pdf-input").files[0];
    document.getElementById("pdf-download").textContent = "";

    try {
        const blob = await pdfToDocx(file);
        showDownload("pdf-download", blob, baseName(file.name) + ".docx");
        setStatus("pdf-status", "Done! Your Word file is ready.");
    } catch (error) {
        setStatus("pdf-status", "Conversion failed: " + error.message);
    }
});

document.getElementById("word-form").addEventListener("submit", async function (event) {
    event.preventDefault();
    const file = document.getElementById("word-input").files[0];
    document.getElementById("word-download").textContent = "";

    try {
        setStatus("word-status", "Converting...");
        const result = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
        if (!result.value.trim()) {
            throw new Error("No text found in this document.");
        }

        const pdf = new window.jspdf.jsPDF({ unit: "pt", format: "a4" });
        const margin = 56;
        const lineHeight = 16;
        const pageHeight = pdf.internal.pageSize.getHeight();
        const textWidth = pdf.internal.pageSize.getWidth() - margin * 2;
        let y = margin;

        pdf.setFont("helvetica", "normal");
        pdf.setFontSize(11);

        result.value.split("\n").forEach(function (paragraph) {
            pdf.splitTextToSize(paragraph || " ", textWidth).forEach(function (line) {
                if (y > pageHeight - margin) {
                    pdf.addPage();
                    y = margin;
                }
                pdf.text(line, margin, y);
                y += lineHeight;
            });
        });

        showDownload("word-download", pdf.output("blob"), baseName(file.name) + ".pdf");
        setStatus("word-status", "Done! Your PDF is ready.");
    } catch (error) {
        setStatus("word-status", "Conversion failed: " + error.message);
    }
});

document.getElementById("image-quality").addEventListener("input", function (event) {
    document.getElementById("quality-value").textContent = event.target.value;
});

async function compressImage(file, quality, maxWidth) {
    const bitmap = await createImageBitmap(file);
    const scale = Math.min(1, maxWidth / bitmap.width);
    const canvas = document.createElement("canvas");
    canvas.width = Math.round(bitmap.width * scale);
    canvas.height = Math.round(bitmap.height * scale);

    const context = canvas.getContext("2d");
    context.fillStyle = "#ffffff";
    context.fillRect(0, 0, canvas.width, canvas.height);
    context.drawImage(bitmap, 0, 0, canvas.width, canvas.height);

    return new Promise(function (resolve, reject) {
        canvas.toBlob(function (blob) {
            if (blob) {
                resolve(blob);
            } else {
                reject(new Error("Could not compress this image."));
            }
        }, "image/jpeg", quality);
    });
}

document.getElementById("image-form").addEventListener("submit", async function (event) {
    event.preventDefault();
    const file = document.getElementById("image-input").files[0];
    const quality = Number(document.getElementById("image-quality").value) / 100;
    const maxWidth = Number(document.getElementById("image-width").value);
    document.getElementById("image-download").textContent = "";

    try {
        setStatus("image-status", "Compressing...");
        const blob = await compressImage(file, quality, maxWidth);
        showDownload("image-download", blob, baseName(file.name) + "-compressed.jpg");

        if (blob.size >= file.size) {
            setStatus("image-status", "Done, but it is not smaller (" + formatSize(file.size) + " to " + formatSize(blob.size) + "). Try a lower quality or width.");
        } else {
            const saved = Math.round((1 - blob.size / file.size) * 100);
            setStatus("image-status", "Done! " + formatSize(file.size) + " to " + formatSize(blob.size) + " (" + saved + "% smaller).");
        }
    } catch (error) {
        setStatus("image-status", "Compression failed: " + error.message);
    }
});

document.getElementById("zip-form").addEventListener("submit", async function (event) {
    event.preventDefault();
    const files = Array.from(document.getElementById("zip-input").files);
    document.getElementById("zip-download").textContent = "";

    try {
        setStatus("zip-status", "Creating ZIP...");
        const zip = new JSZip();
        const used = new Set();
        let originalSize = 0;

        files.forEach(function (file, index) {
            const name = used.has(file.name) ? (index + 1) + "-" + file.name : file.name;
            used.add(name);
            zip.file(name, file);
            originalSize += file.size;
        });

        const blob = await zip.generateAsync({
            type: "blob",
            compression: "DEFLATE",
            compressionOptions: { level: 9 }
        });

        showDownload("zip-download", blob, "archive.zip");
        setStatus("zip-status", "Done! " + files.length + " file(s), " + formatSize(originalSize) + " to " + formatSize(blob.size) + ".");
    } catch (error) {
        setStatus("zip-status", "ZIP failed: " + error.message);
    }
});

function pickVideoFormat() {
    if (!window.MediaRecorder) {
        return null;
    }
    const options = [
        { type: "video/webm;codecs=vp9,opus", ext: "webm" },
        { type: "video/webm;codecs=vp8,opus", ext: "webm" },
        { type: "video/webm", ext: "webm" },
        { type: "video/mp4", ext: "mp4" }
    ];
    return options.find(function (option) {
        return MediaRecorder.isTypeSupported(option.type);
    }) || null;
}

function compressVideo(file, maxHeight, videoBitrate, format, onProgress) {
    return new Promise(function (resolve, reject) {
        const url = URL.createObjectURL(file);
        const video = document.createElement("video");
        video.playsInline = true;
        video.preload = "auto";
        video.src = url;

        video.addEventListener("error", function () {
            URL.revokeObjectURL(url);
            reject(new Error("Your browser cannot read this video."));
        });

        video.addEventListener("loadedmetadata", function () {
            const scale = Math.min(1, maxHeight / video.videoHeight);
            const width = Math.max(2, Math.round(video.videoWidth * scale / 2) * 2);
            const height = Math.max(2, Math.round(video.videoHeight * scale / 2) * 2);

            const canvas = document.createElement("canvas");
            canvas.width = width;
            canvas.height = height;
            const context = canvas.getContext("2d");
            const stream = canvas.captureStream(30);

            // Route the video's sound into the recording (it is not played aloud).
            let audioContext = null;
            try {
                audioContext = new (window.AudioContext || window.webkitAudioContext)();
                const source = audioContext.createMediaElementSource(video);
                const destination = audioContext.createMediaStreamDestination();
                source.connect(destination);
                destination.stream.getAudioTracks().forEach(function (track) {
                    stream.addTrack(track);
                });
                if (audioContext.state === "suspended") {
                    audioContext.resume();
                }
            } catch (error) {
                audioContext = null;
            }

            const recorder = new MediaRecorder(stream, {
                mimeType: format.type,
                videoBitsPerSecond: videoBitrate,
                audioBitsPerSecond: 96000
            });
            const chunks = [];
            let drawing = true;

            function cleanup() {
                drawing = false;
                stream.getTracks().forEach(function (track) { track.stop(); });
                if (audioContext) { audioContext.close(); }
                URL.revokeObjectURL(url);
            }

            recorder.addEventListener("dataavailable", function (event) {
                if (event.data.size > 0) {
                    chunks.push(event.data);
                }
            });

            recorder.addEventListener("stop", function () {
                cleanup();
                resolve(new Blob(chunks, { type: format.type.split(";")[0] }));
            });

            recorder.addEventListener("error", function () {
                cleanup();
                reject(new Error("The recording failed."));
            });

            video.addEventListener("ended", function () {
                if (recorder.state !== "inactive") {
                    recorder.stop();
                }
            });

            function draw() {
                if (!drawing) {
                    return;
                }
                context.drawImage(video, 0, 0, width, height);
                if (isFinite(video.duration) && video.duration > 0) {
                    onProgress(video.currentTime / video.duration);
                }
                requestAnimationFrame(draw);
            }

            recorder.start(1000);
            video.play().then(draw).catch(function () {
                cleanup();
                reject(new Error("The browser blocked video playback."));
            });
        });
    });
}

document.getElementById("video-form").addEventListener("submit", async function (event) {
    event.preventDefault();
    const file = document.getElementById("video-input").files[0];
    const maxHeight = Number(document.getElementById("video-height").value);
    const bitrate = Number(document.getElementById("video-quality").value);
    document.getElementById("video-download").textContent = "";

    const format = pickVideoFormat();
    if (!format) {
        setStatus("video-status", "Your browser cannot record video. Try a recent Chrome, Edge, Firefox or Safari.");
        return;
    }

    try {
        setStatus("video-status", "Starting...");
        const blob = await compressVideo(file, maxHeight, bitrate, format, function (fraction) {
            setStatus("video-status", "Compressing... " + Math.round(fraction * 100) + "%. Keep this tab open and visible.");
        });

        showDownload("video-download", blob, baseName(file.name) + "-compressed." + format.ext);

        if (blob.size >= file.size) {
            setStatus("video-status", "Done, but it is not smaller (" + formatSize(file.size) + " to " + formatSize(blob.size) + "). Try a lower quality or height.");
        } else {
            const saved = Math.round((1 - blob.size / file.size) * 100);
            setStatus("video-status", "Done! " + formatSize(file.size) + " to " + formatSize(blob.size) + " (" + saved + "% smaller).");
        }
    } catch (error) {
        setStatus("video-status", "Compression failed: " + error.message);
    }
});
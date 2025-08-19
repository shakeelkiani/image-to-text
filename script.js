document.addEventListener('DOMContentLoaded', () => {
    // Set up the PDF.js worker
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.6.347/pdf.worker.min.js';

    const fileInput = document.getElementById('file-input');
    const filePreviewContainer = document.getElementById('file-preview-container');
    const extractedTextContainer = document.getElementById('extracted-text-container');
    const processBtn = document.getElementById('process-btn');
    const downloadWordBtn = document.getElementById('download-word-btn');
    const downloadExcelBtn = document.getElementById('download-excel-btn');

    fileInput.addEventListener('change', handleFileSelect);
    processBtn.addEventListener('click', processFile);
    downloadWordBtn.addEventListener('click', downloadAsWord);
    downloadExcelBtn.addEventListener('click', downloadAsExcel);

    function handleFileSelect(event) {
        const file = event.target.files[0];
        if (!file) {
            filePreviewContainer.innerHTML = '<p>No file selected.</p>';
            return;
        }

        filePreviewContainer.innerHTML = ''; // Clear previous preview

        const fileType = file.type;
        const reader = new FileReader();

        if (fileType.startsWith('image/')) {
            reader.onload = function(e) {
                const img = document.createElement('img');
                img.src = e.target.result;
                filePreviewContainer.appendChild(img);
            };
            reader.readAsDataURL(file);
        } else if (fileType === 'application/pdf') {
            const embed = document.createElement('embed');
            embed.src = URL.createObjectURL(file);
            embed.type = 'application/pdf';
            embed.width = '100%';
            embed.height = '100%';
            filePreviewContainer.appendChild(embed);
        } else {
            filePreviewContainer.innerHTML = '<p>Unsupported file type. Please upload an image or PDF.</p>';
        }

        // Reset text container and buttons
        extractedTextContainer.innerHTML = '<p>Extracted and translated text will appear here.</p>';
        downloadWordBtn.disabled = true;
        downloadExcelBtn.disabled = true;
    }

    async function processFile() {
        const file = fileInput.files[0];
        if (!file) {
            alert('Please select a file first.');
            return;
        }

        if (file.type.startsWith('image/')) {
            extractedTextContainer.innerHTML = '<p>Processing image... this may take a moment.</p>';
            try {
                const { data } = await Tesseract.recognize(
                    file,
                    'eng', // Default to English, we can add language detection later
                    {
                        logger: m => console.log(m) // Log progress
                    }
                );

                let formattedText = '';
                data.paragraphs.forEach(para => {
                    formattedText += `<p>${para.text}</p>`;
                });

                extractedTextContainer.innerHTML = formattedText;
                translateText(data.text);
            } catch (error) {
                console.error('Error during OCR processing:', error);
                extractedTextContainer.innerHTML = '<p>Sorry, something went wrong during text extraction.</p>';
            }
        } else if (file.type === 'application/pdf') {
            extractedTextContainer.innerHTML = '<p>Processing PDF... this may take a moment.</p>';
            const reader = new FileReader();
            reader.onload = async (e) => {
                const typedarray = new Uint8Array(e.target.result);
                try {
                    const pdf = await pdfjsLib.getDocument({ data: typedarray }).promise;
                    let fullText = '';
                    for (let i = 1; i <= pdf.numPages; i++) {
                        const page = await pdf.getPage(i);
                        const textContent = await page.getTextContent();
                        const pageText = textContent.items.map(item => item.str).join('\n');
                        fullText += pageText + '\n\n';
                    }
                    extractedTextContainer.innerHTML = `<p>${fullText}</p>`;
                    translateText(fullText);
                } catch (error) {
                    console.error('Error during PDF processing:', error);
                    extractedTextContainer.innerHTML = '<p>Sorry, something went wrong during PDF text extraction.</p>';
                }
            };
            reader.readAsArrayBuffer(file);
        } else {
            alert('Unsupported file type. Please upload an image or a PDF.');
        }
    }

    function downloadAsWord() {
        const textToSave = extractedTextContainer.innerText;
        if (!textToSave || textToSave.trim() === '' || textToSave.includes("text will appear here")) {
            alert('There is no text to download.');
            return;
        }

        const { Document, Packer, Paragraph } = docx;

        const paragraphs = textToSave.split('\n').map(text => new Paragraph({ text }));

        const doc = new Document({
            sections: [{
                properties: {},
                children: paragraphs,
            }],
        });

        Packer.toBlob(doc).then(blob => {
            const link = document.createElement('a');
            link.href = URL.createObjectURL(blob);
            link.download = 'translated-text.docx';
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
        });
    }

    function downloadAsExcel() {
        const textToSave = extractedTextContainer.innerText;
        if (!textToSave || textToSave.trim() === '' || textToSave.includes("text will appear here")) {
            alert('There is no text to download.');
            return;
        }

        // Create a new workbook
        const wb = XLSX.utils.book_new();

        // Create a new worksheet
        const ws = XLSX.utils.aoa_to_sheet([[textToSave]]);

        // Add the worksheet to the workbook
        XLSX.utils.book_append_sheet(wb, ws, 'Translated Text');

        // Generate the file and trigger the download
        XLSX.writeFile(wb, 'translated-text.xlsx');
    }

    async function translateText(text) {
        if (!text || text.trim() === '') {
            return;
        }

        // We will assume the user wants to translate to English.
        // The API can auto-detect the source language.
        const targetLang = 'en';
        const url = `https://api.mymemory.translated.net/get?q=${encodeURIComponent(text)}&langpair=|${targetLang}`;

        extractedTextContainer.innerHTML += '<p>Translating text...</p>';

        try {
            const response = await fetch(url);
            const data = await response.json();

            if (data.responseStatus === 200) {
                const translatedText = data.responseData.translatedText;
                // Append the translation
                extractedTextContainer.innerHTML += `<hr><p><b>Translation (to English):</b></p><p>${translatedText}</p>`;

                // Enable download buttons
                downloadWordBtn.disabled = false;
                downloadExcelBtn.disabled = false;
            } else {
                extractedTextContainer.innerHTML += '<p>Translation failed. Could not retrieve translation.</p>';
            }
        } catch (error) {
            console.error('Error during translation:', error);
            extractedTextContainer.innerHTML += '<p>Translation failed. An error occurred.</p>';
        }
    }
});

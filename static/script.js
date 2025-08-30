document.addEventListener('DOMContentLoaded', () => {
    const form = document.getElementById('pptx-form');
    const statusMessage = document.getElementById('status-message');
    const errorMessage = document.getElementById('error-message');
    const loadingIndicator = document.getElementById('loading-indicator');

    form.addEventListener('submit', async (event) => {
        event.preventDefault();

        statusMessage.textContent = '';
        statusMessage.classList.add('hidden');
        errorMessage.textContent = '';
        errorMessage.classList.add('hidden');
        loadingIndicator.classList.remove('hidden');

        const formData = new FormData();
        formData.append('inputText', document.getElementById('input-text').value);
        formData.append('guidance', document.getElementById('guidance').value)
        formData.append('llmApiKey', document.getElementById('llm-api-key').value)

        const fileInput = document.getElementById('pptx-template');
        if (fileInput.files.length > 0) {
            formData.append('pptxTemplate', fileInput.files[0]);
        } else {
            errorMessage.textContent = 'Please select a PowerPoint template file.';
            errorMessage.classList.remove('hidden');
            loadingIndicator.classList.add('hidden');
            return;
        }
        

        try {
            const response = await fetch('/generate-pptx', {
                method: 'POST',
                body: formData,
            });

            if (!response.ok) {
                const errorData = await response.json();
                throw new Error(errorData.error || `HTTP error! status: ${response.status}`)
            }

            const blob = await response.blob();
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = 'generates_presentation.pptx';
            document.body.appendChild(a);
            a.click();
            a.remove();
            window.URL.revokeObjectURL(url);

            statusMessage.textContent = 'Presentation generated successfullt! Downloading...';
            statusMessage.classList.remove('hidden');

        } catch (error) {
            console.error('Error:', error);
            errorMessage.textContent = `Error: ${error.message}. Please check your inputs and API key.`;
            errorMessage.classList.remove('hidden');

        } finally {
            loadingIndicator.classList.add('hidden');
        }
    });
});
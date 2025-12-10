document.addEventListener("DOMContentLoaded", () => {
    const form = document.getElementById("uploadForm");
    const zipFileInput = document.getElementById("zipFileInput");
    const submitButton = document.getElementById("submitButton");
    const progressContainer = document.getElementById("progressContainer");
    const progressBar = document.getElementById("progress");
    const statusMessage = document.getElementById("statusMessage");

    form.addEventListener("submit", async (e) => {
        e.preventDefault();

        // Validar que se haya seleccionado un archivo
        if (!zipFileInput.files || zipFileInput.files.length === 0) {
            alert("Por favor, selecciona un archivo ZIP.");
            return;
        }

        // Mostrar barra de progreso y ocultar botón
        submitButton.disabled = true;
        submitButton.textContent = "Procesando...";
        progressContainer.style.display = "block";

        // Reiniciar barra y mensaje
        progressBar.style.width = "0%";
        statusMessage.textContent = "Procesando archivos...";

        // Simular progreso (solo para UX; real depende del backend)
        let progress = 0;
        const interval = setInterval(() => {
            progress += Math.floor(Math.random() * 10) + 5; // Progreso más natural
            if (progress > 95) progress = 95; // Dejar espacio para respuesta real
            progressBar.style.width = `${progress}%`;
        }, 300);

        const formData = new FormData();
        formData.append("zip_file", zipFileInput.files[0]);

        try {
            const response = await fetch("/", {
                method: "POST",
                body: formData,
            });

            clearInterval(interval); // Detener simulación

            if (response.ok && response.headers.get("Content-Type")?.startsWith("application/zip")) {
                // Descargar el ZIP
                const blob = await response.blob();
                const url = window.URL.createObjectURL(blob);
                const a = document.createElement("a");
                a.href = url;
                a.download = "Facturas_Organizadas_files";
                document.body.appendChild(a);
                a.click();
                a.remove();
                window.URL.revokeObjectURL(url);

                // ✅ Éxito total
                progressBar.style.width = "100%";
                statusMessage.textContent = "✅ ¡Listo! Archivo organizado y descargado.";
                submitButton.textContent = "Procesar y Descargar";
                submitButton.disabled = false;
            } else {
                // Error del servidor o respuesta no-ZIP
                const errorText = await response.text().catch(() => "Error desconocido");
                console.error("Error del servidor:", errorText);
                progressBar.style.width = "0%";
                statusMessage.textContent = "❌ Error al procesar. ¿El ZIP contiene XML/PDF?";
                submitButton.disabled = false;
                submitButton.textContent = "Reintentar";
            }
        } catch (error) {
            clearInterval(interval);
            console.error("Error en la solicitud:", error);
            progressBar.style.width = "0%";
            statusMessage.textContent = "⚠️ Error de conexión. ¿Está el servidor activo?";
            submitButton.disabled = false;
            submitButton.textContent = "Reintentar";
        }
    });
});
async function cargarDatos() {
    try {
        const response = await fetch("indicadores.json", { cache: "no-store" });
        if (!response.ok) throw new Error("indicadores.json HTTP " + response.status);
        const data = await response.json();

        // ... R1, R2, R3/R4 con try/catch individuales ...

        // R6: aislado para que un fallo no detenga R8/R9/R11
        try {
            await inicializarR6(data);
        } catch (errR6) {
            console.error("Error en R6:", errR6);
            // R6 queda en 0, pero el resto sigue
        }

        // R8, R9, R11...
    } catch (error) {
        console.error("Error general:", error);
        document.getElementById("fecha").textContent = "Error al cargar los datos.";
    }
}

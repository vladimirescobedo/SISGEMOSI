# 🇵🇪 Matemáticas Divertidas Perú (Alineado al CNEB)

Plataforma educativa interactiva, gamificada y altamente animada para la enseñanza de las matemáticas en primaria, fundamentada en el **Currículo Nacional de la Educación Básica (CNEB)** del Perú y el enfoque pedagógico **CRA (Concreto - Pictórico - Abstracto)**.

---

## 📚 Estructura Curricular y Módulos

| Módulo | Ciclo / Grado | Competencia CNEB | Contexto Peruano | Enfoque Pedagógico |
| :--- | :--- | :--- | :--- | :--- |
| **1. La Bodega de don Mateo** | Ciclo III (2.° grado) | 1. Cantidad | Bodega de barrio | Suma aditiva con recta numérica, monedas de soles y canje a billete de S/ 10 (Chabuca Granda). |
| **2. La Balanza de Huancayo** | Ciclo III (2.° grado) | 2. Regularidad | Feria dominical | Balanza interactiva de 2 platillos ($a + \_ = b$). |
| **3. La Ruta del Mototaxi** | Ciclo III (1.° y 2.°) | 3. Forma y Movimiento | Calles de Iquitos | Desplazamientos espaciales, croquis y cuerpos geométricos. |
| **4. El Censo de Alpacas** | Ciclo III (2.° grado) | 4. Gestión de Datos | Puno / Altiplano | Tablas de palotes, barras y noción seguro/imposible. |
| **5. El Pastel de Doña Rosa** | Ciclo IV (3.° y 4.°) | 1. Cantidad | Picantería Arequipeña | Fracciones homogéneas, medios, cuartos y octavos. |
| **6. Los Telares de Cusco** | Ciclo IV (3.° y 4.°) | 2. Regularidad | Chinchero | Patrones multiplicativos y tablas de doble entrada. |
| **7. Tienda de Artesanías** | Ciclo V (5.° y 6.°) | 1. Cantidad | Ayacucho | Porcentajes (25%, 50%), descuentos y decimales. |
| **8. Arquitectos de Caral** | Ciclo V (5.° y 6.°) | 3. Forma y Espacio | Caral / Kuélap | Volumen con cubos unitarios ($u^3$) y prismas rectos. |
| **9. Líneas de Nazca** | Ciclo V (5.° y 6.°) | 3. Forma y Espacio | Pampas de Nazca | Simetría, transformaciones y plano cartesiano. |

---

## 🚀 Cómo ejecutar en VS Code

### Opción 1: Con Live Server (Sin necesidad de instalar nada)
1. Abre la carpeta `matematica-pe/` en VS Code.
2. Haz clic derecho sobre `index.html`.
3. Selecciona **"Open with Live Server"**.
4. ¡Listo! Se abrirá automáticamente en tu navegador predeterminado.

### Opción 2: Con Vite (Desarrollo rápido)
```bash
cd matematica-pe
npm install
npm run dev
```

---

## 🧩 Componentes Reutilizables Implementados

- **`SoundEngine.js`**: Efectos de sonido procedurales (monedas cayendo, campana de acierto, caja registradora, ventilación) generados con `Web Audio API` y síntesis de voz en español peruano con `Web Speech API`. 100% offline.
- **`NumberLine.js`**: Recta numérica animada con ficha de cuy saltarín, marcas numéricas del 0 al 15 y saltos paso a paso con sonido.
- **`CoinTray.js`**: Sistema de monedas nacionales (S/ 1 y S/ 2 soles) con soporte para arrastrar y soltar (Drag & Drop) y toques táctiles para tablets escolares.
- **`DiagnosticEngine.js`**: Motor de retroalimentación constructiva que orienta el aprendizaje ante faltantes, excesos o canjes de decena.
- **`BodegaGame.js`**: Orquestador de la misión "La Bodega de don Mateo", cubriendo las 3 fases del enfoque CRA.

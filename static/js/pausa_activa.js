(function () {
    "use strict";

    const list = document.getElementById("pausaGameList");
    const panel = document.getElementById("pausaGamePanel");
    const title = document.getElementById("pausaGameTitle");
    const hint = document.getElementById("pausaGameHint");
    const controls = document.getElementById("pausaGameControls");
    const board = document.getElementById("pausaGameBoard");
    const status = document.getElementById("pausaGameStatus");
    const backButton = document.getElementById("pausaBackButton");
    const gameCards = Array.from(document.querySelectorAll("[data-game]"));
    let activeCleanup = [];

    const gameDetails = {
        minas: ["Buscaminas", "Clic para abrir · clic derecho para marcar una mina"],
        sudoku: ["Sudoku rápido", "Completa las casillas vacías con números del 1 al 9"],
        nonograma: ["Nonograma", "Pulsa las casillas que deben quedar pintadas y comprueba"],
        wordle: ["Wordle", "Escribe una palabra de cinco letras · tienes seis intentos"],
        hanoi: ["Torre de Hanoi", "Selecciona una torre de origen y luego el destino"],
        watersort: ["Ordenar colores", "Selecciona un tubo de origen y otro de destino"],
        dino: ["Salto de obstáculos", "Pulsa espacio o haz clic para saltar"],
        flappy: ["Vuelo tranquilo", "Pulsa espacio o haz clic para impulsarte"],
        snake: ["Snake", "Usa las flechas del teclado para cambiar de dirección"],
        simon: ["Simón dice", "Observa la secuencia y repítela en el tablero"],
        memory: ["Memoria", "Encuentra las ocho parejas de símbolos"],
        burocrata: ["Firma de expedientes", "Sella expedientes y compra mejoras para tu oficina"],
        "2048": ["2048", "Usa las flechas del teclado o desliza sobre el tablero"]
    };

    function setStatus(message, kind) {
        status.className = `alert alert-${kind || "info"} py-2 mb-3`;
        status.textContent = message;
    }

    function newRound() {
        answer = words[Math.floor(Math.random() * words.length)];
        guesses = [];
        finished = false;
        input.value = "";
        render();
        setStatus("Nueva ronda. Adivina la palabra de cinco letras.", "info");
        input.focus();
    }

    function addCleanup(callback) {
        activeCleanup.push(callback);
    }

    function clearGame() {
        activeCleanup.forEach(function (callback) {
            callback();
        });
        activeCleanup = [];
        controls.replaceChildren();
        board.replaceChildren();
    }

    function makeButton(label, callback, className) {
        const element = document.createElement("button");
        element.type = "button";
        element.className = className || "btn btn-outline-primary btn-sm";
        element.textContent = label;
        element.addEventListener("click", callback);
        return element;
    }

    function openGame(gameId) {
        const details = gameDetails[gameId];
        if (!details) return;
        clearGame();
        list.hidden = true;
        panel.hidden = false;
        title.textContent = details[0];
        hint.textContent = details[1];
        setStatus("Elige una actividad tranquila y vuelve a tu trabajo cuando quieras.", "info");
        const games = {
            minas: initMines,
            sudoku: initSudoku,
            nonograma: initNonogram,
            wordle: initWordle,
            hanoi: initHanoi,
            watersort: initWaterSort,
            dino: initDino,
            flappy: initFlappy,
            snake: initSnake,
            simon: initSimon,
            memory: initMemory,
            burocrata: initBureaucrat,
            "2048": init2048
        };
        games[gameId]();
    }

    function returnToList() {
        clearGame();
        panel.hidden = true;
        list.hidden = false;
    }

    gameCards.forEach(function (card) {
        card.addEventListener("click", function () {
            openGame(card.dataset.game);
        });
    });
    backButton.addEventListener("click", returnToList);

    function initMines() {
        const width = 9;
        const mineCount = 10;
        let cells = [];
        let firstMove = true;
        let finished = false;
        controls.appendChild(makeButton("Nueva partida", reset, "btn btn-primary btn-sm"));

        function reset() {
            firstMove = true;
            finished = false;
            cells = Array.from({ length: width * width }, function () {
                return { mine: false, open: false, flagged: false, count: 0 };
            });
            board.className = "pausa-game-board pausa-grid pausa-mine-grid";
            setStatus("Busca las casillas seguras. Evita las minas.", "info");
            render();
        }

        function placeMines(safeIndex) {
            const candidates = cells.map(function (_, index) {
                return index;
            }).filter(function (index) {
                return index !== safeIndex;
            });
            for (let i = candidates.length - 1; i > 0; i--) {
                const j = Math.floor(Math.random() * (i + 1));
                [candidates[i], candidates[j]] = [candidates[j], candidates[i]];
            }
            candidates.slice(0, mineCount).forEach(function (index) {
                cells[index].mine = true;
            });
            cells.forEach(function (cell, index) {
                if (!cell.mine) cell.count = neighbors(index).filter(i => cells[i].mine).length;
            });
        }

        function neighbors(index) {
            const row = Math.floor(index / width);
            const col = index % width;
            const output = [];
            for (let y = Math.max(0, row - 1); y <= Math.min(width - 1, row + 1); y++) {
                for (let x = Math.max(0, col - 1); x <= Math.min(width - 1, col + 1); x++) {
                    if (y !== row || x !== col) output.push(y * width + x);
                }
            }
            return output;
        }

        function reveal(index) {
            if (finished || cells[index].open || cells[index].flagged) return;
            if (firstMove) {
                placeMines(index);
                firstMove = false;
            }
            if (cells[index].mine) {
                finished = true;
                cells.forEach(cell => { if (cell.mine) cell.open = true; });
                setStatus("Encontraste una mina. Puedes iniciar otra partida cuando quieras.", "warning");
                render();
                return;
            }
            const pending = [index];
            while (pending.length) {
                const current = pending.pop();
                const cell = cells[current];
                if (cell.open || cell.flagged || cell.mine) continue;
                cell.open = true;
                if (cell.count === 0) neighbors(current).forEach(function (near) {
                    if (!cells[near].open) pending.push(near);
                });
            }
            const safeOpened = cells.filter(cell => cell.open && !cell.mine).length;
            if (safeOpened === cells.length - mineCount) {
                finished = true;
                setStatus("¡Muy bien! Encontraste todas las casillas seguras.", "success");
            }
            render();
        }

        function render() {
            board.replaceChildren();
            cells.forEach(function (cell, index) {
                const button = document.createElement("button");
                button.type = "button";
                button.className = "pausa-cell";
                button.setAttribute("aria-label", cell.open ? (cell.mine ? "Mina" : `Casilla ${cell.count}`) : `Casilla ${index + 1}`);
                if (cell.open) {
                    button.classList.add("is-open");
                    if (cell.mine) {
                        button.classList.add("is-mine");
                        button.textContent = "✹";
                    } else {
                        button.textContent = cell.count ? String(cell.count) : "";
                        if (cell.count) button.style.color = ["", "#0d6efd", "#198754", "#dc3545", "#6610f2"][cell.count] || "#343a40";
                    }
                } else if (cell.flagged) {
                    button.textContent = "⚑";
                    button.setAttribute("aria-label", `Bandera ${index + 1}`);
                }
                button.disabled = finished;
                button.addEventListener("click", () => reveal(index));
                button.addEventListener("contextmenu", function (event) {
                    event.preventDefault();
                    if (finished || cell.open) return;
                    cell.flagged = !cell.flagged;
                    render();
                });
                board.appendChild(button);
            });
        }

        reset();
    }

    function initSudoku() {
        const puzzle = [
            [5, 3, 0, 0, 7, 0, 0, 0, 0],
            [6, 0, 0, 1, 9, 5, 0, 0, 0],
            [0, 9, 8, 0, 0, 0, 0, 6, 0],
            [8, 0, 0, 0, 6, 0, 0, 0, 3],
            [4, 0, 0, 8, 0, 3, 0, 0, 1],
            [7, 0, 0, 0, 2, 0, 0, 0, 6],
            [0, 6, 0, 0, 0, 0, 2, 8, 0],
            [0, 0, 0, 4, 1, 9, 0, 0, 5],
            [0, 0, 0, 0, 8, 0, 0, 7, 9]
        ];
        let inputs = [];
        controls.appendChild(makeButton("Comprobar", check, "btn btn-success btn-sm"));
        controls.appendChild(makeButton("Reiniciar", reset, "btn btn-outline-secondary btn-sm"));
        board.className = "pausa-game-board pausa-grid pausa-sudoku-grid";
        puzzle.forEach(function (row, r) {
            row.forEach(function (value, c) {
                const input = document.createElement("input");
                input.type = "text";
                input.inputMode = "numeric";
                input.maxLength = 1;
                input.className = "pausa-cell";
                input.setAttribute("aria-label", `Fila ${r + 1}, columna ${c + 1}`);
                input.value = value || "";
                input.readOnly = Boolean(value);
                input.dataset.row = String(r);
                input.dataset.col = String(c);
                input.addEventListener("input", function () {
                    input.value = input.value.replace(/[^1-9]/g, "").slice(0, 1);
                });
                inputs.push(input);
                board.appendChild(input);
            });
        });
        setStatus("Completa el tablero. Cada fila, columna y cuadro de 3 × 3 debe contener del 1 al 9.", "info");

        function reset() {
            inputs.forEach(function (input, index) {
                const value = puzzle[Math.floor(index / 9)][index % 9];
                input.value = value || "";
            });
            setStatus("Tablero reiniciado. Completa las casillas vacías.", "info");
        }

        function check() {
            const values = Array.from({ length: 9 }, (_, r) =>
                Array.from({ length: 9 }, (_, c) => Number(inputs[r * 9 + c].value) || 0));
            const complete = values.every(row => row.every(value => value >= 1 && value <= 9));
            const validGroup = group => new Set(group).size === 9 && group.every(value => value >= 1 && value <= 9);
            const rowsOk = values.every(validGroup);
            const colsOk = values.every((_, c) => validGroup(values.map(row => row[c])));
            const boxesOk = [0, 3, 6].every(r0 => [0, 3, 6].every(c0 => {
                const valuesInBox = [];
                for (let r = r0; r < r0 + 3; r++) {
                    for (let c = c0; c < c0 + 3; c++) valuesInBox.push(values[r][c]);
                }
                return validGroup(valuesInBox);
            }));
            if (complete && rowsOk && colsOk && boxesOk) setStatus("¡Sudoku resuelto correctamente!", "success");
            else setStatus("Aún hay casillas vacías o números repetidos. Sigue probando.", "warning");
        }
    }

    function initNonogram() {
        const solution = [
            [0, 1, 1, 1, 0],
            [1, 1, 1, 1, 1],
            [1, 1, 0, 1, 1],
            [0, 1, 1, 1, 0],
            [0, 0, 1, 0, 0]
        ];
        const marked = Array.from({ length: 5 }, () => Array(5).fill(false));
        controls.appendChild(makeButton("Comprobar", check, "btn btn-success btn-sm"));
        controls.appendChild(makeButton("Limpiar", reset, "btn btn-outline-secondary btn-sm"));
        board.className = "pausa-game-board";
        const clues = document.createElement("p");
        clues.className = "text-center small text-muted mb-2";
        const rowClues = solution.map(runs);
        const colClues = Array.from({ length: 5 }, (_, c) => runs(solution.map(row => row[c])));
        clues.textContent = `Pistas de filas: ${rowClues.map(clue => clue.join(",") || "0").join("  |  ")}.  Pistas de columnas: ${colClues.map(clue => clue.join(",") || "0").join("  |  ")}`;
        board.appendChild(clues);
        const grid = document.createElement("div");
        grid.className = "pausa-grid pausa-nono-grid";
        const cells = [];
        solution.forEach(function (row, r) {
            row.forEach(function (_, c) {
                const cell = document.createElement("button");
                cell.type = "button";
                cell.className = "pausa-cell";
                cell.setAttribute("aria-label", `Fila ${r + 1}, columna ${c + 1}`);
                cell.addEventListener("click", function () {
                    marked[r][c] = !marked[r][c];
                    cell.classList.toggle("is-filled", marked[r][c]);
                    cell.setAttribute("aria-pressed", String(marked[r][c]));
                });
                cells.push(cell);
                grid.appendChild(cell);
            });
        });
        board.appendChild(grid);
        setStatus("Usa las pistas que indican cuántas casillas consecutivas se pintan en cada fila y columna.", "info");

        function reset() {
            marked.forEach(row => row.fill(false));
            cells.forEach(cell => {
                cell.classList.remove("is-filled");
                cell.setAttribute("aria-pressed", "false");
            });
            setStatus("Tablero limpiado. Sigue las pistas de filas y columnas.", "info");
        }

        function runs(values) {
            const result = [];
            let count = 0;
            values.forEach(function (value) {
                if (value) count++;
                else if (count) {
                    result.push(count);
                    count = 0;
                }
            });
            if (count) result.push(count);
            return result;
        }

        function check() {
            const correct = solution.every((row, r) => row.every((value, c) => Boolean(value) === marked[r][c]));
            setStatus(correct ? "¡Nonograma resuelto!" : "Todavía no coincide con las pistas. Revisa las filas y columnas.", correct ? "success" : "warning");
        }
    }

    function initWordle() {
        const words = ["PAUSA", "JUEGO", "LIBRO", "NUBES", "PLANO", "CAMPO", "SELLO", "CIELO", "FIRMA", "PUNTO", "CALMA", "SALUD"];
        let answer = words[Math.floor(Math.random() * words.length)];
        let guesses = [];
        let finished = false;
        const rows = document.createElement("div");
        const input = document.createElement("input");
        input.type = "text";
        input.maxLength = 5;
        input.autocomplete = "off";
        input.className = "form-control form-control-sm text-uppercase";
        input.setAttribute("aria-label", "Palabra de cinco letras");
        input.style.maxWidth = "180px";
        input.addEventListener("input", () => { input.value = input.value.replace(/[^a-záéíóúüñ]/gi, "").toLocaleUpperCase().slice(0, 5); });
        controls.append(input, makeButton("Probar palabra", submit, "btn btn-primary btn-sm"), makeButton("Nueva ronda", newRound, "btn btn-outline-secondary btn-sm"));
        rows.className = "mt-3";
        board.replaceChildren(rows);
        setStatus("Cada intento muestra letras correctas, presentes o ausentes.", "info");
        render();
        input.focus();

        function submit() {
            const guess = input.value.toLocaleUpperCase();
            if (finished) return;
            if (guess.length !== 5) {
                setStatus("Escribe exactamente cinco letras.", "warning");
                input.focus();
                return;
            }
            guesses.push(guess);
            input.value = "";
            render();
            if (guess === answer) {
                finished = true;
                setStatus("¡Correcto! Adivinaste la palabra.", "success");
            } else if (guesses.length === 6) {
                finished = true;
                setStatus(`Se acabaron los intentos. La palabra era ${answer}. Inicia otra ronda cuando quieras.`, "warning");
            } else {
                setStatus(`Intento ${guesses.length} de 6.`, "info");
                input.focus();
            }
        }

        input.addEventListener("keydown", event => {
            if (event.key === "Enter") submit();
        });

        function render() {
            rows.replaceChildren();
            for (let i = 0; i < 6; i++) {
                const row = document.createElement("div");
                row.className = "pausa-wordle-row";
                const guess = guesses[i] || "";
                const remaining = answer.split("");
                const marks = Array(5).fill("pausa-wordle-absent");
                for (let j = 0; j < guess.length; j++) {
                    if (guess[j] === answer[j]) {
                        marks[j] = "pausa-wordle-correct";
                        remaining[j] = "";
                    }
                }
                for (let j = 0; j < guess.length; j++) {
                    if (marks[j] !== "pausa-wordle-correct") {
                        const found = remaining.indexOf(guess[j]);
                        if (found >= 0) {
                            marks[j] = "pausa-wordle-present";
                            remaining[found] = "";
                        }
                    }
                }
                for (let j = 0; j < 5; j++) {
                    const cell = document.createElement("span");
                    cell.className = `pausa-wordle-cell ${guess ? marks[j] : ""}`;
                    cell.textContent = guess[j] || "";
                    row.appendChild(cell);
                }
                rows.appendChild(row);
            }
        }
    }

    function initHanoi() {
        let rods;
        let selected = -1;
        let moves = 0;
        controls.appendChild(makeButton("Reiniciar", reset, "btn btn-outline-secondary btn-sm"));

        function reset() {
            rods = [[3, 2, 1], [], []];
            selected = -1;
            moves = 0;
            setStatus("Mueve todos los discos a la última torre. Solo puedes poner un disco pequeño sobre uno grande.", "info");
            render();
        }

        function render() {
            board.replaceChildren();
            board.className = "pausa-game-board pausa-hanoi-rods";
            rods.forEach(function (rod, index) {
                const button = document.createElement("button");
                button.type = "button";
                button.className = `pausa-rod ${selected === index ? "pausa-selected" : ""}`;
                button.setAttribute("aria-label", `Torre ${index + 1}`);
                button.addEventListener("click", () => selectRod(index));
                rod.forEach(function (disk) {
                    const element = document.createElement("span");
                    element.className = "pausa-disk";
                    element.style.width = `${30 + disk * 18}px`;
                    element.textContent = String(disk);
                    button.appendChild(element);
                });
                board.appendChild(button);
            });
            const count = document.createElement("p");
            count.className = "text-center text-muted small mt-3";
            count.textContent = `Movimientos: ${moves}`;
            board.appendChild(count);
        }

        function selectRod(index) {
            if (selected < 0) {
                if (!rods[index].length) {
                    setStatus("Selecciona primero una torre que tenga discos.", "warning");
                    return;
                }
                selected = index;
                render();
                return;
            }
            if (selected === index) {
                selected = -1;
                render();
                return;
            }
            const disk = rods[selected][rods[selected].length - 1];
            const destinationTop = rods[index][rods[index].length - 1];
            if (destinationTop && destinationTop < disk) {
                setStatus("No puedes poner un disco grande encima de uno pequeño.", "warning");
                selected = -1;
                render();
                return;
            }
            rods[index].push(rods[selected].pop());
            selected = -1;
            moves++;
            if (rods[2].length === 3) setStatus(`¡Reto completado en ${moves} movimientos!`, "success");
            else setStatus(`Movimiento ${moves}.`, "info");
            render();
        }
        reset();
    }

    function initWaterSort() {
        const colors = [
            { name: "turquesa", value: "#20c997" },
            { name: "coral", value: "#f06595" },
            { name: "azul", value: "#4dabf7" },
            { name: "ámbar", value: "#fab005" }
        ];
        let tubes = [];
        let selected = -1;
        controls.appendChild(makeButton("Mezclar de nuevo", reset, "btn btn-outline-secondary btn-sm"));

        function reset() {
            const pieces = [];
            colors.forEach((color, colorIndex) => {
                for (let i = 0; i < 4; i++) pieces.push(colorIndex);
            });
            for (let i = pieces.length - 1; i > 0; i--) {
                const j = Math.floor(Math.random() * (i + 1));
                [pieces[i], pieces[j]] = [pieces[j], pieces[i]];
            }
            tubes = Array.from({ length: 6 }, (_, index) => index < 4 ? pieces.slice(index * 4, index * 4 + 4) : []);
            if (tubes.slice(0, 4).every(tube => tube.every(value => value === tube[0]))) {
                [tubes[0][0], tubes[1][0]] = [tubes[1][0], tubes[0][0]];
            }
            selected = -1;
            setStatus("Clasifica los cuatro colores. Cada tubo admite hasta cuatro piezas.", "info");
            render();
        }

        function render() {
            board.replaceChildren();
            const wrap = document.createElement("div");
            wrap.className = "pausa-tubes";
            tubes.forEach(function (tube, index) {
                const button = document.createElement("button");
                button.type = "button";
                button.className = `pausa-tube ${selected === index ? "pausa-selected" : ""}`;
                button.setAttribute("aria-label", `Tubo ${index + 1}, ${tube.length} piezas`);
                button.addEventListener("click", () => pour(index));
                tube.forEach(function (colorIndex) {
                    const liquid = document.createElement("span");
                    liquid.className = "pausa-liquid";
                    liquid.style.backgroundColor = colors[colorIndex].value;
                    liquid.setAttribute("aria-label", colors[colorIndex].name);
                    button.appendChild(liquid);
                });
                wrap.appendChild(button);
            });
            board.appendChild(wrap);
        }

        function isSolved() {
            return tubes.every(tube => tube.length === 0 || (tube.length === 4 && tube.every(value => value === tube[0])));
        }

        function pour(destination) {
            if (selected < 0) {
                if (!tubes[destination].length) {
                    setStatus("Selecciona primero un tubo que tenga piezas.", "warning");
                    return;
                }
                selected = destination;
                render();
                return;
            }
            if (selected === destination) {
                selected = -1;
                render();
                return;
            }
            const from = tubes[selected];
            const to = tubes[destination];
            const color = from[from.length - 1];
            if (to.length < 4 && (!to.length || to[to.length - 1] === color)) {
                while (from.length && from[from.length - 1] === color && to.length < 4) {
                    to.push(from.pop());
                }
                selected = -1;
                if (isSolved()) setStatus("¡Colores ordenados!", "success");
                else setStatus("Piezas movidas. Sigue agrupando los colores.", "info");
            } else {
                selected = -1;
                setStatus("Solo puedes mover el color superior a un tubo vacío o con ese mismo color.", "warning");
            }
            render();
        }
        reset();
    }

    function initDino() {
        const canvas = makeCanvas(640, 210);
        const context = canvas.getContext("2d");
        let frame = 0;
        let runnerY = 0;
        let velocity = 0;
        let obstacles = [];
        let running = false;
        let score = 0;
        let animation = 0;
        const ground = 174;
        controls.appendChild(makeButton("Iniciar / reiniciar", start, "btn btn-primary btn-sm"));
        board.appendChild(canvas);
        setStatus("Esquiva los obstáculos. La partida termina al chocar.", "info");

        function jump() {
            if (!running) return;
            if (runnerY === 0) velocity = -10;
        }

        function keydown(event) {
            if (event.code === "Space" && panel.hidden === false && !["INPUT", "TEXTAREA"].includes(document.activeElement.tagName)) {
                event.preventDefault();
                jump();
            }
        }
        document.addEventListener("keydown", keydown);
        canvas.addEventListener("pointerdown", jump);
        addCleanup(() => {
            document.removeEventListener("keydown", keydown);
            cancelAnimationFrame(animation);
        });

        function start() {
            cancelAnimationFrame(animation);
            frame = 0;
            runnerY = 0;
            velocity = 0;
            obstacles = [];
            score = 0;
            running = true;
            setStatus("¡En marcha! Pulsa espacio o toca el área para saltar.", "success");
            draw();
        }

        function draw() {
            if (!running) return;
            context.clearRect(0, 0, canvas.width, canvas.height);
            context.strokeStyle = "#64748b";
            context.beginPath();
            context.moveTo(0, ground);
            context.lineTo(canvas.width, ground);
            context.stroke();
            velocity += 0.48;
            runnerY = Math.min(0, runnerY + velocity);
            if (runnerY === 0) velocity = 0;
            context.fillStyle = "#0f766e";
            context.fillRect(70, ground - 32 + runnerY, 28, 32);
            frame++;
            if (frame % 82 === 0) obstacles.push({ x: canvas.width, height: 24 + Math.floor(Math.random() * 25) });
            obstacles.forEach(function (obstacle) {
                obstacle.x -= 4;
                context.fillStyle = "#475569";
                context.fillRect(obstacle.x, ground - obstacle.height, 18, obstacle.height);
                if (obstacle.x < 98 && obstacle.x + 18 > 70 && runnerY > -obstacle.height) {
                    running = false;
                    setStatus(`Fin de la partida. Obstáculos superados: ${score}.`, "warning");
                }
                if (!obstacle.counted && obstacle.x + 18 < 70) {
                    obstacle.counted = true;
                    score++;
                }
            });
            obstacles = obstacles.filter(obstacle => obstacle.x > -24);
            context.fillStyle = "#334155";
            context.font = "16px sans-serif";
            context.fillText(`Puntos: ${score}`, 520, 26);
            if (running) animation = requestAnimationFrame(draw);
        }
    }

    function initFlappy() {
        const canvas = makeCanvas(640, 360);
        const context = canvas.getContext("2d");
        let y = 180;
        let velocity = 0;
        let pipes = [];
        let frame = 0;
        let score = 0;
        let running = false;
        let animation = 0;
        controls.appendChild(makeButton("Iniciar / reiniciar", start, "btn btn-primary btn-sm"));
        board.appendChild(canvas);
        setStatus("Pasa por los espacios entre columnas sin tocarlas.", "info");

        function flap() {
            if (running) velocity = -5.2;
        }
        function keydown(event) {
            if ((event.code === "Space" || event.key === "ArrowUp") && panel.hidden === false && !["INPUT", "TEXTAREA"].includes(document.activeElement.tagName)) {
                event.preventDefault();
                flap();
            }
        }
        document.addEventListener("keydown", keydown);
        canvas.addEventListener("pointerdown", flap);
        addCleanup(() => {
            document.removeEventListener("keydown", keydown);
            cancelAnimationFrame(animation);
        });

        function start() {
            cancelAnimationFrame(animation);
            y = canvas.height / 2;
            velocity = 0;
            pipes = [];
            frame = 0;
            score = 0;
            running = true;
            setStatus("¡En marcha! Pulsa espacio, flecha arriba o toca el área.", "success");
            draw();
        }

        function draw() {
            if (!running) return;
            context.clearRect(0, 0, canvas.width, canvas.height);
            frame++;
            velocity += 0.22;
            y += velocity;
            if (frame % 95 === 0) {
                const gapY = 65 + Math.random() * 190;
                pipes.push({ x: canvas.width, gapY, scored: false });
            }
            context.fillStyle = "#0f766e";
            context.beginPath();
            context.arc(100, y, 13, 0, Math.PI * 2);
            context.fill();
            context.fillStyle = "#94a3b8";
            pipes.forEach(function (pipe) {
                pipe.x -= 3;
                context.fillRect(pipe.x, 0, 48, pipe.gapY - 54);
                context.fillRect(pipe.x, pipe.gapY + 54, 48, canvas.height - pipe.gapY - 54);
                const hitX = pipe.x < 113 && pipe.x + 48 > 87;
                if (hitX && (y - 13 < pipe.gapY - 54 || y + 13 > pipe.gapY + 54)) end();
                if (!pipe.scored && pipe.x + 48 < 87) {
                    pipe.scored = true;
                    score++;
                }
            });
            pipes = pipes.filter(pipe => pipe.x > -50);
            if (y < 0 || y > canvas.height) end();
            context.fillStyle = "#334155";
            context.font = "16px sans-serif";
            context.fillText(`Puntos: ${score}`, 540, 25);
            if (running) animation = requestAnimationFrame(draw);
        }

        function end() {
            if (!running) return;
            running = false;
            setStatus(`Fin de la partida. Columnas superadas: ${score}.`, "warning");
        }
    }

    function initSnake() {
        const canvas = makeCanvas(400, 400);
        const context = canvas.getContext("2d");
        let snake = [];
        let direction = { x: 1, y: 0 };
        let nextDirection = { x: 1, y: 0 };
        let food = { x: 10, y: 10 };
        let score = 0;
        let timer = 0;
        let running = false;
        controls.appendChild(makeButton("Iniciar / reiniciar", start, "btn btn-primary btn-sm"));
        board.appendChild(canvas);
        setStatus("Usa las flechas del teclado. Evita los bordes y tu propia cola.", "info");

        function keydown(event) {
            if (panel.hidden || ["INPUT", "TEXTAREA"].includes(document.activeElement.tagName)) return;
            const map = {
                ArrowUp: { x: 0, y: -1 }, ArrowDown: { x: 0, y: 1 },
                ArrowLeft: { x: -1, y: 0 }, ArrowRight: { x: 1, y: 0 }
            };
            if (map[event.key]) {
                event.preventDefault();
                const candidate = map[event.key];
                if (candidate.x !== -direction.x || candidate.y !== -direction.y) nextDirection = candidate;
            }
        }
        document.addEventListener("keydown", keydown);
        addCleanup(() => {
            document.removeEventListener("keydown", keydown);
            clearInterval(timer);
        });

        function start() {
            clearInterval(timer);
            snake = [{ x: 9, y: 10 }, { x: 8, y: 10 }, { x: 7, y: 10 }];
            direction = { x: 1, y: 0 };
            nextDirection = { x: 1, y: 0 };
            score = 0;
            running = true;
            placeFood();
            setStatus("¡En marcha! Recoge puntos sin chocar.", "success");
            draw();
            timer = setInterval(tick, 125);
        }

        function placeFood() {
            do {
                food = { x: Math.floor(Math.random() * 20), y: Math.floor(Math.random() * 20) };
            } while (snake.some(part => part.x === food.x && part.y === food.y));
        }

        function tick() {
            if (!running) return;
            direction = nextDirection;
            const head = { x: snake[0].x + direction.x, y: snake[0].y + direction.y };
            const grows = head.x === food.x && head.y === food.y;
            const collisionBody = grows ? snake : snake.slice(0, -1);
            if (head.x < 0 || head.x >= 20 || head.y < 0 || head.y >= 20 ||
                collisionBody.some(part => part.x === head.x && part.y === head.y)) {
                running = false;
                clearInterval(timer);
                setStatus(`Fin de la partida. Puntos: ${score}.`, "warning");
                return;
            }
            snake.unshift(head);
            if (grows) {
                score++;
                placeFood();
            } else snake.pop();
            draw();
        }

        function draw() {
            context.clearRect(0, 0, canvas.width, canvas.height);
            context.fillStyle = "#ef4444";
            context.fillRect(food.x * 20 + 2, food.y * 20 + 2, 16, 16);
            context.fillStyle = "#0f766e";
            snake.forEach(part => context.fillRect(part.x * 20 + 1, part.y * 20 + 1, 18, 18));
            context.fillStyle = "#334155";
            context.font = "14px sans-serif";
            context.fillText(`Puntos: ${score}`, 8, 17);
        }
    }

    function initSimon() {
        let sequence = [];
        let position = 0;
        let locked = true;
        let timers = [];
        controls.appendChild(makeButton("Iniciar ronda", start, "btn btn-primary btn-sm"));
        board.className = "pausa-game-board pausa-grid pausa-simon-grid";
        for (let i = 0; i < 9; i++) {
            const button = document.createElement("button");
            button.type = "button";
            button.className = "pausa-simon-button";
            button.textContent = String(i + 1);
            button.setAttribute("aria-label", `Casilla ${i + 1}`);
            button.addEventListener("click", () => press(i, button));
            board.appendChild(button);
        }
        setStatus("Inicia una ronda y observa la secuencia iluminada.", "info");
        addCleanup(() => timers.forEach(clearTimeout));

        function start() {
            timers.forEach(clearTimeout);
            timers = [];
            sequence = [];
            addStep();
        }
        function addStep() {
            sequence.push(Math.floor(Math.random() * 9));
            position = 0;
            locked = true;
            setStatus(`Observa la secuencia · nivel ${sequence.length}.`, "info");
            sequence.forEach(function (value, index) {
                timers.push(setTimeout(() => {
                    const button = board.children[value];
                    if (!button) return;
                    button.classList.add("is-lit");
                    timers.push(setTimeout(() => button.classList.remove("is-lit"), 360));
                }, 520 * index + 350));
            });
            timers.push(setTimeout(() => { locked = false; }, 520 * sequence.length + 380));
        }
        function press(value, button) {
            if (locked || !sequence.length) return;
            button.classList.add("is-lit");
            timers.push(setTimeout(() => button.classList.remove("is-lit"), 170));
            if (sequence[position] !== value) {
                locked = true;
                setStatus(`Secuencia incorrecta. Llegaste al nivel ${Math.max(0, sequence.length - 1)}. Pulsa Iniciar ronda para volver a jugar.`, "warning");
                return;
            }
            position++;
            if (position === sequence.length) {
                locked = true;
                setStatus("¡Correcto! Prepara la siguiente secuencia.", "success");
                timers.push(setTimeout(addStep, 650));
            }
        }
    }

    function initMemory() {
        const symbols = ["◆", "●", "▲", "★", "■", "♥", "☀", "✿"];
        let cards = [];
        let open = [];
        let matched = new Set();
        let moves = 0;
        let locked = false;
        let mismatchTimer = 0;
        controls.appendChild(makeButton("Reiniciar", reset, "btn btn-outline-secondary btn-sm"));
        addCleanup(() => clearTimeout(mismatchTimer));

        function reset() {
            clearTimeout(mismatchTimer);
            cards = symbols.concat(symbols).sort(() => Math.random() - 0.5);
            open = [];
            matched = new Set();
            moves = 0;
            locked = false;
            board.className = "pausa-game-board pausa-grid pausa-memory-grid";
            setStatus("Busca las parejas de símbolos iguales.", "info");
            render();
        }

        function render() {
            board.replaceChildren();
            cards.forEach(function (symbol, index) {
                const button = document.createElement("button");
                button.type = "button";
                button.className = `btn pausa-memory-card ${matched.has(index) ? "btn-success" : "btn-outline-secondary"}`;
                const visible = matched.has(index) || open.includes(index);
                button.textContent = visible ? symbol : "?";
                button.setAttribute("aria-label", visible ? `Carta ${symbol}` : "Carta oculta");
                button.disabled = visible || locked;
                button.addEventListener("click", () => flip(index));
                board.appendChild(button);
            });
        }
        function flip(index) {
            if (locked || open.includes(index) || matched.has(index)) return;
            open.push(index);
            if (open.length === 2) {
                moves++;
                if (cards[open[0]] === cards[open[1]]) {
                    matched.add(open[0]);
                    matched.add(open[1]);
                    open = [];
                    setStatus(matched.size === cards.length ? `¡Completado en ${moves} intentos!` : `Pareja encontrada · intentos: ${moves}.`, "success");
                } else {
                    locked = true;
                    setStatus(`No coinciden · intentos: ${moves}.`, "info");
                    const pending = open.slice();
                    mismatchTimer = setTimeout(() => {
                        open = [];
                        locked = false;
                        render();
                    }, 700);
                    render();
                    return;
                }
            }
            render();
        }
        reset();
    }

    function initBureaucrat() {
        const storageKey = "sisgemosi_pausa_burocrata_v1";
        const upgradeDefs = [
            { name: "Sello automático", base: 20, rate: 1 },
            { name: "Impresora láser", base: 100, rate: 5 },
            { name: "Servidor local", base: 500, rate: 20 }
        ];
        let stateData;
        let timer;
        let storageReadFailed = false;
        try {
            stateData = JSON.parse(localStorage.getItem(storageKey) || "null");
        } catch (error) {
            stateData = null;
            storageReadFailed = true;
        }
        if (!stateData || typeof stateData.points !== "number" || !Array.isArray(stateData.upgrades)) {
            stateData = { points: 0, upgrades: [0, 0, 0], lastSeen: Date.now() };
        }
        stateData.upgrades = upgradeDefs.map((_, i) => Math.max(0, Number(stateData.upgrades[i]) || 0));
        const elapsedSeconds = Math.min(8 * 60 * 60, Math.max(0, (Date.now() - (Number(stateData.lastSeen) || Date.now())) / 1000));
        stateData.points += elapsedSeconds * income();
        stateData.lastSeen = Date.now();
        board.className = "pausa-game-board";
        controls.appendChild(makeButton("Sellar expediente", approve, "btn btn-success"));
        const points = document.createElement("p");
        points.className = "display-6 fw-bold text-center";
        const rate = document.createElement("p");
        rate.className = "text-center text-muted";
        const upgradeList = document.createElement("div");
        upgradeList.className = "d-flex flex-column gap-2 mx-auto";
        upgradeList.style.maxWidth = "460px";
        board.append(points, rate, upgradeList);
        setStatus(
            storageReadFailed
                ? "No se pudo leer el progreso guardado. Se inició una partida nueva."
                : "Mejora tu oficina virtual. El progreso se guarda en este navegador; el avance sin abrir el juego se limita a ocho horas.",
            storageReadFailed ? "warning" : "info"
        );
        render();
        timer = setInterval(function () {
            const now = Date.now();
            const elapsed = Math.min(8 * 60 * 60, Math.max(0, (now - stateData.lastSeen) / 1000));
            stateData.points += elapsed * income();
            stateData.lastSeen = now;
            save();
            render();
        }, 1000);
        addCleanup(() => clearInterval(timer));

        function income() {
            return stateData ? stateData.upgrades.reduce((sum, level, i) => sum + level * upgradeDefs[i].rate, 0) : 0;
        }
        function price(i) {
            return Math.floor(upgradeDefs[i].base * Math.pow(1.7, stateData.upgrades[i]));
        }
        function save() {
            try {
                localStorage.setItem(storageKey, JSON.stringify(stateData));
            } catch (error) {
                setStatus("No se pudo guardar el progreso en este navegador.", "danger");
            }
        }
        function approve() {
            stateData.points++;
            stateData.lastSeen = Date.now();
            save();
            render();
        }
        function render() {
            points.textContent = `${Math.floor(stateData.points)} expedientes`;
            rate.textContent = `${income()} expedientes automáticos por segundo`;
            upgradeList.replaceChildren();
            upgradeDefs.forEach(function (upgrade, index) {
                const cost = price(index);
                const button = makeButton(`${upgrade.name} · nivel ${stateData.upgrades[index]} · ${cost} expedientes (+${upgrade.rate}/s)`, function () {
                    if (stateData.points < cost) {
                        setStatus("Aún no tienes suficientes expedientes para esa mejora.", "warning");
                        return;
                    }
                    stateData.points -= cost;
                    stateData.upgrades[index]++;
                    stateData.lastSeen = Date.now();
                    save();
                    render();
                }, "btn btn-outline-primary text-start");
                button.disabled = stateData.points < cost;
                upgradeList.appendChild(button);
            });
        }
        save();
    }

    function init2048() {
        const storageKey = "sisgemosi_pausa_2048_v1";
        const saved = load();
        let grid = saved.grid;
        let score = saved.score;
        let touchStart = null;
        controls.appendChild(makeButton("Nueva partida", reset, "btn btn-outline-secondary btn-sm"));
        const scoreLabel = document.createElement("span");
        scoreLabel.className = "badge text-bg-secondary";
        controls.appendChild(scoreLabel);
        board.className = "pausa-game-board pausa-grid pausa-2048-grid";
        if (!saved.exists) {
            addTile();
            addTile();
        }
        render();

        function load() {
            try {
                const saved = JSON.parse(localStorage.getItem(storageKey) || "null");
                if (saved && Array.isArray(saved.grid) && saved.grid.length === 4 && saved.grid.every(row =>
                    Array.isArray(row) && row.length === 4 && row.every(value => Number.isInteger(value) && (value === 0 || (value >= 2 && (value & (value - 1)) === 0))))) {
                    return { grid: saved.grid, score: Math.max(0, Number(saved.score) || 0), exists: true };
                }
            } catch (error) {
                setStatus("No se pudo leer la partida guardada; se iniciará una nueva.", "warning");
            }
            return { grid: Array.from({ length: 4 }, () => Array(4).fill(0)), score: 0, exists: false };
        }
        function reset() {
            grid = Array.from({ length: 4 }, () => Array(4).fill(0));
            score = 0;
            addTile();
            addTile();
            render();
            setStatus("Combina fichas del mismo valor hasta llegar a 2048.", "info");
        }
        function addTile() {
            const empty = [];
            grid.forEach((row, r) => row.forEach((value, c) => { if (!value) empty.push([r, c]); }));
            if (!empty.length) return;
            const [r, c] = empty[Math.floor(Math.random() * empty.length)];
            grid[r][c] = Math.random() < 0.9 ? 2 : 4;
        }
        function move(direction) {
            const before = JSON.stringify(grid);
            let gained = 0;
            for (let lineIndex = 0; lineIndex < 4; lineIndex++) {
                const coords = Array.from({ length: 4 }, (_, step) => {
                    if (direction === "left") return [lineIndex, step];
                    if (direction === "right") return [lineIndex, 3 - step];
                    if (direction === "up") return [step, lineIndex];
                    return [3 - step, lineIndex];
                });
                const values = coords.map(([r, c]) => grid[r][c]).filter(Boolean);
                const merged = [];
                for (let i = 0; i < values.length; i++) {
                    if (values[i] === values[i + 1]) {
                        merged.push(values[i] * 2);
                        gained += values[i] * 2;
                        i++;
                    } else merged.push(values[i]);
                }
                while (merged.length < 4) merged.push(0);
                coords.forEach(([r, c], i) => { grid[r][c] = merged[i]; });
            }
            if (before === JSON.stringify(grid)) return;
            score += gained;
            addTile();
            render();
            if (grid.some(row => row.includes(2048))) setStatus("¡Llegaste a 2048! Puedes seguir jugando o iniciar otra partida.", "success");
            else if (!hasMoves()) setStatus("No quedan movimientos. Inicia una nueva partida para volver a jugar.", "warning");
            else setStatus("Partida guardada automáticamente en este navegador.", "info");
        }
        function hasMoves() {
            for (let r = 0; r < 4; r++) {
                for (let c = 0; c < 4; c++) {
                    if (!grid[r][c]) return true;
                    if (c < 3 && grid[r][c] === grid[r][c + 1]) return true;
                    if (r < 3 && grid[r][c] === grid[r + 1][c]) return true;
                }
            }
            return false;
        }
        function keydown(event) {
            if (panel.hidden || ["INPUT", "TEXTAREA"].includes(document.activeElement.tagName)) return;
            const moves = { ArrowLeft: "left", ArrowRight: "right", ArrowUp: "up", ArrowDown: "down" };
            if (moves[event.key]) {
                event.preventDefault();
                move(moves[event.key]);
            }
        }
        document.addEventListener("keydown", keydown);
        board.addEventListener("touchstart", function (event) {
            const touch = event.changedTouches[0];
            touchStart = { x: touch.clientX, y: touch.clientY };
        }, { passive: true });
        board.addEventListener("touchend", function (event) {
            if (!touchStart) return;
            const touch = event.changedTouches[0];
            const dx = touch.clientX - touchStart.x;
            const dy = touch.clientY - touchStart.y;
            touchStart = null;
            if (Math.max(Math.abs(dx), Math.abs(dy)) < 25) return;
            move(Math.abs(dx) > Math.abs(dy) ? (dx > 0 ? "right" : "left") : (dy > 0 ? "down" : "up"));
        }, { passive: true });
        addCleanup(() => document.removeEventListener("keydown", keydown));

        function render() {
            board.replaceChildren();
            grid.forEach(function (row) {
                row.forEach(function (value) {
                    const cell = document.createElement("div");
                    cell.className = "pausa-2048-cell";
                    cell.dataset.value = String(value);
                    cell.textContent = value ? String(value) : "";
                    board.appendChild(cell);
                });
            });
            scoreLabel.textContent = `Puntaje: ${score}`;
            try {
                localStorage.setItem(storageKey, JSON.stringify({ grid, score }));
            } catch (error) {
                setStatus("No se pudo guardar la partida en este navegador.", "danger");
            }
        }
    }

    function makeCanvas(width, height) {
        const canvas = document.createElement("canvas");
        canvas.width = width;
        canvas.height = height;
        canvas.className = "pausa-canvas";
        canvas.setAttribute("aria-label", "Área de juego");
        return canvas;
    }
})();

// NumberLine.js - Recta Numérica Interactiva y Animada (CNEB Ciclo III)
// Permite visualizar el conteo, saltos aditivos paso a paso y la noción de adición en el espacio.

export class NumberLine {
  constructor(containerElement, options = {}) {
    this.container = containerElement;
    this.min = options.min ?? 0;
    this.max = options.max ?? 15;
    this.currentPosition = options.initialPosition ?? 0;
    this.soundEngine = options.soundEngine ?? null;

    this.element = null;
    this.tokenElement = null;
    this.jumpArcsSvg = null;
    this.render();
  }

  render() {
    this.container.innerHTML = '';

    // Contenedor principal de la recta
    this.element = document.createElement('div');
    this.element.className = 'number-line-wrapper';

    // SVG para los arcos de salto animados
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.setAttribute('class', 'number-line-svg');
    this.jumpArcsSvg = svg;
    this.element.appendChild(svg);

    // Barra de la recta
    const track = document.createElement('div');
    track.className = 'number-line-track';

    // Ficha animada (Cuy saltarín o token brillante)
    this.tokenElement = document.createElement('div');
    this.tokenElement.className = 'number-line-token';
    this.tokenElement.innerHTML = `
      <div class="token-character" title="Posición actual">
        <span class="token-emoji">🦔</span>
        <div class="token-badge" id="token-badge-value">${this.currentPosition}</div>
      </div>
    `;
    track.appendChild(this.tokenElement);

    // Puntos y números
    const pointsContainer = document.createElement('div');
    pointsContainer.className = 'number-line-points';

    for (let i = this.min; i <= this.max; i++) {
      const point = document.createElement('div');
      point.className = `number-line-point point-${i}`;
      point.dataset.value = i;
      point.innerHTML = `
        <div class="tick-mark"></div>
        <span class="tick-label">${i}</span>
      `;
      pointsContainer.appendChild(point);
    }

    track.appendChild(pointsContainer);
    this.element.appendChild(track);
    this.container.appendChild(this.element);

    // Ajustar posición inicial de la ficha
    setTimeout(() => this.updateTokenPosition(this.currentPosition, false), 50);
  }

  getPointPositionPercent(value) {
    const range = this.max - this.min;
    if (range <= 0) return 0;
    return ((value - this.min) / range) * 100;
  }

  updateTokenPosition(value, animate = true) {
    this.currentPosition = value;
    const percent = this.getPointPositionPercent(value);

    if (this.tokenElement) {
      if (animate) {
        this.tokenElement.style.transition = 'left 0.35s cubic-bezier(0.34, 1.56, 0.64, 1)';
      } else {
        this.tokenElement.style.transition = 'none';
      }
      this.tokenElement.style.left = `${percent}%`;
      const badge = this.tokenElement.querySelector('#token-badge-value');
      if (badge) badge.textContent = value;
    }

    // Resaltar etiqueta activa
    const points = this.container.querySelectorAll('.number-line-point');
    points.forEach(p => {
      if (parseInt(p.dataset.value, 10) === value) {
        p.classList.add('active-highlight');
      } else {
        p.classList.remove('active-highlight');
      }
    });
  }

  // Animar saltos paso a paso (ej. saltar 7 veces desde 4 hasta 11)
  async jumpSteps(steps, onStepComplete = null) {
    for (let i = 1; i <= steps; i++) {
      await new Promise(resolve => setTimeout(resolve, 320));
      const nextPos = this.currentPosition + 1;
      if (nextPos <= this.max) {
        // Efecto sonoro por cada salto
        if (this.soundEngine) {
          this.soundEngine.playStepDing(nextPos);
        }

        // Animación de bote físico en el token
        this.tokenElement.classList.add('jumping');
        this.updateTokenPosition(nextPos, true);

        setTimeout(() => {
          this.tokenElement.classList.remove('jumping');
        }, 250);

        if (onStepComplete) {
          onStepComplete(nextPos, i, steps);
        }
      }
    }
  }

  reset(position = 0) {
    this.updateTokenPosition(position, false);
    const points = this.container.querySelectorAll('.number-line-point');
    points.forEach(p => p.classList.remove('active-highlight', 'target-highlight'));
  }

  highlightTarget(value) {
    const points = this.container.querySelectorAll('.number-line-point');
    points.forEach(p => {
      if (parseInt(p.dataset.value, 10) === value) {
        p.classList.add('target-highlight');
      }
    });
  }
}

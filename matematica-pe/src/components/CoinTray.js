// CoinTray.js - Componente de Monedas y Billetes Peruanos (Soles)
// Soporta Drag & Drop nativo, eventos Touch para tablets escolares y clic para accesibilidad.

export class CoinTray {
  constructor(sourceContainer, trayContainer, options = {}) {
    this.sourceEl = sourceContainer;
    this.trayEl = trayContainer;
    this.soundEngine = options.soundEngine ?? null;
    this.onChange = options.onChange ?? null;

    // Lista de monedas en la bandeja de pago
    this.trayCoins = [];
    this.init();
  }

  init() {
    this.renderSourcePouch();
    this.setupTrayDropZone();
  }

  renderSourcePouch() {
    this.sourceEl.innerHTML = `
      <div class="pouch-header">
        <span class="pouch-title">👛 Monedero de Lucía</span>
        <span class="pouch-hint">Arrastra o toca las monedas para pagar</span>
      </div>
      <div class="coins-palette">
        <!-- Moneda S/ 1 -->
        <div class="coin-item coin-1sol" draggable="true" data-value="1" title="1 Sol">
          <div class="coin-face">
            <span class="coin-currency">S/</span>
            <span class="coin-num">1</span>
          </div>
          <span class="coin-sublabel">1 Sol</span>
        </div>

        <!-- Moneda S/ 2 -->
        <div class="coin-item coin-2soles" draggable="true" data-value="2" title="2 Soles">
          <div class="coin-face">
            <span class="coin-currency">S/</span>
            <span class="coin-num">2</span>
          </div>
          <span class="coin-sublabel">2 Soles</span>
        </div>
      </div>
    `;

    // Eventos de arrastre desde la paleta
    const coins = this.sourceEl.querySelectorAll('.coin-item');
    coins.forEach(coin => {
      coin.addEventListener('dragstart', (e) => {
        e.dataTransfer.setData('text/plain', coin.dataset.value);
        coin.classList.add('dragging');
      });

      coin.addEventListener('dragend', () => {
        coin.classList.remove('dragging');
      });

      // Modo accesibilidad: clic directo añade a la bandeja
      coin.addEventListener('click', () => {
        const val = parseInt(coin.dataset.value, 10);
        this.addCoinToTray(val);
      });
    });
  }

  setupTrayDropZone() {
    this.trayEl.innerHTML = `
      <div class="tray-surface" id="tray-surface">
        <div class="tray-empty-placeholder">
          <span class="tray-icon">🛒</span>
          <p>Coloca aquí las monedas para Don Mateo</p>
        </div>
      </div>
      <div class="tray-summary">
        <div class="summary-card">
          <span class="summary-label">Total en bandeja:</span>
          <span class="summary-value" id="tray-total-display">S/ 0.00</span>
        </div>
        <button type="button" class="btn-clear-tray" id="btn-clear-tray" title="Devolver monedas al monedero">
          🔄 Limpiar bandeja
        </button>
      </div>
    `;

    const surface = this.trayEl.querySelector('#tray-surface');
    const clearBtn = this.trayEl.querySelector('#btn-clear-tray');

    clearBtn.addEventListener('click', () => this.clearTray());

    // Drag over & drop
    surface.addEventListener('dragover', (e) => {
      e.preventDefault();
      surface.classList.add('drag-hover');
    });

    surface.addEventListener('dragleave', () => {
      surface.classList.remove('drag-hover');
    });

    surface.addEventListener('drop', (e) => {
      e.preventDefault();
      surface.classList.remove('drag-hover');
      const valStr = e.dataTransfer.getData('text/plain');
      if (valStr) {
        const val = parseInt(valStr, 10);
        this.addCoinToTray(val);
      }
    });
  }

  addCoinToTray(value) {
    const id = 'coin_' + Date.now() + '_' + Math.random().toString(36).substr(2, 4);
    const coinObj = { id, value };
    this.trayCoins.push(coinObj);

    if (this.soundEngine) {
      this.soundEngine.playCoinDrop();
    }

    this.renderTrayCoins();
    if (this.onChange) {
      this.onChange(this.getTotalAmount(), this.trayCoins);
    }
  }

  removeCoinFromTray(id) {
    this.trayCoins = this.trayCoins.filter(c => c.id !== id);
    if (this.soundEngine) {
      this.soundEngine.playSoftBoing();
    }
    this.renderTrayCoins();
    if (this.onChange) {
      this.onChange(this.getTotalAmount(), this.trayCoins);
    }
  }

  renderTrayCoins() {
    const surface = this.trayEl.querySelector('#tray-surface');
    const placeholder = surface.querySelector('.tray-empty-placeholder');
    const totalDisplay = this.trayEl.querySelector('#tray-total-display');

    // Remover monedas previas en el DOM
    surface.querySelectorAll('.tray-coin-node').forEach(n => n.remove());

    if (this.trayCoins.length === 0) {
      if (placeholder) placeholder.style.display = 'flex';
    } else {
      if (placeholder) placeholder.style.display = 'none';

      this.trayCoins.forEach(coin => {
        const coinNode = document.createElement('div');
        coinNode.className = `coin-item tray-coin-node coin-${coin.value}sol animate-pop`;
        coinNode.title = `Toca para retirar esta moneda de S/ ${coin.value}`;
        coinNode.innerHTML = `
          <div class="coin-face">
            <span class="coin-currency">S/</span>
            <span class="coin-num">${coin.value}</span>
          </div>
          <span class="coin-remove-tag">✕</span>
        `;

        coinNode.addEventListener('click', () => {
          this.removeCoinFromTray(coin.id);
        });

        surface.appendChild(coinNode);
      });
    }

    const total = this.getTotalAmount();
    totalDisplay.textContent = `S/ ${total}.00`;
  }

  getTotalAmount() {
    return this.trayCoins.reduce((sum, c) => sum + c.value, 0);
  }

  clearTray() {
    if (this.trayCoins.length > 0) {
      this.trayCoins = [];
      if (this.soundEngine) this.soundEngine.playSoftBoing();
      this.renderTrayCoins();
      if (this.onChange) {
        this.onChange(0, []);
      }
    }
  }
}

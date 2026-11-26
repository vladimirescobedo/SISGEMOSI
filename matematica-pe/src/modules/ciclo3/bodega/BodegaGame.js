// BodegaGame.js - Lógica interactiva y flujo de escenas del Módulo 1: "La Bodega de don Mateo"
import { BODEGA_DATA } from './bodega-data.js';

export class BodegaGame {
  constructor(rootContainer, { soundEngine, numberLine, coinTray, diagnosticEngine }) {
    this.root = rootContainer;
    this.sound = soundEngine;
    this.numberLine = numberLine;
    this.coinTray = coinTray;
    this.diagnostic = diagnosticEngine;

    // Estado del juego
    this.currentScene = 1; // 1: Intro, 2: Manzanas (S/ 4), 3: Mandarinas (+S/ 7 = 11), 4: Pizarra & Canje, 5: Victoria
    this.paidStep1 = 0;
    this.paidStep2 = 0;
    this.targetStep1 = BODEGA_DATA.items[0].price; // 4 soles
    this.targetTotal = BODEGA_DATA.totalExpected;  // 11 soles
    this.isJumping = false;
    this.canjeCompleted = false;

    this.bindEvents();
  }

  start() {
    this.showScene1Intro();
  }

  bindEvents() {
    // Escuchar cambios en la bandeja de pago
    if (this.coinTray) {
      this.coinTray.onChange = (currentTotal, coinsList) => {
        this.handleTrayChange(currentTotal, coinsList);
      };
    }
  }

  // Actualizar cartel de diálogo / voz en pantalla
  setDialogue(avatar, name, text, speakVoice = true) {
    const avatarEl = document.getElementById('dialogue-avatar');
    const nameEl = document.getElementById('dialogue-name');
    const textEl = document.getElementById('dialogue-text');

    if (avatarEl) avatarEl.textContent = avatar;
    if (nameEl) nameEl.textContent = name;
    if (textEl) {
      textEl.textContent = text;
      textEl.classList.remove('animate-fade-in');
      void textEl.offsetWidth; // Forzar reflujo para reiniciar animación
      textEl.classList.add('animate-fade-in');
    }

    if (speakVoice && this.sound) {
      this.sound.speak(text);
    }
  }

  setInstructionBanner(htmlContent) {
    const banner = document.getElementById('mission-instruction');
    if (banner) {
      banner.innerHTML = htmlContent;
    }
  }

  // ==========================================
  // ESCENA 1: Introducción y Planteamiento
  // ==========================================
  showScene1Intro() {
    this.currentScene = 1;
    this.numberLine.reset(0);
    this.coinTray.clearTray();

    this.setDialogue(
      '👨🏽‍🦳',
      'Don Mateo',
      '¡Hola! Necesito despachar un pedido para la feria escolar. Lucía quiere comprar un kilo de manzanas que cuesta 4 soles y una bolsa de mandarinas que cuesta 7 soles. ¿Cuánto dinero debo cobrar en total?',
      true
    );

    this.setInstructionBanner(`
      <div class="intro-card animate-bounce-subtle">
        <p><strong>🎯 Misión de Lucía:</strong></p>
        <div class="intro-items-preview">
          <span class="item-tag">🍎 Manzanas: <strong>S/ 4.00</strong></span>
          <span class="math-operator">+</span>
          <span class="item-tag">🍊 Mandarinas: <strong>S/ 7.00</strong></span>
        </div>
        <button id="btn-start-challenge" class="btn-primary animate-pulse-btn">
          🚀 ¡Comenzar a sumar!
        </button>
      </div>
    `);

    const startBtn = document.getElementById('btn-start-challenge');
    if (startBtn) {
      startBtn.addEventListener('click', () => {
        this.sound.resume();
        this.sound.playStepDing(1);
        this.showScene2Step1();
      });
    }
  }

  // ==========================================
  // ESCENA 2 - PASO 1: Manzanas (4 Soles)
  // ==========================================
  showScene2Step1() {
    this.currentScene = 2;
    this.coinTray.clearTray();
    this.numberLine.reset(0);
    this.numberLine.highlightTarget(4);

    this.setDialogue(
      '👨🏽‍🦳',
      'Don Mateo',
      'Paso 1: Coloca primero el precio de las manzanas en la bandeja: arrastra monedas hasta juntar 4 soles.',
      true
    );

    this.setInstructionBanner(`
      <div class="step-guide active">
        <span class="step-badge">Paso 1 de 2</span>
        <span>Junta <strong>S/ 4.00</strong> en la bandeja para las 🍎 manzanas.</span>
        <button id="btn-confirm-step1" class="btn-action" disabled>
          Verificar S/ 4.00
        </button>
      </div>
    `);

    const btn = document.getElementById('btn-confirm-step1');
    if (btn) {
      btn.addEventListener('click', () => this.confirmStep1());
    }
  }

  // ==========================================
  // ESCENA 2 - PASO 2: Mandarinas (+7 Soles = 11)
  // ==========================================
  showScene2Step2() {
    this.currentScene = 3;
    this.numberLine.highlightTarget(11);

    this.setDialogue(
      '👨🏽‍🦳',
      'Don Mateo',
      '¡Muy bien! Ahora agrega el costo de las mandarinas (7 soles más). Observa cómo avanzaremos en la recta numérica hasta llegar al total.',
      true
    );

    this.setInstructionBanner(`
      <div class="step-guide active">
        <span class="step-badge">Paso 2 de 2</span>
        <span>Agrega <strong>S/ 7.00</strong> más para las 🍊 mandarinas (Total acumulado: S/ 11.00).</span>
        <button id="btn-confirm-step2" class="btn-action" disabled>
          ¡Verificar Total S/ 11.00!
        </button>
      </div>
    `);

    const btn = document.getElementById('btn-confirm-step2');
    if (btn) {
      btn.addEventListener('click', () => this.confirmStep2());
    }
  }

  // Manejo reactivo de monedas en bandeja
  handleTrayChange(currentTotal) {
    if (this.currentScene === 2) {
      const btn = document.getElementById('btn-confirm-step1');
      if (btn) {
        btn.disabled = currentTotal === 0;
      }
      // Actualizar recta en tiempo real
      if (currentTotal <= 4) {
        this.numberLine.updateTokenPosition(currentTotal, true);
      }
    } else if (this.currentScene === 3) {
      const btn = document.getElementById('btn-confirm-step2');
      if (btn) {
        btn.disabled = currentTotal === 0;
      }
    }
  }

  confirmStep1() {
    const total = this.coinTray.getTotalAmount();
    const result = this.diagnostic.evaluatePayment(total, this.targetStep1, "las manzanas");

    if (result.status === 'CORRECT') {
      this.sound.playSuccessFanfare();
      this.numberLine.updateTokenPosition(4, true);
      this.setDialogue('👨🏽‍🦳', 'Don Mateo', result.message, true);

      const btn = document.getElementById('btn-confirm-step1');
      if (btn) {
        btn.textContent = '✅ ¡Correcto!';
        btn.classList.add('btn-success');
      }

      setTimeout(() => {
        this.showScene2Step2();
      }, 1800);
    } else {
      this.sound.playSoftBoing();
      this.setDialogue('👨🏽‍🦳', 'Don Mateo', result.message, true);
    }
  }

  async confirmStep2() {
    if (this.isJumping) return;
    const total = this.coinTray.getTotalAmount();
    const result = this.diagnostic.evaluatePayment(total, this.targetTotal, "el pedido completo (manzanas y mandarinas)");

    if (result.status === 'CORRECT') {
      this.isJumping = true;
      this.setDialogue(
        '👨🏽‍🦳',
        'Don Mateo',
        '¡Genial! Observa la recta: estábamos en 4 y damos 7 saltos: 5, 6, 7, 8, 9, 10 y 11.',
        false
      );

      // Animar saltos en la recta numérica
      await this.numberLine.jumpSteps(7, (pos) => {
        const feedback = document.getElementById('recta-step-indicator');
        if (feedback) feedback.textContent = `Avanzando: S/ ${pos}`;
      });

      this.isJumping = false;
      this.sound.playSuccessFanfare();

      setTimeout(() => {
        this.showScene3Formalization();
      }, 1500);
    } else {
      this.sound.playSoftBoing();
      this.setDialogue('👨🏽‍🦳', 'Don Mateo', result.message, true);
    }
  }

  // ==========================================
  // ESCENA 3: Formalización y Canje (Decena y Unidad)
  // ==========================================
  showScene3Formalization() {
    this.currentScene = 4;
    this.sound.playCashRegister();

    this.setDialogue(
      '👨🏽‍🦳',
      'Don Mateo',
      '¡Muy bien! 4 soles más 7 soles dan un total de 11 soles. ¿Sabías que con 10 monedas de 1 sol puedes canjear un billete de 10 soles de Chabuca Granda?',
      true
    );

    this.setInstructionBanner(`
      <div class="chalkboard-wrapper animate-pop">
        <div class="chalkboard-title">📝 Pizarra de don Mateo</div>
        <div class="vertical-math-board">
          <div class="math-row">
            <span class="label-prod">Manzanas:</span>
            <span class="math-digit">4</span>
          </div>
          <div class="math-row with-operator">
            <span class="operator">+</span>
            <span class="label-prod">Mandarinas:</span>
            <span class="math-digit">7</span>
          </div>
          <div class="math-divider"></div>
          <div class="math-row total-row">
            <span class="label-prod">Total a pagar:</span>
            <span class="math-digit result">11</span>
          </div>
        </div>

        <!-- Sección de Canje Concreto -->
        <div class="canje-box">
          <div class="canje-header">
            <span class="canje-icon">🐖</span>
            <strong>Mini-Reto de Canje:</strong> Convierte 10 soles sueltos en 1 decena.
          </div>
          <div class="canje-action-area" id="canje-area">
            <button id="btn-do-canje" class="btn-canje animate-pulse-btn">
              ✨ ¡Tocar Alcancía para Canjear Billete de S/ 10!
            </button>
          </div>
        </div>
      </div>
    `);

    const canjeBtn = document.getElementById('btn-do-canje');
    if (canjeBtn) {
      canjeBtn.addEventListener('click', () => this.executeCanje());
    }
  }

  executeCanje() {
    this.sound.playCashRegister();
    this.sound.playSuccessFanfare();
    this.canjeCompleted = true;

    const canjeArea = document.getElementById('canje-area');
    if (canjeArea) {
      canjeArea.innerHTML = `
        <div class="canje-result-display animate-pop">
          <div class="bill-10soles-card">
            <div class="bill-header">BANCO CENTRAL DE RESERVA DEL PERÚ</div>
            <div class="bill-body">
              <span class="bill-portrait">🎵</span>
              <div class="bill-info">
                <strong>10 SOLES</strong>
                <small>Chabuca Granda (1 Decena)</small>
              </div>
              <span class="bill-val">10</span>
            </div>
          </div>
          <span class="plus-sign">+</span>
          <div class="coin-item coin-1sol animate-float">
            <div class="coin-face">
              <span class="coin-currency">S/</span>
              <span class="coin-num">1</span>
            </div>
            <span class="coin-sublabel">1 Unidad</span>
          </div>
        </div>
        <p class="canje-explanation">
          <strong>11 = 1 Decena (S/ 10) + 1 Unidad (S/ 1)</strong>
        </p>
        <button id="btn-finish-mission" class="btn-primary animate-bounce-subtle" style="margin-top: 15px;">
          🏆 ¡Completar Pedido y Reclamar Estrella!
        </button>
      `;

      this.setDialogue(
        '👧🏽',
        'Lucía',
        '¡Increíble! Ahora tengo 1 billete de 10 soles y 1 moneda de 1 sol suelta: ¡exactamente una decena y una unidad!',
        true
      );

      const finishBtn = document.getElementById('btn-finish-mission');
      if (finishBtn) {
        finishBtn.addEventListener('click', () => this.showVictoryModal());
      }
    }
  }

  showVictoryModal() {
    this.sound.playSuccessFanfare();

    const modal = document.createElement('div');
    modal.className = 'victory-modal-overlay animate-fade-in';
    modal.innerHTML = `
      <div class="victory-card animate-pop">
        <div class="victory-badge">⭐</div>
        <h2 class="victory-title">¡Misión Cumplida!</h2>
        <p class="victory-subtitle">Has ganado la insignia:</p>
        <div class="badge-title">🎖️ Experto en el Mercado</div>
        <div class="cneb-stamp">
          <span>Competencia CNEB Lograda:</span>
          <strong>Resuelve problemas de cantidad con canjes en Soles</strong>
        </div>
        <button id="btn-play-again" class="btn-primary">
          🔄 Jugar de Nuevo
        </button>
      </div>
    `;

    document.body.appendChild(modal);

    const againBtn = modal.querySelector('#btn-play-again');
    againBtn.addEventListener('click', () => {
      modal.remove();
      this.showScene1Intro();
    });
  }
}

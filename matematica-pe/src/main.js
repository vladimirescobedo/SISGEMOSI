// main.js - Punto de entrada de la aplicación Matemáticas Divertidas Perú
import { SoundEngine } from './components/SoundEngine.js';
import { NumberLine } from './components/NumberLine.js';
import { CoinTray } from './components/CoinTray.js';
import { DiagnosticEngine } from './components/DiagnosticEngine.js';
import { BodegaGame } from './modules/ciclo3/bodega/BodegaGame.js';

document.addEventListener('DOMContentLoaded', () => {
  // 1. Inicializar Motores Centrales
  const soundEngine = new SoundEngine();
  const diagnosticEngine = new DiagnosticEngine();

  // 2. Montar Componentes Reutilizables
  const numberLineContainer = document.getElementById('number-line-stage');
  const pouchContainer = document.getElementById('pouch-container');
  const trayContainer = document.getElementById('tray-container');

  const numberLine = new NumberLine(numberLineContainer, {
    min: 0,
    max: 15,
    initialPosition: 0,
    soundEngine
  });

  const coinTray = new CoinTray(pouchContainer, trayContainer, {
    soundEngine
  });

  // 3. Montar y Arrancar Módulo 1: "La Bodega de don Mateo"
  const bodegaGame = new BodegaGame(document.getElementById('app-root'), {
    soundEngine,
    numberLine,
    coinTray,
    diagnosticEngine
  });

  bodegaGame.start();

  // 4. Configurar controles de audio en el header
  const btnToggleSound = document.getElementById('btn-toggle-sound');
  const btnToggleVoice = document.getElementById('btn-toggle-voice');

  if (btnToggleSound) {
    btnToggleSound.addEventListener('click', () => {
      soundEngine.soundEnabled = !soundEngine.soundEnabled;
      btnToggleSound.textContent = soundEngine.soundEnabled ? '🔊 Efectos: ON' : '🔈 Efectos: OFF';
    });
  }

  if (btnToggleVoice) {
    btnToggleVoice.addEventListener('click', () => {
      soundEngine.speechEnabled = !soundEngine.speechEnabled;
      if (!soundEngine.speechEnabled) {
        soundEngine.stopSpeech();
      }
      btnToggleVoice.textContent = soundEngine.speechEnabled ? '🗣️ Voz: ON' : '🔇 Voz: OFF';
    });
  }

  // Desbloquear contexto de audio con la primera interacción del usuario
  document.body.addEventListener('click', () => {
    soundEngine.resume();
  }, { once: true });
});

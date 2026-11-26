// SoundEngine.js - Motor de efectos sonoros y síntesis de voz (Web Audio API & Web Speech API)
// Diseñado para funcionar 100% offline sin necesidad de descargar archivos de audio pesados.

export class SoundEngine {
  constructor() {
    this.ctx = null;
    this.synth = window.speechSynthesis || null;
    this.voice = null;
    this.soundEnabled = true;
    this.speechEnabled = true;
    this.initAudioContext();
    this.initVoices();
  }

  initAudioContext() {
    try {
      const AudioCtx = window.AudioContext || window.webkitAudioContext;
      if (AudioCtx) {
        this.ctx = new AudioCtx();
      }
    } catch (e) {
      console.warn("Web Audio API no soportado:", e);
    }
  }

  initVoices() {
    if (!this.synth) return;
    const loadVoices = () => {
      const voices = this.synth.getVoices();
      // Buscar voz en español peruano o latinoamericano, fallback a cualquier español
      this.voice = voices.find(v => v.lang === 'es-PE') ||
                   voices.find(v => v.lang.startsWith('es-419')) ||
                   voices.find(v => v.lang.startsWith('es-US')) ||
                   voices.find(v => v.lang.startsWith('es')) ||
                   voices[0] || null;
    };
    loadVoices();
    if (this.synth.onvoiceschanged !== undefined) {
      this.synth.onvoiceschanged = loadVoices;
    }
  }

  resume() {
    if (this.ctx && this.ctx.state === 'suspended') {
      this.ctx.resume();
    }
  }

  // Reproducir efectos procedimentales de sonido mediante síntesis de ondas
  playCoinDrop() {
    if (!this.soundEnabled || !this.ctx) return;
    this.resume();
    const t = this.ctx.currentTime;

    // Tono metálico de moneda peruana (chink!)
    const osc = this.ctx.createOscillator();
    const gain = this.ctx.createGain();
    osc.type = 'sine';
    osc.frequency.setValueAtTime(2200, t);
    osc.frequency.exponentialRampToValueAtTime(1400, t + 0.08);

    gain.gain.setValueAtTime(0.3, t);
    gain.gain.exponentialRampToValueAtTime(0.01, t + 0.12);

    osc.connect(gain);
    gain.connect(this.ctx.destination);
    osc.start(t);
    osc.stop(t + 0.13);
  }

  playStepDing(stepNumber = 1) {
    if (!this.soundEnabled || !this.ctx) return;
    this.resume();
    const t = this.ctx.currentTime;

    // Tono ascendente según el número de paso en la recta numérica
    const baseFreq = 380 + (stepNumber * 25);
    const osc = this.ctx.createOscillator();
    const gain = this.ctx.createGain();
    osc.type = 'triangle';
    osc.frequency.setValueAtTime(baseFreq, t);

    gain.gain.setValueAtTime(0.25, t);
    gain.gain.exponentialRampToValueAtTime(0.001, t + 0.2);

    osc.connect(gain);
    gain.connect(this.ctx.destination);
    osc.start(t);
    osc.stop(t + 0.22);
  }

  playSuccessFanfare() {
    if (!this.soundEnabled || !this.ctx) return;
    this.resume();
    const notes = [523.25, 659.25, 783.99, 1046.50]; // Do, Mi, Sol, Do agudo
    notes.forEach((freq, idx) => {
      const t = this.ctx.currentTime + (idx * 0.12);
      const osc = this.ctx.createOscillator();
      const gain = this.ctx.createGain();
      osc.type = 'sine';
      osc.frequency.setValueAtTime(freq, t);

      gain.gain.setValueAtTime(0.3, t);
      gain.gain.exponentialRampToValueAtTime(0.001, t + 0.35);

      osc.connect(gain);
      gain.connect(this.ctx.destination);
      osc.start(t);
      osc.stop(t + 0.36);
    });
  }

  playSoftBoing() {
    if (!this.soundEnabled || !this.ctx) return;
    this.resume();
    const t = this.ctx.currentTime;
    const osc = this.ctx.createOscillator();
    const gain = this.ctx.createGain();
    osc.type = 'sine';
    osc.frequency.setValueAtTime(320, t);
    osc.frequency.exponentialRampToValueAtTime(140, t + 0.25);

    gain.gain.setValueAtTime(0.2, t);
    gain.gain.exponentialRampToValueAtTime(0.01, t + 0.3);

    osc.connect(gain);
    gain.connect(this.ctx.destination);
    osc.start(t);
    osc.stop(t + 0.31);
  }

  playCashRegister() {
    if (!this.soundEnabled || !this.ctx) return;
    this.resume();
    const t = this.ctx.currentTime;
    const osc = this.ctx.createOscillator();
    const gain = this.ctx.createGain();
    osc.type = 'square';
    osc.frequency.setValueAtTime(987.77, t); // Si
    osc.frequency.setValueAtTime(1318.51, t + 0.1); // Mi agudo

    gain.gain.setValueAtTime(0.2, t);
    gain.gain.exponentialRampToValueAtTime(0.01, t + 0.4);

    osc.connect(gain);
    gain.connect(this.ctx.destination);
    osc.start(t);
    osc.stop(t + 0.42);
  }

  // Voz en off amigable (Narrador o Don Mateo)
  speak(text, onComplete = null) {
    if (!this.speechEnabled || !this.synth) {
      if (onComplete) onComplete();
      return;
    }

    this.synth.cancel(); // Cancelar locución previa
    const utterance = new SpeechSynthesisUtterance(text);
    if (this.voice) {
      utterance.voice = this.voice;
    }
    utterance.rate = 0.95; // Ritmo infantil claro y pausado
    utterance.pitch = 1.05; // Tono cálido

    if (onComplete) {
      utterance.onend = onComplete;
      utterance.onerror = onComplete;
    }

    this.synth.speak(utterance);
  }

  stopSpeech() {
    if (this.synth) {
      this.synth.cancel();
    }
  }
}

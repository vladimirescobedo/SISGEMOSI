// DiagnosticEngine.js - Motor de Diagnóstico Pedagógico y Retroalimentación Formativa
// Basado en el enfoque por competencias del CNEB (Resuelve problemas de cantidad)

export class DiagnosticEngine {
  constructor() {}

  /**
   * Evalúa el pago actual respecto al objetivo solicitado
   * @param {number} currentAmount - Monto acumulado en soles
   * @param {number} targetAmount - Monto esperado
   * @param {string} itemLabel - Nombre del producto (ej. "las manzanas")
   * @returns {Object} Diagnóstico con estado, mensaje guiado y acción recomendada
   */
  evaluatePayment(currentAmount, targetAmount, itemLabel = "el pedido") {
    const diff = currentAmount - targetAmount;

    if (diff === 0) {
      return {
        status: 'CORRECT',
        code: 'EXACT_MATCH',
        title: '¡Monto Exacto!',
        message: `¡Excelente! Has reunido exactamente S/ ${targetAmount} soles para pagar ${itemLabel}.`,
        sound: 'success'
      };
    }

    if (diff < 0) {
      const missing = Math.abs(diff);
      return {
        status: 'INCOMPLETE',
        code: 'UNDER_PAYMENT',
        title: 'Aún falta un poquito',
        message: `Tenemos S/ ${currentAmount} soles, pero ${itemLabel} cuesta S/ ${targetAmount}. Nos faltan S/ ${missing} sol${missing > 1 ? 'es' : ''} más en la bandeja.`,
        missingAmount: missing,
        sound: 'hint'
      };
    }

    // diff > 0
    return {
      status: 'OVERFLOW',
      code: 'OVER_PAYMENT',
      title: '¡Nos pasamos un poco!',
      message: `En la bandeja hay S/ ${currentAmount} soles. Como ${itemLabel} cuesta S/ ${targetAmount}, has colocado S/ ${diff} sol${diff > 1 ? 'es' : ''} de más. Puedes tocar alguna moneda para retirarla.`,
      surplusAmount: diff,
      sound: 'hint'
    };
  }

  /**
   * Diagnóstico del canje de decenas a unidades
   * 10 monedas de 1 Sol = 1 billete de 10 Soles (Chabuca Granda)
   */
  evaluateCanje(coinsCount, hasTenSolBill) {
    if (coinsCount >= 10 && !hasTenSolBill) {
      return {
        canCanje: true,
        title: '¡Oportunidad de Canje!',
        message: '¡Tienes 10 o más monedas sueltas! En el Perú, podemos canjear 10 monedas de 1 sol por un billete nuevo de 10 soles de Chabuca Granda. ¡Arrastra las monedas a la alcancía mágica!'
      };
    }

    return {
      canCanje: false,
      title: 'Canje completado',
      message: 'Tienes 1 decena (el billete de 10 soles) y 1 unidad suelta (la moneda de 1 sol).'
    };
  }
}

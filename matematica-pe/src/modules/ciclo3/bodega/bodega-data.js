// bodega-data.js - Datos y configuración curricular del Módulo 1 según el CNEB

export const BODEGA_DATA = {
  id: 'ciclo3_bodega_mateo',
  title: 'La Bodega de don Mateo',
  grade: 'Ciclo III (2.° grado de primaria / 6-7 años)',
  competence: '1. Resuelve problemas de cantidad',
  performanceCNEB: 'Emplea estrategias y procedimientos de cálculo para resolver problemas aditivos con canjes usando el sistema monetario nacional (soles).',
  characters: {
    shopkeeper: {
      name: 'Don Mateo',
      avatar: '👨🏽‍🦳',
      role: 'Bodeguero del barrio'
    },
    buyer: {
      name: 'Lucía',
      avatar: '👧🏽',
      role: 'Estudiante de primaria'
    }
  },
  items: [
    {
      id: 'manzanas',
      name: '1 kilo de Manzanas Delicia',
      icon: '🍎',
      price: 4,
      color: '#ef4444'
    },
    {
      id: 'mandarinas',
      name: '1 bolsa de Mandarinas sin pepa',
      icon: '🍊',
      price: 7,
      color: '#f97316'
    }
  ],
  totalExpected: 11,
  reward: {
    title: 'Experto en el Mercado',
    stars: 3,
    badge: '⭐'
  }
};

const distribucionActividadesComerciales = {
  "nombreCiclo": "Técnico en Actividades Comerciales",
  "totalHorasCiclo": 2000,
  "cursos": [
    {
      "curso": 1,
      "totalHorasCurso": 1000,
      "modulos": [
        {
          "codigo": "0156",
          "nombre": "Inglés profesional GM",
          "abreviatura" : "ING",
          "horasSemanales": 6,
          "horasTotales": 202
        },
        {
          "codigo": "1226",
          "nombre": "Marketing en la actividad comercial",
          "abreviatura" : "MAC",
          "horasSemanales": 4,
          "horasTotales": 133
        },
        {
          "codigo": "1229",
          "nombre": "Gestión de compras",
          "abreviatura" : "GEC",
          "horasSemanales": 3,
          "horasTotales": 100
        },
        {
          "codigo": "1231",
          "nombre": "Dinamización del punto de venta",
          "abreviatura" : "DPV",
          "horasSemanales": 5,
          "horasTotales": 166
        },
        {
          "codigo": "1232",
          "nombre": "Procesos de venta",
          "abreviatura" : "PRV",
          "horasSemanales": 5,
          "horasTotales": 166
        },
        {
          "codigo": "1233",
          "nombre": "Aplicaciones informáticas para el comercio",
          "abreviatura" : "AIC",
          "horasSemanales": 4,
          "horasTotales": 133
        },
        {
          "codigo": "1709",
          "nombre": "Itinerario personal para la empleabilidad I",
          "abreviatura" : "IPEI",
          "horasSemanales": 3,
          "horasTotales": 100
        }
      ]
    },
    {
      "curso": 2,
      "totalHorasCurso": 1000,
      "modulos": [
        {
          "codigo": "1227",
          "nombre": "Gestión de un pequeño comercio",
          "abreviatura" : "GPC",
          "horasSemanales": 5,
          "horasTotales": 166
        },
        {
          "codigo": "1228",
          "nombre": "Técnicas de almacén",
          "abreviatura" : "TDA",
          "horasSemanales": 4,
          "horasTotales": 133
        },
        {
          "codigo": "1230",
          "nombre": "Venta técnica",
          "abreviatura" : "VET",
          "horasSemanales": 4,
          "horasTotales": 133
        },
        {
          "codigo": "1234",
          "nombre": "Servicios de atención comercial",
          "abreviatura" : "SAC",
          "horasSemanales": 3,
          "horasTotales": 100
        },
        {
          "codigo": "1235",
          "nombre": "Comercio electrónico",
          "abreviatura" : "COE",
          "horasSemanales": 4,
          "horasTotales": 133
        },
        {
          "codigo": "1710",
          "nombre": "Itinerario personal para la empleabilidad II",
          "abreviatura" : "IPEII",
          "horasSemanales": 3,
          "horasTotales": 100
        },
        {
          "codigo": "X-I",
          "nombre": "Inglés Oral para Entornos Profesionales",
          "abreviatura" : "OPT",
          "horasSemanales": 3,
          "horasTotales": 100,
          "nota": "Espacio para módulos optativos ofertados por el centro."
        },
        {
          "codigo": "OPT-OFGC",
          "nombre": "Ofimática en la Gestión Económica y Comercial de una Empresa",
          "abreviatura" : "OFGC",
          "horasSemanales": 3,
          "horasTotales": 100,
          "nota": "Espacio para módulos optativos ofertados por el centro."
        },
        {
          "codigo": "OPT-IAMC",
          "nombre": "Inteligencia Artificial para el Marketing y el Comercio",
          "abreviatura" : "IAMC",
          "horasSemanales": 3,
          "horasTotales": 100,
          "nota": "Espacio para módulos optativos ofertados por el centro."
        },
        {
          "codigo": "1708020",
          "nombre": "Sostenibilidad aplicada al sistema productivo",
          "abreviatura" : "SSP",
          "horasSemanales": 1,
          "horasTotales": 34
        },
        {
          "codigo": "1664020",
          "nombre": "Digitalización aplicada al sistema productivo GM",
          "abreviatura" : "DSP",
          "horasSemanales": 1,
          "horasTotales": 34
        },
        {
          "codigo": "1713",
          "nombre": "Proyecto intermodular",
          "abreviatura" : "PRO",
          "horasSemanales": 2,
          "horasTotales": 67
        }
      ]
    }
  ],
  "formacionCentrosTrabajo": {
    "nombre": "Formación en Centros de Trabajo",
    "abreviatura" : "FCT",
    "codigo": "FCT",
    "horasTotales": 380 // La FCT para este ciclo según normativa suele ser de 380-410h
  }
};

  const distribucionFPBasica = {
  "nombreCiclo": "Título Profesional Básico en Servicios Administrativos",
  "totalHorasCiclo": 2000,
  "cursos": [
    {
      "curso":1,
      "totalHorasCurso":1000,
      "modulos":[
        {},
        {}
      ]
    },
  {
      "curso": 2,
      "totalHorasCurso": 1000,
      "modulos": [
        {
          "codigo": "3160",
          "nombre": "Proyecto Intermodular de aprendizaje colaborativo",
          "abreviatura" : "PIAC",
          "horasSemanales": 1,
          "horasTotales": 25
        }]}]};

const distribucionesCiclos = [
  distribucionGestionAdministrativa,
  distribucionActividadesComerciales,
  distribucionFPBasica
];
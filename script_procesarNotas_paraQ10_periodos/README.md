📘 Proyecto de Consolidación y Carga de Notas en MongoDB

Este proyecto procesa archivos de Excel con las sábanas de notas descriptivas de distintos grados, limpia y transforma los datos, y finalmente los inserta en una base de datos MongoDB Atlas para su consulta centralizada.

🚀 Tecnologías utilizadas

Python 3.12

Pandas
 → procesamiento de datos

PyMongo
 → conexión a MongoDB

MongoDB Atlas
 → base de datos en la nube

Archivos Excel (.xlsx) → fuente de notas académicas


.
├── periodos/
│   ├── Sabana_de_notas_descriptiva_11.xlsx
│   ├── Sabana_de_notas_descriptiva_10.xlsx
│   └── ... (archivos de los demás grados)
├── procesarNotas_11_10.py
├── procesarNotas_1_9.py
├── main.py
├── consolidado.json
└── README.md


git clone <repo-url>
cd proyecto-notas

python -m venv venv
source venv/bin/activate   # en Linux/Mac
venv\Scripts\activate      # en Windows

pip install pandas pymongo openpyxl

python main.py


Qué hace main.py:

Procesa cada archivo de notas según el grado:

Grados 11 y 10 → función procesarNotas

Grados 9 a 1 → función procesarNotas_1_9

Limpia los datos:

Elimina filas y columnas innecesarias.

Renombra las columnas.

Convierte notas a valores numéricos.

Crea columnas faltantes con valor 0 (entero).

Añade columnas adicionales (observaciones, metas, rep_eva).

Filtra los datos por período (PERIODO 1, PERIODO 2, etc.).

Concatena todos los grados en un único DataFrame.

Exporta los resultados a un archivo consolidado.json.

Inserta los datos en MongoDB Atlas en la base test, colección studentnotes.


--------------------------------------- 

Ejemplo de Actualización desde mongodb

Filtrar:

{
  grupo: { $in: ["8. A", "10. B"] },
  periodo: "TERCER PERIODO",
  tecnologia: { $gte: 3, $lte: 4 }         // cambiar el área
}

{
  grupo: { $in: ["9. A","9. B"] },
  periodo: "CUARTO PERIODO",
  $expr: {
    $and: [
      {
        $gte: [
          { $convert: { input: "$civica_y_constitucion", to: "double", onError: null, onNull: null } },
          3
        ]
      },
      {
        $lte: [
          { $convert: { input: "$civica_y_constitucion", to: "double", onError: null, onNull: null } },
          3.95
        ]
      }
    ]
  }
}

{
  grupo: {
    $in: ["10. B", "11. A", "11. B"]
  },
  periodo: {
    $in: [
     
      "TERCER PERIODO",
      "CUARTO PERIODO"
    ]
  },
  $expr: {
    $and: [
      {
        $gte: [
          {
            $convert: {
              input: "$filosofia",
              to: "double",
              onError: null,
              onNull: null
            }
          },
          3
        ]
      },
      {
        $lte: [
          {
            $convert: {
              input: "$filosofia",
              to: "double",
              onError: null,
              onNull: null
            }
          },
          3.95
        ]
      }
    ]
  }
}

despues cambiar texto:

{
  $set: {
    observaciones_civica_y_constitucion : "El estudiante alcanzó los desempeños básicos en el área de Cívica, demostrando conocimientos generales sobre la convivencia, los valores ciudadanos, los derechos y deberes, y la importancia de la participación responsable en la sociedad. Reconoce la importancia del respeto por las normas y las relaciones interpersonales; sin embargo, requiere fortalecer su pensamiento crítico, su sentido de responsabilidad y la aplicación de los principios de ciudadanía en las situaciones de la vida escolar y cotidiana.",
    
    metas_civica_y_constitucion: "Fortalecer las competencias ciudadanas mediante el análisis y la reflexión sobre situaciones sociales y escolares, promoviendo el respeto por los derechos humanos, el cumplimiento de los deberes, la resolución pacífica de conflictos y la participación democrática. Se propone que el estudiante desarrolle actividades y proyectos de reflexión ciudadana que le permitan asumir una postura crítica y demostrar, mediante acciones concretas, compromiso, respeto, responsabilidad y sentido de pertenencia en su comunidad educativa.",
    
     
  }
}

{
  $set: {
    observaciones_educacion_cristiana: "La estudiante alcanza los logros básicos del área en el cierre de su bachillerato, demostrando comprensión de los principios éticos fundamentales, aunque con un desempeño intermitente en la recta final del año.",
    
    metas_educacion_cristiana: "Actuar con integridad, responsabilidad social y coherencia ética en todos los escenarios de su vida adulta, asumiendo las consecuencias de sus decisiones con madurez.",

    rep_eva_tecnologia:"Presentó dificultades en el cumplimiento de las normas de clase, el trabajo colaborativo y la participación en las actividades deportivas."
  }
}

{
  $set: {
    observaciones_idioma_extranjero: "...",

    metas_idioma_extranjero: "...",
    
    rep_eva_idioma_extranjero:"...",
}
}
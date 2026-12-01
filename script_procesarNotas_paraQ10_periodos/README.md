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
  grupo: { $in: ["6. B"] },
  periodo: "CUARTO PERIODO",
  $expr: {
    $and: [
      {
        $gte: [
          { $convert: { input: "$matematicas", to: "double", onError: null, onNull: null } },
          3
        ]
      },
      {
        $lte: [
          { $convert: { input: "$matematicas", to: "double", onError: null, onNull: null } },
          3.95
        ]
      }
    ]
  }
}

despues cambiar texto:

{
  $set: {
    observaciones_matematicas: "Durante el periodo se trabajaron áreas, perímetros, volúmenes y tablas de frecuencia de doble entrada. Algunos estudiantes presentaron dificultades en la comprensión y aplicación de los procedimientos matemáticos. Se evidenció falta de compromiso en la entrega oportuna de trabajos y preparación para las evaluaciones, afectando los resultados académicos. Se recomienda fortalecer los hábitos de estudio, el repaso constante, la responsabilidad y la práctica de ejercicios para mejorar la comprensión y el desempeño en el área.",
    
    metas_matematicas: "Fortalecer la comprensión y aplicación de fórmulas de áreas, perímetros y volúmenes. 2. Mejorar la interpretación y organización de información en tablas de frecuencia de doble entrada. 3. Desarrollar habilidades para resolver situaciones problema mediante procedimientos paso a paso. 4. Cumplir oportunamente con la entrega de talleres, tareas y actividades asignadas. 5. Fortalecer los hábitos de estudio y la preparación para las evaluaciones. 6. Demostrar mayor responsabilidad, autonomía y compromiso con el aprendizaje. Meta general: Consolidar las competencias matemáticas mediante la práctica constante, la comprensión de procedimientos y el cumplimiento responsable de los compromisos académicos.",
    
     rep_eva_idioma_extranjero:"Durante el cuarto periodo se desarrollaron los temas de áreas, perímetros, volúmenes y tablas de frecuencia de doble entrada. Se evidenciaron dificultades en la comprensión y aplicación de algunos procedimientos matemáticos, así como en la interpretación de situaciones problema. Es necesario fortalecer los hábitos de estudio, la práctica constante y la preparación para las evaluaciones. Asimismo, se requiere mayor responsabilidad en la entrega oportuna de trabajos y actividades, con el fin de mejorar el desempeño académico y avanzar en la adquisición de las competencias del área.",
  }
}

{
  $set: {
    observaciones_educacion_cristiana: "La estudiante alcanza los logros básicos del área en el cierre de su bachillerato, demostrando comprensión de los principios éticos fundamentales, aunque con un desempeño intermitente en la recta final del año.",
    
    metas_educacion_cristiana: "Actuar con integridad, responsabilidad social y coherencia ética en todos los escenarios de su vida adulta, asumiendo las consecuencias de sus decisiones con madurez.",

    
  }
}

{
  $set: {
    observaciones_idioma_extranjero: "...",

    metas_idioma_extranjero: "...",
    
    rep_eva_idioma_extranjero:"...",
}
}
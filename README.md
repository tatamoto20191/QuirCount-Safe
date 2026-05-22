# QuirCount Safe

QuirCount Safe es un prototipo académico desarrollado en Python y Streamlit para registrar, consultar y hacer seguimiento al conteo quirúrgico de instrumental, gasas, compresas, agujas, hojas de bisturí e insumos utilizados durante un procedimiento quirúrgico.

## Objetivo

Fortalecer la trazabilidad del conteo quirúrgico y contribuir a la seguridad del paciente mediante un registro digital que evidencie:

- Quién realizó el conteo.
- Cuándo se realizó.
- En qué sala quirúrgica.
- En qué paciente.
- En qué procedimiento.
- Qué elementos fueron contados.
- Cuál fue el resultado del conteo.

## Funciones principales

- Registro de datos del paciente.
- Registro de datos del procedimiento quirúrgico.
- Registro del equipo quirúrgico.
- Conteo inicial.
- Registro de elementos adicionales abiertos durante la cirugía.
- Conteo antes del cierre.
- Conteo final.
- Cálculo automático de cantidad esperada.
- Alertas por diferencias en el conteo.
- Consulta de registros.
- Descarga de evidencia en CSV y Excel.
- Auditoría interna del archivo de registros.

## Fórmula principal

```text
Cantidad esperada = cantidad inicial + cantidad adicional
```

## Archivos del proyecto

```text
QuirCount-Safe/
├── app.py
├── requirements.txt
├── README.md
├── .gitignore
├── .streamlit/
│   └── config.toml
└── data/
    └── .gitkeep
```

## Ejecución local

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Despliegue en Streamlit Community Cloud

1. Subir estos archivos a un repositorio de GitHub.
2. Entrar a Streamlit Community Cloud.
3. Seleccionar el repositorio.
4. En Main file path escribir:

```text
app.py
```

5. Presionar Deploy.

## Advertencia

Este software es un prototipo académico. No reemplaza los protocolos institucionales, la verificación verbal del equipo quirúrgico ni el juicio clínico del personal de salud. Para pruebas académicas se recomienda utilizar datos ficticios.

# INSIDE PPTX Generator

**Generador automático de presentaciones PowerPoint sobre INSIDE (Gestión de expedientes y documentos electrónicos de la AGE)**

Este proyecto forma parte del *Caso Práctico 2 – Generación de Presentación* del curso  
**“Programación con Inteligencia Artificial: Introducción y gestión con LLMs (INAP)”**.  
El objetivo es demostrar el uso de la IA generativa y de la programación asistida para **automatizar la creación de documentación técnica o divulgativa**, en este caso una presentación estructurada en formato `.pptx`.

---

## 🧩 Descripción breve del proceso seguido

El proceso comenzó utilizando **ChatGPT (modelo GPT-5)** como herramienta de **asistencia en generación de código**, aplicando los conocimientos adquiridos durante el curso sobre *IA Generativa, LLMs y automatización de documentación*.  
El código se desarrolló en **Python 3** empleando la librería **[`python-pptx`](https://python-pptx.readthedocs.io/)** para construir la presentación de manera totalmente programática.  

El tema elegido es **INSIDE**, sistema de la Administración General del Estado que permite la gestión, almacenamiento e intercambio de documentos y expedientes electrónicos cumpliendo el **Esquema Nacional de Interoperabilidad (ENI)**.  
La presentación se genera automáticamente con los siguientes apartados:

1. Portada  
2. Índice  
3. ¿Qué es INSIDE?  
4. Marco normativo e interoperabilidad  
5. Funcionalidades clave  
6. Integración y remisión a Justicia  
7. Conclusiones  

Los textos se basan en fuentes oficiales del **Portal CTT** y documentación pública del INSIDE.  
El formato usa colores institucionales azules, tipografía sencilla y pies de página automáticos.  
El script produce el archivo `INSIDE_AGE_presentacion.pptx` sin necesidad de plantillas externas, cumpliendo así el requisito de *generación de una presentación mediante código*.

---

## ⚙️ Requisitos

- Python 3.9 o superior  
- Librería `python-pptx`

Instalación:

```bash
pip install -r requirements.txt

# Comparador de códigos

App de Streamlit que toma una o varias boletas en PDF (formato "Pedido N°"), extrae los códigos
de la primera columna y verifica si están en la columna A de un Excel.

## Usar en local

```
pip install -r requirements.txt
streamlit run comparador_codigos.py
```

## Publicar en Streamlit Cloud

1. Crear un repositorio en GitHub y subir `comparador_codigos.py`, `comparador.py` y `requirements.txt`.
2. Entrar a https://share.streamlit.io con tu cuenta de GitHub → **Create app**.
3. Elegir el repositorio, rama `main` y archivo principal `comparador_codigos.py` → **Deploy**.
4. Te da una URL fija que podés abrir desde el trabajo.

> Si el repo es público, cualquiera con la URL puede abrir la app (los archivos que subas no
> se guardan). Si preferís, en la configuración de la app podés restringir el acceso a emails puntuales.

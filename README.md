# PEF Concesión Tramo Oriental

Modelo financiero de la concesión del Tramo Oriental (20 años, 2026–2045) y app de Streamlit para sensibilizarlo.

El modelo replica en Python la planilla *TRAMO ORIENTAL - 15-09-25 - CC 20 años - corregido.xlsx*. Con los supuestos base da los mismos resultados:

| Métrica | Valor |
|---|---|
| TIR nominal | 26,38 % |
| VAN (10 %) | $ 172.483 M |
| Retorno VAN/VAE | 15,00 % |
| Payback obras | año 12 |

## Qué se puede sensibilizar

- UTEQUIS (sensibilidad global, delta 7 categorías, crecimiento del tránsito, rampa años 2–5)
- Tarifa base desde el año 2, o buscarla con un botón para lograr un ratio VAN/VAE objetivo a la tasa de descuento que elijas
- CAPEX: obras y repavimentación
- OPEX: global y por rubro
- Impuestos: Ganancias, IIBB, IVA, débitos y créditos, sellos, tasas, tope de intereses y variante de amortización
- Crédito: monto, tasa (TNA), plazo en cuotas anuales (1 a 19) y sistema francés o alemán

El plazo de concesión es fijo en 20 años. Todo cambio de supuestos impacta desde 2027; 2026 queda siempre con los valores del proyecto (salvo el monto del crédito, que se desembolsa en 2026).

## Archivos

| Archivo | Para qué sirve |
|---|---|
| `app.py` | App de Streamlit |
| `modelo_tramo_oriental.py` | Modelo de cálculo (también se usa desde la terminal) |
| `test_modelo.py` | Comprueba que el modelo siga dando lo mismo que el Excel |
| `requirements.txt` | Dependencias |

## Correr en tu computadora

```bash
python -m venv .venv
source .venv/bin/activate        # en Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

Se abre en el navegador en `http://localhost:8501`.

Desde la terminal, sin la app:

```bash
python modelo_tramo_oriental.py --validar
python modelo_tramo_oriental.py --tasa 0.085 --cuotas 10 --objetivo-retorno 0.15
python modelo_tramo_oriental.py --sensibilidades --excel resultados.xlsx
```

## Publicar en Streamlit Community Cloud

1. Subí esta carpeta a un repositorio de GitHub.
2. Entrá a <https://share.streamlit.io> con tu cuenta de GitHub.
3. Elegí **Create app**, después el repositorio y la rama `main`, y como archivo principal `app.py`.
4. Deploy. Cada `git push` a `main` actualiza la app.

Los datos del proyecto (montos de obras, OPEX, tránsito) están dentro de `modelo_tramo_oriental.py`. Si son confidenciales, usá un repositorio **privado** y, en la configuración de la app en Streamlit Cloud, limitá quién puede verla.

---

Modelo y app armados y diseñados por **Mg. Germán Ariel Fuentes**.

# Buscador de hospitales por plan · TAG Risk Management

Página web estática para consultar a qué hospitales tiene acceso un asegurado según su aseguradora y su plan de gastos médicos. También permite buscar un hospital y ver qué aseguradoras y planes lo incluyen.

## Estructura

```
index.html               La página (HTML, CSS y JS en un solo archivo)
data/hospitales.json     Red de hospitales, generada desde el Excel
assets/                  Imagotipo TAG y favicon
scripts/excel_a_json.py  Convierte el Excel en data/hospitales.json
```

No necesita build ni dependencias: es un sitio estático.

## Subir a GitHub y Vercel

1. Crea un repositorio nuevo en GitHub (por ejemplo `buscador-hospitales-tag`) y sube estos archivos tal cual.
2. En Vercel: **Add New → Project → Import** el repositorio.
3. Framework Preset: **Other**. Deja vacíos Build Command y Output Directory.
4. **Deploy.** Cada `push` a `main` vuelve a publicar el sitio.

> Para probarlo en tu computadora, abre una terminal en la carpeta y ejecuta `python -m http.server 8000`; luego entra a http://localhost:8000. Si abres `index.html` con doble clic, el navegador bloquea la lectura del JSON.

## Actualizar la red de hospitales

1. Instala la dependencia una sola vez: `pip install openpyxl`
2. Ejecuta con el Excel nuevo (mismo formato de hojas):
   ```
   python scripts/excel_a_json.py "Red_de_hospitales_por_aseguradoras_DD-MM-AAAA.xlsx"
   ```
   La fecha del nombre del archivo se muestra en la página como fecha de actualización.
3. Haz commit y push de `data/hospitales.json`. Vercel publica solo.

## Cómo se interpreta el Excel

| Aseguradora | Hojas que se usan | Planes |
|---|---|---|
| GNP | `Hospitales GNP`, `GNP Mexico y Mty` + CG de cada producto | Línea Azul (Premium → Flexible Cuarzo), Premier 100–400, Personaliza Fija y Variable con acceso Amplio o Esencial (hospitales nivel A–C), Versátil (cualquier nivel 100–400), Línea Azul Esencial 200 y 300 |
| AXA | `Hospitales AXA` + CG Plus (0066-2016), folleto y CG Flex Plus | Plus (plan anterior) gama 360–90; Flex Plus gama Diamante, Esmeralda, Zafiro |
| Allianz | `HSP` (directorio nacional), imagen de la hoja `ALLIANZ` + CG Nacionales e Internacional sin límite 2025 | Internacional, Máster, Amplio, Clásico |
| Banorte | `Hospitales BANORTE-Total`, `Hospital BANORTE-Esencial` + CG Médico Total y Médico Esencial | Médico Total, Médico Esencial |
| BUPA | `BUPA NACIONAL`, `BUPA VITAL` + CG Nacional Plus, Nacional Vital y Global (2026) | Nacional Plus (todos los hospitales de México), Nacional Vital (red cerrada), Global Elite, Global Premier, Global Select |
| BX+ | `Hospitales BXMAS` + CG Únikuz | GMM BX+ (plan anterior) Alto/Medio/Estándar, Únikuz Elite/Plus/Estándar |
| MAPFRE | `MAPFRE-Plan a Tu Medida`, `Hospitales MAPFRE` + CG 2026 | Protección Médica a tu Medida: Red Amplia, Completa, Óptima, Esencial |
| Plan Seguro | `Hospitales PLAN SEGURO` + tabla "Parámetros flexibles" + CG 2026 (CNSF-H0701-0099 y 0100) | Óptimo Plus, Óptimo, Avanzado, Intermedio y Esencial, cada uno con los niveles hospitalarios que permite (nivel N = Serie N) |

- **Planes por niveles:** un plan de nivel alto incluye también los hospitales de los niveles inferiores (se puede desactivar en la página). Los hospitales de nivel superior se muestran aparte como "no incluidos".
- Para GNP Línea Azul, Premier, Personaliza y Esencial, AXA Plus y Flex Plus, Allianz, Únikuz, MAPFRE y todos los planes de Plan Seguro, la página muestra cuánto cambia el coaseguro si te atiendes en otro nivel (campo `penal`, tomado de las condiciones generales).
- Planes con `libre: true` (Versátil, Personaliza) no fijan un nivel: muestran todos sus hospitales agrupados por nivel.
- Si un hospital no trae teléfono o dirección en su fila, se completa con el mismo hospital de otra hoja (mismo nombre y estado).
- La información de BUPA Global, los niveles de Plan Seguro y las descripciones de Allianz vienen de imágenes del Excel y de condiciones generales; están escritas en `scripts/excel_a_json.py` (funciones `bupa`, `plan_seguro` y `allianz`). Si cambian, edítalas ahí.

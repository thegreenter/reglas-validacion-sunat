# Fuentes

- `excel/`: Excel publicados por SUNAT en [cpe.sunat.gob.pe](https://cpe.sunat.gob.pe), sin modificar:
  - `Reglasdevalidacion-DD.MM.AAAA.xlsx`: "Reglas de validación" de los comprobantes de pago
    electrónicos. Su sha256 queda en `datos/manifest.json`.
  - `ValidacionesGREvAAAAMMDD_publicacion_v1.0.xlsx`: "Validaciones GRE" de la guía de remisión
    electrónica (remitente y transportista). Su sha256 queda en `datos/gre/manifest.json`.
- `externos/`: catálogos que los Excel solo nombran por su estándar, tomados del SFS (Facturador SUNAT)
  y usados por los dos conjuntos:

  | Archivo | Catálogo | Estándar |
  |---|---|---|
  | `cat_02.xml` | 02 Monedas | ISO 4217 |
  | `cat_03.xml` | 03 Unidades de medida | UN/ECE Rec 20 |
  | `cat_04.xml` | 04 Países | ISO 3166-1 |
  | `cat_13.xml` | 13 Ubigeo | INEI |
  | `cat_25.xml` | 25 Productos y servicios | UNSPSC |

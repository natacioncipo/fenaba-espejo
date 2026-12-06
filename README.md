# Espejo FENABA

Copia las páginas públicas de resultados en vivo de FENABA (Meet Manager Real Time Results) a una pestaña de
Google Sheets, para que un script de Google Apps Script las procese. Existe porque el certificado SSL del sitio
venció y Apps Script no puede leerlo directamente. Solo lee páginas públicas.

- `espejo.py`: baja `evtindex.htm`, `lastevt.htm` y cada prueba; escribe en la pestaña lo que cambió.
- `.github/workflows/espejo.yml`: horarios del torneo; también se puede correr a mano (Actions → Espejo FENABA →
  Run workflow), con "hasta" = HH:MM para que repita hasta esa hora.
- Secreto necesario: `GOOGLE_SA_JSON` (clave de la cuenta de servicio con acceso a la planilla).

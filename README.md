# Escáner de licitaciones Mercado Público

Corre todos los días en GitHub Actions y deja un Excel con las licitaciones activas de rubros subcontratables, ordenadas por puntaje.

## Configuración (una vez)

1. Pide tu ticket en https://api.mercadopublico.cl (con Clave Única).
2. En este repositorio entra a Settings > Secrets and variables > Actions > New repository secret.
   Nombre: `MP_TICKET`. Valor: tu ticket.
3. Ve a la pestaña Actions, elige "Escaneo diario de licitaciones" y pulsa "Run workflow".
   Para una primera prueba corta, escribe 200 en el campo de máximo de detalles.

## Ver resultados

En Actions abre la última corrida. Abajo, en "Artifacts", descarga `oportunidades-N`: es un zip con el Excel.

## Ajustes

Edita `config.json` directamente en GitHub (regiones, montos, rubros, exclusiones). El cambio aplica desde la siguiente corrida.

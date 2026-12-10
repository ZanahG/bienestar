# bienestar V12 — Performance & Sync

Base: archivos V11 disponibles en la conversación, no el repositorio de producción. Se conservan las hojas, accesos, contraseñas y diseño. No se requiere volver a ejecutar setup.

## Actualización
1. Respaldar la planilla y el código. Probar en una instalación independiente antes de actualizar producción, fuera de una jornada activa.
2. Reemplazar Code.gs e Index.html. Mantener el manifiesto y las propiedades de Apps Script. MODO_PRUEBAS=false por defecto; true solo para pruebas aisladas.
3. Conservar el activador de ofertas V11. Si no fue instalado, ejecutar installOfferTimer una vez desde el editor como propietario.
4. Guardar; Implementar > Administrar implementaciones > editar > Nueva versión > Implementar. Conservar URL /exec.

## Reglas
- Una reserva no puede cederse ni moverse después de comenzar. Los horarios vencidos no se pueden reservar. El administrador confirma asistencia o ausencia.
- La cesión tardía normal registra -1 inmediatamente; la ausencia confirmada registra -2 inmediatamente. Una oferta tardía aceptada mantiene su protección contra penalización por ceder antes del inicio. Los resultados terminales se registran una vez por jornada/usuario; cerrar no vuelve a descontar. Corregir asistencia modifica o retira el resultado y recalcula el saldo. Los ajustes manuales posteriores siguen siendo movimientos relativos y pueden requerir revisión después de una corrección.
- Al consultar una jornada activa, se incorporan resultados terminales de V11 aún no registrados. No se reclasifican cesiones antiguas como ausencias: el administrador debe verificar y corregir los casos anteriores manualmente. El motivo de reconciliación muestra el momento de registro, no la hora histórica real de la acción.
- Las ofertas rechazadas/vencidas y personas sin cupo suman +1 al cierre, como antes. Las ofertas automáticas requieren el activador y no tienen notificación externa.

## Sincronización y rendimiento
- Consultas de revisión aproximadamente cada 12–18 segundos con variación aleatoria; actualización al recuperar foco, si no hay formularios activos. Se omite la descarga si la revisión no cambió; se fuerza una lectura autenticada aproximadamente cada minuto. Se evita pisar formularios abiertos, contraseñas, importación y edición de puntos. Los cambios directos en Sheets pueden tardar hasta el refresco completo (o la expiración de caché).
- Paginación del servidor de 12 registros para las tablas largas, filtros y metadatos de total; agenda completa. Se transmiten nombres mínimos para identificar filas administrativas. El servidor aún lee y filtra hojas completas; no es una base SQL indexada.
- Caché de historial de lectura de 30 segundos para cargas menores a 90 KB, invalidada con escrituras de la aplicación. Autenticación, reservas, mutaciones y disponibilidad final no dependen de esa caché. Los límites de Google y la latencia de red siguen aplicando.
- La sesión persistente sigue condicionada a las políticas del navegador. Se conserva el acceso mediante contraseña personal V11.

## Verificación
Sintaxis JavaScript de ambos archivos comprobada con Node. Prueba local con mocks: resultado sin duplicación, corrección/reversión, límite horario de Chile y paginación de 33 usuarios. No se ha ejecutado en Google Apps Script ni medido rendimiento real. Probar con varias cuentas y navegadores: cesión antes y después del inicio, cierre sin doble descuento, corrección de asistencia, ofertas, filtros, cambios simultáneos y actualización sin F5. Mantener respaldo: Sheets no ofrece transacciones completas entre hojas.

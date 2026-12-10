<?php

declare(strict_types=1);

require_once __DIR__ . '/../vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;

$archivo = __DIR__ . '/../datos/finanzas_2026.xlsx';
$fechaBackup = date('Ymd_His');
$backup = __DIR__ . '/../datos/finanzas_2026_backup_reclasificacion_v2_' . $fechaBackup . '.xlsx';

function respuesta(array $data, int $status = 200): void
{
    http_response_code($status);
    header('Content-Type: application/json; charset=utf-8');
    echo json_encode($data, JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT);
    exit;
}

if (!file_exists($archivo)) {
    respuesta([
        'ok' => false,
        'error' => 'No existe el archivo finanzas_2026.xlsx'
    ], 404);
}

try {

    /*
     * ---------------------------------------------------------
     * 1. CARGAR EXCEL
     * ---------------------------------------------------------
     */

    $spreadsheet = IOFactory::load($archivo);

    $sheet = $spreadsheet->getSheetByName('Movimientos');

    if (!$sheet) {
        respuesta([
            'ok' => false,
            'error' => 'No existe la hoja Movimientos'
        ], 400);
    }

    /*
     * ---------------------------------------------------------
     * 2. BACKUP
     * ---------------------------------------------------------
     */

    if (!copy($archivo, $backup)) {
        respuesta([
            'ok' => false,
            'error' => 'No se pudo crear la copia de seguridad'
        ], 500);
    }

    /*
     * ---------------------------------------------------------
     * 3. COLUMNAS
     * ---------------------------------------------------------
     */

    $highestColumn = $sheet->getHighestColumn();
    $highestRow = $sheet->getHighestRow();

    $numColumnas = Coordinate::columnIndexFromString($highestColumn);

    $headers = [];

    for ($col = 1; $col <= $numColumnas; $col++) {

        $valor = trim(
            (string)$sheet->getCellByColumnAndRow($col, 1)->getValue()
        );

        if ($valor !== '') {
            $headers[$valor] = $col;
        }
    }

    $columnasNecesarias = [
        'Concepto original',
        'Importe',
        'Tipo',
        'Categoría',
        'Subcategoría'
    ];

    foreach ($columnasNecesarias as $columna) {

        if (!isset($headers[$columna])) {

            respuesta([
                'ok' => false,
                'error' => 'Falta la columna: ' . $columna
            ], 400);
        }
    }

    $cConcepto = $headers['Concepto original'];
    $cImporte = $headers['Importe'];
    $cTipo = $headers['Tipo'];
    $cCategoria = $headers['Categoría'];
    $cSubcategoria = $headers['Subcategoría'];

    /*
     * ---------------------------------------------------------
     * 4. CLASIFICADOR
     * ---------------------------------------------------------
     */

    function clasificarMovimiento(string $concepto, float $importe): array
    {
        $texto = strtoupper(trim($concepto));

        /*
         * =====================================================
         * BIZUM
         * =====================================================
         */

        if (
            strpos($texto, 'ENVIO BIZUM') !== false ||
            strpos($texto, 'BIZUM A ') !== false ||
            strpos($texto, 'BIZUM ENVIADO') !== false
        ) {
            return [
                'tipo' => 'Bizum enviado',
                'categoria' => 'Bizum',
                'subcategoria' => 'Enviado'
            ];
        }

        if (
            strpos($texto, 'BIZUM DE ') !== false ||
            strpos($texto, 'BIZUM RECIBIDO') !== false ||
            strpos($texto, 'RECIBO BIZUM') !== false
        ) {
            return [
                'tipo' => 'Bizum recibido',
                'categoria' => 'Bizum',
                'subcategoria' => 'Recibido'
            ];
        }

        /*
         * =====================================================
         * NÓMINA
         * =====================================================
         */

        if (
            strpos($texto, 'NOMINA EMPRESA EJEMPLO') !== false ||
            strpos($texto, 'NÓMINA EMPRESA EJEMPLO') !== false
        ) {
            return [
                'tipo' => 'Ingreso',
                'categoria' => 'Ingresos',
                'subcategoria' => 'Nómina'
            ];
        }

        /*
         * =====================================================
         * INVERSIONES - FONDOS
         * =====================================================
         */

        if (
            strpos($texto, 'AMUNDI S&P 500') !== false ||
            strpos($texto, 'AMUNDI S&P500') !== false ||
            strpos($texto, 'S&P 500 SCREENED') !== false
        ) {
            return [
                'tipo' => 'Inversión',
                'categoria' => 'Fondos',
                'subcategoria' => 'S&P 500'
            ];
        }

        if (
            strpos($texto, 'AMUNDI CORE MSCI EUROPE') !== false ||
            strpos($texto, 'MSCI EUROPE') !== false
        ) {
            return [
                'tipo' => 'Inversión',
                'categoria' => 'Fondos',
                'subcategoria' => 'MSCI Europe'
            ];
        }

        /*
         * =====================================================
         * PLAN DE PENSIONES
         * =====================================================
         */

        if (
            strpos($texto, 'KB RV MIXTO 60 PP') !== false ||
            strpos($texto, 'PLAN DE PENSIONES') !== false
        ) {
            return [
                'tipo' => 'Inversión',
                'categoria' => 'Plan de pensiones',
                'subcategoria' => 'Aportación'
            ];
        }

        /*
         * =====================================================
         * FORMACIÓN
         * =====================================================
         */

        if (
            strpos($texto, 'CURSO MAD') !== false ||
            strpos($texto, 'CONCEPTO CURSO MAD') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Formación',
                'subcategoria' => 'Curso'
            ];
        }

        /*
         * =====================================================
         * SUSCRIPCIONES
         * =====================================================
         */

        if (
            strpos($texto, 'HBOMAX') !== false ||
            strpos($texto, 'HBO MAX') !== false ||
            strpos($texto, 'HELP.HBOMAX.COM') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Suscripciones',
                'subcategoria' => 'HBO Max'
            ];
        }

        if (strpos($texto, 'HOSTINGER') !== false) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Suscripciones',
                'subcategoria' => 'Hostinger'
            ];
        }

        if (strpos($texto, 'AMAZON PRIME') !== false) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Suscripciones',
                'subcategoria' => 'Amazon Prime'
            ];
        }

        if (strpos($texto, 'APPLE.COM/BILL') !== false) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Suscripciones',
                'subcategoria' => 'Apple'
            ];
        }

        if (strpos($texto, 'VIDAPLAYER') !== false) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Suscripciones',
                'subcategoria' => 'Video/Streaming'
            ];
        }

        /*
         * =====================================================
         * CUOTAS
         * =====================================================
         */

        if (
            strpos($texto, 'CUOTA SINDICAL') !== false ||
            strpos($texto, 'CUOTA SINDICAL') !== false ||
            strpos($texto, 'CUOTA SINDICAL') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Cuotas',
                'subcategoria' => 'Cuota sindical'
            ];
        }

        /*
         * =====================================================
         * DONACIONES
         * =====================================================
         */

        if (
            strpos($texto, 'CRUZ ROJA') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Donaciones',
                'subcategoria' => 'Cruz Roja'
            ];
        }

        /*
         * =====================================================
         * ALIMENTACIÓN
         * =====================================================
         */

        if (
            strpos($texto, 'LIDL') !== false ||
            strpos($texto, 'SUPERMERCADO DIA') !== false ||
            strpos($texto, 'COMPRA T.C. DIA') !== false ||
            strpos($texto, 'DIA ') !== false ||
            strpos($texto, 'CARREFOUR') !== false ||
            strpos($texto, 'MERCADONA') !== false ||
            strpos($texto, 'ALDI') !== false ||
            strpos($texto, 'COVIRAN') !== false ||
            strpos($texto, 'SUPERMERCADO EJEMPLO') !== false ||
            strpos($texto, 'INICIATIVA PARA LA PROMOC') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Alimentación',
                'subcategoria' => 'Supermercado'
            ];
        }

        /*
         * =====================================================
         * RESTAURACIÓN
         * =====================================================
         */

        if (
            strpos($texto, 'TORILO PIZZA') !== false ||
            strpos($texto, 'RESTAURANTE EJEMPLO') !== false ||
            strpos($texto, 'LA NUEVA ALGAIDA') !== false ||
            strpos($texto, 'CAFETERIA') !== false ||
            strpos($texto, 'CERVECERIA') !== false ||
            strpos($texto, 'RESTAURANTE') !== false ||
            strpos($texto, 'BAR ') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Restauración',
                'subcategoria' => 'Restaurante'
            ];
        }

        /*
         * =====================================================
         * COCHE / COMBUSTIBLE
         * =====================================================
         */

        if (
            strpos($texto, 'BALLENOIL') !== false ||
            strpos($texto, 'LUKOIL') !== false ||
            strpos($texto, 'REPSOL') !== false ||
            strpos($texto, 'CEPSA') !== false ||
            strpos($texto, 'WAYLET') !== false ||
            strpos($texto, 'GALP') !== false
        ) {

            if (
                strpos($texto, 'DEVOLUCION') !== false ||
                strpos($texto, 'DEVOLUCIÓN') !== false
            ) {
                return [
                    'tipo' => 'Devolución',
                    'categoria' => 'Coche',
                    'subcategoria' => 'Combustible'
                ];
            }

            return [
                'tipo' => 'Gasto',
                'categoria' => 'Coche',
                'subcategoria' => 'Combustible'
            ];
        }

        /*
         * =====================================================
         * COCHE / ITV
         * =====================================================
         */

        if (
            strpos($texto, 'ITV ') !== false ||
            strpos($texto, 'ITV-') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Coche',
                'subcategoria' => 'ITV'
            ];
        }

        /*
         * =====================================================
         * COMPRAS - AMAZON
         * =====================================================
         */

        if (
            strpos($texto, 'AMAZON.ES') !== false ||
            strpos($texto, 'AMAZON*') !== false ||
            strpos($texto, 'AMZN MKTP') !== false ||
            strpos($texto, 'AMZN Mktp') !== false ||
            strpos($texto, 'WWW.AMAZON') !== false ||
            strpos($texto, 'AMAZONCOM') !== false
        ) {

            if ($importe > 0) {
                return [
                    'tipo' => 'Devolución',
                    'categoria' => 'Compras',
                    'subcategoria' => 'Amazon'
                ];
            }

            return [
                'tipo' => 'Gasto',
                'categoria' => 'Compras',
                'subcategoria' => 'Amazon'
            ];
        }

        /*
         * =====================================================
         * COMPRAS - ALIEXPRESS
         * =====================================================
         */

        if (strpos($texto, 'ALIEXPRESS') !== false) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Compras',
                'subcategoria' => 'AliExpress'
            ];
        }

        /*
         * =====================================================
         * COMPRAS - ROPA
         * =====================================================
         */

        if (
            strpos($texto, 'ZARA') !== false ||
            strpos($texto, 'SPRINGFIELD') !== false ||
            strpos($texto, 'ALVARO MORENO') !== false ||
            strpos($texto, 'ÁLVARO MORENO') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Compras',
                'subcategoria' => 'Ropa'
            ];
        }

        /*
         * =====================================================
         * COMPRAS - WALLAPOP
         * =====================================================
         */

        if (strpos($texto, 'WALLAPOP') !== false) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Compras',
                'subcategoria' => 'Segunda mano'
            ];
        }

        /*
         * =====================================================
         * CULTURA
         * =====================================================
         */

        if (
            strpos($texto, '7 EDITORES') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Cultura',
                'subcategoria' => 'Libros'
            ];
        }

        /*
         * =====================================================
         * HOGAR
         * =====================================================
         */

        if (
            strpos($texto, 'DECO FAMILY') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Hogar',
                'subcategoria' => 'Decoración'
            ];
        }

        /*
         * =====================================================
         * OCIO
         * =====================================================
         */

        if (
            strpos($texto, 'PLAYSTATION NETWORK') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Ocio',
                'subcategoria' => 'Videojuegos'
            ];
        }

        if (
            strpos($texto, 'TULOTERO') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Ocio',
                'subcategoria' => 'Lotería'
            ];
        }

        /*
         * =====================================================
         * MUSEOS / ENTRADAS
         * =====================================================
         */

        if (
            strpos($texto, 'MUSEO MUNICIPAL') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Ocio',
                'subcategoria' => 'Museo'
            ];
        }

        /*
         * =====================================================
         * COMUNICACIONES
         * =====================================================
         */

        if (
            strpos($texto, 'WEWI MOBILE') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Comunicaciones',
                'subcategoria' => 'Telefonía'
            ];
        }

        /*
         * =====================================================
         * ESTANCO
         * =====================================================
         */

        if (
            strpos($texto, 'ESTANCO EJEMPLO') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Otros',
                'subcategoria' => 'Estanco'
            ];
        }

        /*
         * =====================================================
         * EFECTIVO
         * =====================================================
         */

        if (
            strpos($texto, 'DISPOSICION EN CAJERO') !== false ||
            strpos($texto, 'DISPOSICIÓN EN CAJERO') !== false
        ) {
            return [
                'tipo' => 'Retirada efectivo',
                'categoria' => 'Efectivo',
                'subcategoria' => 'Cajero'
            ];
        }

        if (
            strpos($texto, 'INGRESO EN EFECTIVO') !== false
        ) {
            return [
                'tipo' => 'Ingreso',
                'categoria' => 'Efectivo',
                'subcategoria' => 'Ingreso en efectivo'
            ];
        }

        /*
         * =====================================================
         * TRANSFERENCIAS INTERNAS CONOCIDAS
         * =====================================================
         */

        if (
            strpos($texto, 'TRANSFERENCIA DE CUENTA PROPIA') !== false ||
            strpos($texto, 'TRANSFERENCIA ENTRE CUENTAS') !== false ||
            strpos($texto, 'TRANSFERENCIA INMEDIATA ENTRE CUENTAS') !== false ||
            strpos($texto, 'OP.NET OPENBANK') !== false ||
            strpos($texto, 'TRASPASO ENTRE CUENTAS') !== false
        ) {
            return [
                'tipo' => 'Transferencia',
                'categoria' => 'Transferencias',
                'subcategoria' => 'Entre cuentas'
            ];
        }

        /*
         * =====================================================
         * TRANSFERENCIA DE EJEMPLO
         *
         * No sabemos qué es, así que no se fuerza.
         * =====================================================
         */

        if (
            strpos($texto, 'TRANSFERENCIA DE EJEMPLO') !== false
        ) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Otros',
                'subcategoria' => 'Otros'
            ];
        }

        /*
         * =====================================================
         * DEVOLUCIONES GENERALES
         * =====================================================
         */

        if (
            strpos($texto, 'DEVOLUCION') !== false ||
            strpos($texto, 'DEVOLUCIÓN') !== false
        ) {
            return [
                'tipo' => 'Devolución',
                'categoria' => 'Devoluciones',
                'subcategoria' => 'Otros'
            ];
        }

        /*
         * =====================================================
         * REGLA GENERAL
         * =====================================================
         */

        if ($importe < 0) {
            return [
                'tipo' => 'Gasto',
                'categoria' => 'Otros',
                'subcategoria' => 'Otros'
            ];
        }

        return [
            'tipo' => 'Ingreso',
            'categoria' => 'Ingresos',
            'subcategoria' => 'Otros'
        ];
    }

    /*
     * ---------------------------------------------------------
     * 5. PROCESAR MOVIMIENTOS
     * ---------------------------------------------------------
     */

    $procesados = 0;
    $cambios = 0;

    $resumen = [];

    for ($fila = 2; $fila <= $highestRow; $fila++) {

        $concepto = trim(
            (string)$sheet->getCellByColumnAndRow($cConcepto, $fila)->getValue()
        );

        $importeRaw = $sheet->getCellByColumnAndRow(
            $cImporte,
            $fila
        )->getValue();

        if (
            $concepto === '' &&
            ($importeRaw === null || $importeRaw === '')
        ) {
            continue;
        }

        $importe = (float)$importeRaw;

        $clasificacion = clasificarMovimiento(
            $concepto,
            $importe
        );

        $tipoActual = trim(
            (string)$sheet->getCellByColumnAndRow(
                $cTipo,
                $fila
            )->getValue()
        );

        $categoriaActual = trim(
            (string)$sheet->getCellByColumnAndRow(
                $cCategoria,
                $fila
            )->getValue()
        );

        $subcategoriaActual = trim(
            (string)$sheet->getCellByColumnAndRow(
                $cSubcategoria,
                $fila
            )->getValue()
        );

        if (
            $tipoActual !== $clasificacion['tipo'] ||
            $categoriaActual !== $clasificacion['categoria'] ||
            $subcategoriaActual !== $clasificacion['subcategoria']
        ) {

            $cambios++;

            $sheet->setCellValueByColumnAndRow(
                $cTipo,
                $fila,
                $clasificacion['tipo']
            );

            $sheet->setCellValueByColumnAndRow(
                $cCategoria,
                $fila,
                $clasificacion['categoria']
            );

            $sheet->setCellValueByColumnAndRow(
                $cSubcategoria,
                $fila,
                $clasificacion['subcategoria']
            );

            $clave =
                $clasificacion['tipo'] . ' | ' .
                $clasificacion['categoria'] . ' | ' .
                $clasificacion['subcategoria'];

            if (!isset($resumen[$clave])) {
                $resumen[$clave] = 0;
            }

            $resumen[$clave]++;
        }

        $procesados++;
    }

    /*
     * ---------------------------------------------------------
     * 6. GUARDAR
     * ---------------------------------------------------------
     */

    $archivoTemporal = $archivo . '.tmp';

    $writer = IOFactory::createWriter(
        $spreadsheet,
        'Xlsx'
    );

    $writer->save($archivoTemporal);

    if (!file_exists($archivoTemporal)) {

        respuesta([
            'ok' => false,
            'error' => 'No se pudo crear el archivo temporal'
        ], 500);
    }

    if (!rename($archivoTemporal, $archivo)) {

        @unlink($archivoTemporal);

        respuesta([
            'ok' => false,
            'error' => 'No se pudo reemplazar el Excel original'
        ], 500);
    }

    /*
     * ---------------------------------------------------------
     * 7. RESPUESTA
     * ---------------------------------------------------------
     */

    arsort($resumen);

    respuesta([
        'ok' => true,
        'mensaje' => 'Reclasificación V2 completada correctamente.',
        'movimientos_procesados' => $procesados,
        'movimientos_modificados' => $cambios,
        'backup' => basename($backup),
        'resumen_cambios' => $resumen
    ]);

} catch (Throwable $e) {

    respuesta([
        'ok' => false,
        'error' => $e->getMessage()
    ], 500);
}

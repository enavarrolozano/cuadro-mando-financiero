<?php

declare(strict_types=1);

require_once __DIR__ . '/../vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Border;

$archivo = __DIR__ . '/../datos/finanzas_2026.xlsx';

function respuesta(array $data, int $status = 200): void
{
    http_response_code($status);
    header('Content-Type: application/json; charset=utf-8');

    echo json_encode(
        $data,
        JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT
    );

    exit;
}

/*
 * ============================================================
 * 1. COMPROBAR ARCHIVO
 * ============================================================
 */

if (!file_exists($archivo)) {
    respuesta([
        'ok' => false,
        'error' => 'No existe el archivo finanzas_2026.xlsx'
    ], 404);
}

/*
 * ============================================================
 * 2. CARGAR EXCEL
 * ============================================================
 */

try {

    $spreadsheet = IOFactory::load($archivo);

} catch (Throwable $e) {

    respuesta([
        'ok' => false,
        'error' => 'No se pudo abrir el Excel: ' . $e->getMessage()
    ], 500);
}

/*
 * ============================================================
 * 3. COMPROBAR SI YA EXISTE REGLAS
 * ============================================================
 *
 * Si existe, NO la sobrescribimos.
 * Esto evita perder reglas que podamos haber añadido
 * posteriormente desde la aplicación.
 */

if ($spreadsheet->sheetNameExists('Reglas')) {

    respuesta([
        'ok' => false,
        'error' => 'La hoja Reglas ya existe. No se ha modificado nada.'
    ], 409);
}

/*
 * ============================================================
 * 4. CREAR BACKUP
 * ============================================================
 */

$fechaBackup = date('Ymd_His');

$backup = __DIR__ .
    '/../datos/finanzas_2026_backup_antes_reglas_' .
    $fechaBackup .
    '.xlsx';

if (!copy($archivo, $backup)) {

    respuesta([
        'ok' => false,
        'error' => 'No se pudo crear la copia de seguridad.'
    ], 500);
}

/*
 * ============================================================
 * 5. CREAR HOJA REGLAS
 * ============================================================
 */

$reglas = $spreadsheet->createSheet();

$reglas->setTitle('Reglas');

/*
 * ============================================================
 * 6. CABECERAS
 * ============================================================
 */

$headers = [
    'ID',
    'Prioridad',
    'Campo',
    'Patrón',
    'Tipo',
    'Categoría',
    'Subcategoría',
    'Activa'
];

foreach ($headers as $indice => $header) {

    $columna = $indice + 1;

    $reglas->setCellValueByColumnAndRow(
        $columna,
        1,
        $header
    );
}

/*
 * ============================================================
 * 7. REGLAS
 * ============================================================
 *
 * Cuanto mayor sea la prioridad, antes se aplica.
 *
 * Las reglas más específicas tienen prioridad mayor.
 */

$reglasDatos = [

    /*
     * BIZUM
     */

    [100, 'Concepto', 'ENVIO BIZUM', 'Bizum enviado', 'Bizum', 'Enviado'],
    [100, 'Concepto', 'BIZUM ENVIADO', 'Bizum enviado', 'Bizum', 'Enviado'],
    [100, 'Concepto', 'BIZUM A ', 'Bizum enviado', 'Bizum', 'Enviado'],

    [100, 'Concepto', 'BIZUM DE ', 'Bizum recibido', 'Bizum', 'Recibido'],
    [100, 'Concepto', 'BIZUM RECIBIDO', 'Bizum recibido', 'Bizum', 'Recibido'],
    [100, 'Concepto', 'RECIBO BIZUM', 'Bizum recibido', 'Bizum', 'Recibido'],

    /*
     * NÓMINA
     */

    [100, 'Concepto', 'NOMINA EMPRESA EJEMPLO', 'Ingreso', 'Ingresos', 'Nómina'],

    /*
     * INVERSIONES
     */

    [100, 'Concepto', 'AMUNDI S&P 500', 'Inversión', 'Fondos', 'S&P 500'],
    [100, 'Concepto', 'AMUNDI S&P500', 'Inversión', 'Fondos', 'S&P 500'],
    [100, 'Concepto', 'S&P 500 SCREENED', 'Inversión', 'Fondos', 'S&P 500'],

    [100, 'Concepto', 'AMUNDI CORE MSCI EUROPE', 'Inversión', 'Fondos', 'MSCI Europe'],
    [100, 'Concepto', 'MSCI EUROPE', 'Inversión', 'Fondos', 'MSCI Europe'],

    /*
     * PLAN DE PENSIONES
     */

    [100, 'Concepto', 'KB RV MIXTO 60 PP', 'Inversión', 'Plan de pensiones', 'Aportación'],
    [100, 'Concepto', 'PLAN DE PENSIONES', 'Inversión', 'Plan de pensiones', 'Aportación'],

    /*
     * FORMACIÓN
     */

    [100, 'Concepto', 'CURSO MAD', 'Gasto', 'Formación', 'Curso'],

    /*
     * SUSCRIPCIONES
     */

    [100, 'Concepto', 'HBOMAX', 'Gasto', 'Suscripciones', 'HBO Max'],
    [100, 'Concepto', 'HBO MAX', 'Gasto', 'Suscripciones', 'HBO Max'],
    [100, 'Concepto', 'HELP.HBOMAX.COM', 'Gasto', 'Suscripciones', 'HBO Max'],

    [100, 'Concepto', 'HOSTINGER', 'Gasto', 'Suscripciones', 'Hostinger'],

    [110, 'Concepto', 'AMAZON PRIME', 'Gasto', 'Suscripciones', 'Amazon Prime'],

    [100, 'Concepto', 'APPLE.COM/BILL', 'Gasto', 'Suscripciones', 'Apple'],

    [100, 'Concepto', 'VIDAPLAYER', 'Gasto', 'Suscripciones', 'Video/Streaming'],

    /*
     * CUOTAS
     */

    [100, 'Concepto', 'CUOTA SINDICAL', 'Gasto', 'Cuotas', 'Cuota sindical'],
    [100, 'Concepto', 'CUOTA DE AFILIACION', 'Gasto', 'Cuotas', 'Cuota sindical'],

    /*
     * DONACIONES
     */

    [100, 'Concepto', 'CRUZ ROJA', 'Gasto', 'Donaciones', 'Cruz Roja'],

    /*
     * ALIMENTACIÓN
     */

    [90, 'Concepto', 'LIDL', 'Gasto', 'Alimentación', 'Supermercado'],
    [90, 'Concepto', 'SUPERMERCADO DIA', 'Gasto', 'Alimentación', 'Supermercado'],
    [90, 'Concepto', 'COMPRA T.C. DIA', 'Gasto', 'Alimentación', 'Supermercado'],
    [90, 'Concepto', 'CARREFOUR', 'Gasto', 'Alimentación', 'Supermercado'],
    [90, 'Concepto', 'MERCADONA', 'Gasto', 'Alimentación', 'Supermercado'],
    [90, 'Concepto', 'ALDI', 'Gasto', 'Alimentación', 'Supermercado'],
    [90, 'Concepto', 'COVIRAN', 'Gasto', 'Alimentación', 'Supermercado'],

    /*
     * SUPERMERCADO EJEMPLO
     *
     * En este caso tenemos dudas sobre el establecimiento.
     * Lo dejamos como alimentación porque en los movimientos
     * analizados encaja con este patrón.
     */

    [70, 'Concepto', 'SUPERMERCADO EJEMPLO', 'Gasto', 'Alimentación', 'Supermercado'],

    /*
     * INICIATIVA PARA LA PROMOC
     */

    [90, 'Concepto', 'INICIATIVA PARA LA PROMOC', 'Gasto', 'Alimentación', 'Supermercado'],

    /*
     * RESTAURACIÓN
     */

    [90, 'Concepto', 'TORILO PIZZA', 'Gasto', 'Restauración', 'Restaurante'],
    [90, 'Concepto', 'RESTAURANTE EJEMPLO', 'Gasto', 'Restauración', 'Restaurante'],
    [90, 'Concepto', 'LA NUEVA ALGAIDA', 'Gasto', 'Restauración', 'Restaurante'],
    [80, 'Concepto', 'CAFETERIA', 'Gasto', 'Restauración', 'Cafetería'],
    [80, 'Concepto', 'CERVECERIA', 'Gasto', 'Restauración', 'Bar'],
    [80, 'Concepto', 'RESTAURANTE', 'Gasto', 'Restauración', 'Restaurante'],

    /*
     * COCHE
     */

    [90, 'Concepto', 'BALLENOIL', 'Gasto', 'Coche', 'Combustible'],
    [90, 'Concepto', 'LUKOIL', 'Gasto', 'Coche', 'Combustible'],
    [90, 'Concepto', 'REPSOL', 'Gasto', 'Coche', 'Combustible'],
    [90, 'Concepto', 'CEPSA', 'Gasto', 'Coche', 'Combustible'],
    [90, 'Concepto', 'WAYLET', 'Gasto', 'Coche', 'Combustible'],
    [90, 'Concepto', 'GALP', 'Gasto', 'Coche', 'Combustible'],

    [100, 'Concepto', 'ITV', 'Gasto', 'Coche', 'ITV'],

    /*
     * AMAZON
     *
     * Amazon Prime tiene prioridad 110 y por tanto
     * se procesa antes que estas reglas.
     */

    [80, 'Concepto', 'AMAZON.ES', 'Gasto', 'Compras', 'Amazon'],
    [80, 'Concepto', 'AMAZON*', 'Gasto', 'Compras', 'Amazon'],
    [80, 'Concepto', 'AMZN MKTP', 'Gasto', 'Compras', 'Amazon'],
    [80, 'Concepto', 'WWW.AMAZON', 'Gasto', 'Compras', 'Amazon'],
    [80, 'Concepto', 'AMAZONCOM', 'Gasto', 'Compras', 'Amazon'],

    /*
     * ALIEXPRESS
     */

    [90, 'Concepto', 'ALIEXPRESS', 'Gasto', 'Compras', 'AliExpress'],

    /*
     * ROPA
     */

    [90, 'Concepto', 'ZARA', 'Gasto', 'Compras', 'Ropa'],
    [90, 'Concepto', 'SPRINGFIELD', 'Gasto', 'Compras', 'Ropa'],
    [90, 'Concepto', 'ALVARO MORENO', 'Gasto', 'Compras', 'Ropa'],

    /*
     * WALLAPOP
     */

    [90, 'Concepto', 'WALLAPOP', 'Gasto', 'Compras', 'Segunda mano'],

    /*
     * CULTURA
     */

    [90, 'Concepto', '7 EDITORES', 'Gasto', 'Cultura', 'Libros'],

    /*
     * HOGAR
     */

    [90, 'Concepto', 'DECO FAMILY', 'Gasto', 'Hogar', 'Decoración'],

    /*
     * OCIO
     */

    [90, 'Concepto', 'PLAYSTATION NETWORK', 'Gasto', 'Ocio', 'Videojuegos'],
    [90, 'Concepto', 'TULOTERO', 'Gasto', 'Ocio', 'Lotería'],

    /*
     * MUSEOS
     */

    [90, 'Concepto', 'MUSEO MUNICIPAL', 'Gasto', 'Ocio', 'Museo'],

    /*
     * COMUNICACIONES
     */

    [90, 'Concepto', 'WEWI MOBILE', 'Gasto', 'Comunicaciones', 'Telefonía'],

    /*
     * ESTANCO
     */

    [90, 'Concepto', 'ESTANCO EJEMPLO', 'Gasto', 'Otros', 'Estanco'],

    /*
     * EFECTIVO
     */

    [100, 'Concepto', 'DISPOSICION EN CAJERO', 'Retirada efectivo', 'Efectivo', 'Cajero'],
    [100, 'Concepto', 'DISPOSICIÓN EN CAJERO', 'Retirada efectivo', 'Efectivo', 'Cajero'],

    [100, 'Concepto', 'INGRESO EN EFECTIVO', 'Ingreso', 'Efectivo', 'Ingreso en efectivo'],

    /*
     * TRANSFERENCIAS INTERNAS
     */

    [100, 'Concepto', 'TRANSFERENCIA DE CUENTA PROPIA', 'Transferencia', 'Transferencias', 'Entre cuentas'],

    [100, 'Concepto', 'TRANSFERENCIA ENTRE CUENTAS', 'Transferencia', 'Transferencias', 'Entre cuentas'],

    [100, 'Concepto', 'TRANSFERENCIA INMEDIATA ENTRE CUENTAS', 'Transferencia', 'Transferencias', 'Entre cuentas'],

    [100, 'Concepto', 'OP.NET OPENBANK', 'Transferencia', 'Transferencias', 'Entre cuentas'],

    [100, 'Concepto', 'TRASPASO ENTRE CUENTAS', 'Transferencia', 'Transferencias', 'Entre cuentas'],

];

/*
 * ============================================================
 * 8. INSERTAR REGLAS
 * ============================================================
 */

$fila = 2;

foreach ($reglasDatos as $indice => $regla) {

    $id = 'REG-' . str_pad(
        (string)($indice + 1),
        3,
        '0',
        STR_PAD_LEFT
    );

    $prioridad = $regla[0];
    $campo = $regla[1];
    $contiene = $regla[2];
    $tipo = $regla[3];
    $categoria = $regla[4];
    $subcategoria = $regla[5];

    $valores = [
        $id,
        $prioridad,
        $campo,
        $contiene,
        $tipo,
        $categoria,
        $subcategoria,
        'sí'
    ];

    foreach ($valores as $indiceColumna => $valor) {

        $reglas->setCellValueByColumnAndRow(
            $indiceColumna + 1,
            $fila,
            $valor
        );
    }

    $fila++;
}

/*
 * ============================================================
 * 9. FORMATO DE LA HOJA
 * ============================================================
 */

$ultimaFila = $fila - 1;

$reglas->freezePane('A2');

$reglas->getAutoFilter()->setRange(
    'A1:H' . $ultimaFila
);

/*
 * Cabecera
 */

$reglas->getStyle('A1:H1')->applyFromArray([
    'font' => [
        'bold' => true
    ],
    'fill' => [
        'fillType' => Fill::FILL_SOLID,
        'startColor' => [
            'rgb' => 'D9EAF7'
        ]
    ],
    'alignment' => [
        'horizontal' => Alignment::HORIZONTAL_CENTER,
        'vertical' => Alignment::VERTICAL_CENTER
    ],
    'borders' => [
        'bottom' => [
            'borderStyle' => Border::BORDER_THIN
        ]
    ]
]);

/*
 * Bordes
 */

$reglas->getStyle(
    'A1:H' . $ultimaFila
)->getBorders()->getAllBorders()->setBorderStyle(
    Border::BORDER_THIN
);

/*
 * Anchos
 */

$reglas->getColumnDimension('A')->setWidth(12);
$reglas->getColumnDimension('B')->setWidth(12);
$reglas->getColumnDimension('C')->setWidth(14);
$reglas->getColumnDimension('D')->setWidth(38);
$reglas->getColumnDimension('E')->setWidth(22);
$reglas->getColumnDimension('F')->setWidth(22);
$reglas->getColumnDimension('G')->setWidth(25);
$reglas->getColumnDimension('H')->setWidth(10);

/*
 * Alineación
 */

$reglas->getStyle(
    'A2:H' . $ultimaFila
)->getAlignment()->setVertical(
    Alignment::VERTICAL_CENTER
);

/*
 * ============================================================
 * 10. ACTIVAR LA HOJA MOVIMIENTOS COMO PRINCIPAL
 * ============================================================
 */

$indiceMovimientos = $spreadsheet->getIndex(
    $spreadsheet->getSheetByName('Movimientos')
);

$spreadsheet->setActiveSheetIndex(
    $indiceMovimientos
);

/*
 * ============================================================
 * 11. GUARDAR
 * ============================================================
 */

$temporal = $archivo . '.tmp';

try {

    $writer = IOFactory::createWriter(
        $spreadsheet,
        'Xlsx'
    );

    $writer->save($temporal);

} catch (Throwable $e) {

    @unlink($temporal);

    respuesta([
        'ok' => false,
        'error' => 'No se pudo guardar el Excel: ' . $e->getMessage()
    ], 500);
}

if (!file_exists($temporal)) {

    respuesta([
        'ok' => false,
        'error' => 'No se creó el archivo temporal.'
    ], 500);
}

/*
 * ============================================================
 * 12. REEMPLAZAR ORIGINAL
 * ============================================================
 */

if (!rename($temporal, $archivo)) {

    @unlink($temporal);

    respuesta([
        'ok' => false,
        'error' => 'No se pudo reemplazar el archivo original.'
    ], 500);
}

/*
 * ============================================================
 * 13. RESPUESTA
 * ============================================================
 */

respuesta([
    'ok' => true,
    'mensaje' => 'Hoja Reglas creada correctamente.',
    'reglas_creadas' => count($reglasDatos),
    'filas' => $ultimaFila,
    'backup' => basename($backup),
    'hoja' => 'Reglas'
]);

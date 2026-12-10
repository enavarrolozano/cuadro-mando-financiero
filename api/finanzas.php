<?php
/**
 * Finanzas SIC - API para Synology / PHP 7.4+
 *
 * Lee y guarda:
 *   - Saldos
 *   - Gastos
 *   - AportacionesExtra
 *   - Movimientos
 *   - Reglas
 *   - Laboral
 *   - LaboralConceptos
 *   - LaboralCotizaciones
 *
 * Importante: al guardar, solo se reconstruyen las hojas que corresponden
 * a los datos recibidos. Las hojas Movimientos y Reglas se conservan intactas
 * cuando el frontend no las envía.
 */
declare(strict_types=1);

header('Content-Type: application/json; charset=utf-8');
header('Cache-Control: no-store, no-cache, must-revalidate, max-age=0');

$baseDir = dirname(__DIR__);
$dataDir = $baseDir . DIRECTORY_SEPARATOR . 'datos';
$excelFile = $dataDir . DIRECTORY_SEPARATOR . 'finanzas_2026.xlsx';
$configFile = $dataDir . DIRECTORY_SEPARATOR . 'finanzas_config.json';
$lockFile = $dataDir . DIRECTORY_SEPARATOR . 'finanzas.lock';

function respond(array $data, int $status = 200) {
    http_response_code($status);
    echo json_encode($data, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES);
    exit;
}

function fail(string $message, int $status = 500) {
    respond(array('ok' => false, 'error' => $message), $status);
}

function xmlEscape($value): string {
    return htmlspecialchars((string)$value, ENT_XML1 | ENT_QUOTES, 'UTF-8');
}

function colName(int $n): string {
    $s = '';
    while ($n > 0) {
        $n--;
        $s = chr(65 + ($n % 26)) . $s;
        $n = intdiv($n, 26);
    }
    return $s;
}

function colNumber(string $letters): int {
    $n = 0;
    $letters = strtoupper($letters);
    for ($i = 0; $i < strlen($letters); $i++) {
        $n = ($n * 26) + (ord($letters[$i]) - 64);
    }
    return $n;
}

function cellString(string $ref, $value): string {
    return '<c r="' . $ref . '" t="str"><v>' . xmlEscape($value) . '</v></c>';
}

function cellNumber(string $ref, $value): string {
    if ($value === '' || $value === null || !is_numeric($value)) {
        $value = 0;
    }
    $number = rtrim(rtrim(number_format((float)$value, 10, '.', ''), '0'), '.');
    if ($number === '' || $number === '-0') {
        $number = '0';
    }
    return '<c r="' . $ref . '"><v>' . $number . '</v></c>';
}

function makeSheetXml(array $headers, array $rows): string {
    $rowXml = array();
    $rowNo = 1;

    $headerCells = '';
    foreach ($headers as $i => $header) {
        $headerCells .= cellString(colName($i + 1) . '1', $header);
    }
    $rowXml[] = '<row r="1">' . $headerCells . '</row>';

    foreach ($rows as $row) {
        $rowNo++;
        $cells = '';
        foreach ($headers as $i => $header) {
            $value = isset($row[$i]) ? $row[$i] : '';
            $ref = colName($i + 1) . $rowNo;

            // Las columnas que conocemos como numéricas se escriben como número.
            if (is_int($value) || is_float($value)) {
                $cells .= cellNumber($ref, $value);
            } else {
                $cells .= cellString($ref, $value);
            }
        }
        $rowXml[] = '<row r="' . $rowNo . '">' . $cells . '</row>';
    }

    $lastCol = colName(max(1, count($headers)));
    $lastRow = max(1, $rowNo);

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        . '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        . '<dimension ref="A1:' . $lastCol . $lastRow . '"/>'
        . '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
        . '<sheetData>' . implode('', $rowXml) . '</sheetData>'
        . '</worksheet>';
}

function openWorkbook(string $excelFile): ZipArchive {
    if (!class_exists('ZipArchive')) {
        fail('La extensión ZIP de PHP no está disponible en Web Station. Activa ZipArchive.', 500);
    }
    if (!is_file($excelFile)) {
        fail('No se encuentra el archivo Excel: ' . basename($excelFile), 404);
    }

    $zip = new ZipArchive();
    if ($zip->open($excelFile) !== true) {
        fail('No se puede abrir el libro Excel.', 500);
    }
    return $zip;
}

/**
 * Devuelve:
 * [
 *   'Saldos' => 'xl/worksheets/sheet1.xml',
 *   'Movimientos' => 'xl/worksheets/sheet4.xml',
 *   ...
 * ]
 */
function getSheetMap(ZipArchive $zip): array {
    $workbookXml = $zip->getFromName('xl/workbook.xml');
    $relsXml = $zip->getFromName('xl/_rels/workbook.xml.rels');

    if ($workbookXml === false || $relsXml === false) {
        fail('El Excel no contiene la estructura de libro esperada.', 500);
    }

    $dom = new DOMDocument();
    $dom->preserveWhiteSpace = false;

    if (!@$dom->loadXML($workbookXml)) {
        fail('No se puede leer xl/workbook.xml.', 500);
    }

    $xpath = new DOMXPath($dom);
    $xpath->registerNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main');
    $xpath->registerNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships');

    $relDom = new DOMDocument();
    $relDom->preserveWhiteSpace = false;
    if (!@$relDom->loadXML($relsXml)) {
        fail('No se puede leer xl/_rels/workbook.xml.rels.', 500);
    }

    $relXpath = new DOMXPath($relDom);
    $relXpath->registerNamespace('p', 'http://schemas.openxmlformats.org/package/2006/relationships');

    $relations = array();
    foreach ($relXpath->query('//p:Relationship') as $rel) {
        $relations[$rel->getAttribute('Id')] = $rel->getAttribute('Target');
    }

    $map = array();
    foreach ($xpath->query('//m:sheets/m:sheet') as $sheet) {
        $name = $sheet->getAttribute('name');
        $rid = $sheet->getAttribute('r:id');
        if (!$name || !$rid || !isset($relations[$rid])) {
            continue;
        }

        $target = $relations[$rid];
        if (strpos($target, '/') === 0) {
            $path = ltrim($target, '/');
        } else {
            $path = 'xl/' . ltrim($target, '/');
        }

        $map[$name] = $path;
    }

    return $map;
}

function getSharedStrings(ZipArchive $zip): array {
    $xml = $zip->getFromName('xl/sharedStrings.xml');
    if ($xml === false) {
        return array();
    }

    $dom = new DOMDocument();
    $dom->preserveWhiteSpace = false;
    if (!@$dom->loadXML($xml)) {
        return array();
    }

    $xpath = new DOMXPath($dom);
    $xpath->registerNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main');

    $strings = array();
    foreach ($xpath->query('//m:si') as $si) {
        $parts = array();
        foreach ($xpath->query('.//m:t', $si) as $t) {
            $parts[] = $t->textContent;
        }
        $strings[] = implode('', $parts);
    }

    return $strings;
}

function getSheetData(string $xml, array $sharedStrings = array()): array {
    $dom = new DOMDocument();
    $dom->preserveWhiteSpace = false;

    if (!@$dom->loadXML($xml)) {
        return array();
    }

    $xpath = new DOMXPath($dom);
    $xpath->registerNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main');

    $result = array();

    foreach ($xpath->query('//m:sheetData/m:row') as $row) {
        $values = array();

        foreach ($xpath->query('./m:c', $row) as $cell) {
            $ref = $cell->getAttribute('r');
            preg_match('/^([A-Z]+)/', $ref, $m);
            $col = $m[1] ?? 'A';

            $value = '';
            $v = $xpath->query('./m:v', $cell)->item(0);

            if ($v) {
                $value = $v->textContent;
            }

            $type = $cell->getAttribute('t');

            if ($type === 's' && $v) {
                $idx = (int)$v->textContent;
                $value = isset($sharedStrings[$idx]) ? $sharedStrings[$idx] : '';
            } elseif ($type === 'inlineStr') {
                $texts = array();
                foreach ($xpath->query('./m:is//m:t', $cell) as $t) {
                    $texts[] = $t->textContent;
                }
                $value = implode('', $texts);
            }

            $values[$col] = $value;
        }

        $result[] = $values;
    }

    return $result;
}

function readSheet(string $xml, array $sharedStrings = array()): array {
    $rows = getSheetData($xml, $sharedStrings);
    if (!$rows) {
        return array();
    }

    $headers = array();
    foreach ($rows[0] as $col => $value) {
        $headers[$col] = trim((string)$value);
    }
    ksort($headers);

    $out = array();

    foreach (array_slice($rows, 1) as $row) {
        $item = array();

        foreach ($headers as $col => $header) {
            if ($header === '') {
                continue;
            }
            $item[$header] = isset($row[$col]) ? $row[$col] : '';
        }

        // No devolvemos filas completamente vacías.
        $hasData = false;
        foreach ($item as $value) {
            if ((string)$value !== '') {
                $hasData = true;
                break;
            }
        }
        if ($hasData) {
            $out[] = $item;
        }
    }

    return $out;
}

function readNamedSheet(ZipArchive $zip, array $sheetMap, string $sheetName, array $sharedStrings): array {
    if (!isset($sheetMap[$sheetName])) {
        return array();
    }

    $xml = $zip->getFromName($sheetMap[$sheetName]);
    if ($xml === false) {
        fail('No se puede leer la hoja ' . $sheetName . '.', 500);
    }

    return readSheet($xml, $sharedStrings);
}



function backupWorkbook(string $excelFile): void {
    if (!is_file($excelFile)) {
        fail('No se puede crear la copia de seguridad: no existe el Excel.', 404);
    }

    $dir = dirname($excelFile) . DIRECTORY_SEPARATOR . 'backups';
    if (!is_dir($dir) && !mkdir($dir, 0775, true) && !is_dir($dir)) {
        fail('No se puede crear la carpeta de copias de seguridad.', 500);
    }

    $backup = $dir . DIRECTORY_SEPARATOR
        . pathinfo($excelFile, PATHINFO_FILENAME)
        . '_before_laboral_' . date('Ymd_His') . '.xlsx';

    if (!copy($excelFile, $backup)) {
        fail('No se pudo crear la copia de seguridad del Excel.', 500);
    }
}

function ensureLaboralSheets(string $excelFile): bool {
    if (!is_file($excelFile)) {
        fail('No se encuentra el archivo Excel: ' . basename($excelFile), 404);
    }

    $required = array(
        'Laboral' => array(
            'ID','Periodo','Fecha emisión','Centro','Tipo','Días','Devengos','Descuentos',
            'Neto','IRPF','IRPF %','Base cotización','SS trabajador','Aportación empresa',
            'Coste laboral','ID movimiento','Documento','Observaciones'
        ),
        'LaboralConceptos' => array('ID nómina','Clave','Concepto','Importe'),
        'LaboralCotizaciones' => array('ID nómina','Clave','Concepto','Base','Tipo','Cuota'),
        'VehiculoGastos' => array('ID','Fecha','Tipo','Importe','Observaciones','ID movimiento'),
        'VehiculoCarburante' => array('ID','Fecha','Importe','Observaciones','ID movimiento')
    );

    $tmp = $excelFile . '.laboral-' . bin2hex(random_bytes(5));
    if (!copy($excelFile, $tmp)) {
        fail('No se pudo crear una copia temporal del Excel para preparar Laboral.', 500);
    }

    $zip = new ZipArchive();
    if ($zip->open($tmp) !== true) {
        @unlink($tmp);
        fail('No se puede abrir la copia temporal del Excel para preparar Laboral.', 500);
    }

    $changed = false;

    try {
        $sheetMap = getSheetMap($zip);
        $missing = array_diff(array_keys($required), array_keys($sheetMap));

        if (!$missing) {
            // No hay hojas que crear. La copia temporal solo se usa para
            // modificaciones estructurales, así que se elimina siempre.
            $zip->close();
            @unlink($tmp);
            return false;
        }

        // La primera vez que modificamos estructuralmente el libro hacemos una copia.
        backupWorkbook($excelFile);

        $workbookXml = $zip->getFromName('xl/workbook.xml');
        $relsXml = $zip->getFromName('xl/_rels/workbook.xml.rels');
        $contentTypesXml = $zip->getFromName('[Content_Types].xml');

        if ($workbookXml === false || $relsXml === false || $contentTypesXml === false) {
            fail('El Excel no contiene los archivos XML necesarios para crear las hojas Laboral.', 500);
        }

        $dom = new DOMDocument();
        $dom->preserveWhiteSpace = false;
        if (!@$dom->loadXML($workbookXml)) {
            fail('No se puede modificar xl/workbook.xml.', 500);
        }
        $xpath = new DOMXPath($dom);
        $xpath->registerNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main');
        $xpath->registerNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships');
        $sheetsNode = $xpath->query('//m:sheets')->item(0);
        if (!$sheetsNode) {
            fail('No se encuentra el nodo de hojas del libro Excel.', 500);
        }

        $relDom = new DOMDocument();
        $relDom->preserveWhiteSpace = false;
        if (!@$relDom->loadXML($relsXml)) {
            fail('No se puede modificar xl/_rels/workbook.xml.rels.', 500);
        }
        $relXpath = new DOMXPath($relDom);
        $relXpath->registerNamespace('p', 'http://schemas.openxmlformats.org/package/2006/relationships');
        $relsRoot = $relDom->documentElement;

        $ctDom = new DOMDocument();
        $ctDom->preserveWhiteSpace = false;
        if (!@$ctDom->loadXML($contentTypesXml)) {
            fail('No se puede modificar [Content_Types].xml.', 500);
        }
        $ctXpath = new DOMXPath($ctDom);
        $ctXpath->registerNamespace('ct', 'http://schemas.openxmlformats.org/package/2006/content-types');
        $ctRoot = $ctDom->documentElement;

        $maxSheetNo = 0;
        foreach ($zip->numFiles ? range(0, $zip->numFiles - 1) : array() as $i) {
            $name = $zip->getNameIndex($i);
            if (preg_match('#^xl/worksheets/sheet(\d+)\.xml$#', $name, $m)) {
                $maxSheetNo = max($maxSheetNo, (int)$m[1]);
            }
        }

        $maxRid = 0;
        foreach ($relXpath->query('//p:Relationship') as $rel) {
            $id = $rel->getAttribute('Id');
            if (preg_match('/rId(\d+)/', $id, $m)) {
                $maxRid = max($maxRid, (int)$m[1]);
            }
        }

        $maxSheetId = 0;
        foreach ($xpath->query('//m:sheet') as $sheet) {
            $maxSheetId = max($maxSheetId, (int)$sheet->getAttribute('sheetId'));
        }

        foreach ($missing as $sheetName) {
            $maxSheetNo++;
            $maxRid++;
            $maxSheetId++;

            $sheetPath = 'xl/worksheets/sheet' . $maxSheetNo . '.xml';
            $rid = 'rId' . $maxRid;

            $sheetXml = makeSheetXml($required[$sheetName], array());
            if (!$zip->addFromString($sheetPath, $sheetXml)) {
                fail('No se pudo crear la hoja XML de ' . $sheetName . '.', 500);
            }

            $sheet = $dom->createElementNS(
                'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
                'sheet'
            );
            $sheet->setAttribute('name', $sheetName);
            $sheet->setAttribute('sheetId', (string)$maxSheetId);
            $sheet->setAttributeNS(
                'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
                'r:id',
                $rid
            );
            $sheetsNode->appendChild($sheet);

            $rel = $relDom->createElementNS(
                'http://schemas.openxmlformats.org/package/2006/relationships',
                'Relationship'
            );
            $rel->setAttribute('Id', $rid);
            $rel->setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet');
            $rel->setAttribute('Target', 'worksheets/sheet' . $maxSheetNo . '.xml');
            $relsRoot->appendChild($rel);

            $override = $ctDom->createElementNS(
                'http://schemas.openxmlformats.org/package/2006/content-types',
                'Override'
            );
            $override->setAttribute('PartName', '/' . $sheetPath);
            $override->setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');
            $ctRoot->appendChild($override);

            $changed = true;
        }

        if (!$zip->deleteName('xl/workbook.xml') || !$zip->addFromString('xl/workbook.xml', $dom->saveXML())) {
            fail('No se pudo guardar la estructura de hojas del libro.', 500);
        }
        if (!$zip->deleteName('xl/_rels/workbook.xml.rels') || !$zip->addFromString('xl/_rels/workbook.xml.rels', $relDom->saveXML())) {
            fail('No se pudo guardar las relaciones del libro.', 500);
        }
        if (!$zip->deleteName('[Content_Types].xml') || !$zip->addFromString('[Content_Types].xml', $ctDom->saveXML())) {
            fail('No se pudo guardar la estructura de tipos de contenido.', 500);
        }

        if (!$zip->close()) {
            @unlink($tmp);
            fail('No se pudo finalizar la creación de las hojas Laboral.', 500);
        }

        if (!rename($tmp, $excelFile)) {
            @unlink($tmp);
            fail('No se pudo sustituir el Excel original al crear las hojas Laboral.', 500);
        }

        return $changed;
    } catch (Throwable $e) {
        @$zip->close();
        @unlink($tmp);
        throw $e;
    }
}

function loadState(string $excelFile, string $configFile): array {
    ensureLaboralSheets($excelFile);
    $zip = openWorkbook($excelFile);

    try {
        $sheetMap = getSheetMap($zip);
        $sharedStrings = getSharedStrings($zip);

        $saldos = readNamedSheet($zip, $sheetMap, 'Saldos', $sharedStrings);
        $gastos = readNamedSheet($zip, $sheetMap, 'Gastos', $sharedStrings);
        $extras = readNamedSheet($zip, $sheetMap, 'AportacionesExtra', $sharedStrings);
        $movimientos = readNamedSheet($zip, $sheetMap, 'Movimientos', $sharedStrings);
        $reglas = readNamedSheet($zip, $sheetMap, 'Reglas', $sharedStrings);
        $laboral = readNamedSheet($zip, $sheetMap, 'Laboral', $sharedStrings);
        $laboralConceptos = readNamedSheet($zip, $sheetMap, 'LaboralConceptos', $sharedStrings);
        $laboralCotizaciones = readNamedSheet($zip, $sheetMap, 'LaboralCotizaciones', $sharedStrings);
        $vehiculoGastos = readNamedSheet($zip, $sheetMap, 'VehiculoGastos', $sharedStrings);
        $vehiculoCarburante = readNamedSheet($zip, $sheetMap, 'VehiculoCarburante', $sharedStrings);
    } finally {
        $zip->close();
    }

    $balances = array();
    foreach ($saldos as $r) {
        if (($r['Fecha'] ?? '') === '') {
            continue;
        }

        $balances[] = array(
            'date' => (string)$r['Fecha'],
            'checking' => (float)($r['Cuenta Corriente'] ?? 0),
            'savings' => (float)($r['Plan de Ahorro'] ?? 0),
            'pension' => (float)($r['Plan de Pensiones'] ?? 0),
            'investment' => (float)($r['Fondo de Inversión'] ?? 0),
        );
    }

    $expenses = array();
    foreach ($gastos as $i => $r) {
        if (($r['Fecha'] ?? '') === '') {
            continue;
        }

        $expenses[] = array(
            'id' => (string)($r['ID'] ?? ('g-' . $i)),
            'date' => (string)$r['Fecha'],
            'concept' => (string)($r['Concepto'] ?? 'Gasto'),
            'amount' => (float)($r['Importe'] ?? 0),
            'type' => (string)($r['Tipo'] ?? 'Recurrente'),
            'category' => (string)($r['Categoría'] ?? 'Otros'),
        );
    }

    $extraContributions = array();
    foreach ($extras as $i => $r) {
        if (($r['Fecha'] ?? '') === '') {
            continue;
        }

        $extraContributions[] = array(
            'id' => (string)($r['ID'] ?? ('x-' . $i)),
            'date' => (string)$r['Fecha'],
            'type' => (string)($r['Tipo'] ?? 'Pensiones'),
            'amount' => (float)($r['Importe'] ?? 0),
            'note' => (string)($r['Nota'] ?? ''),
        );
    }

    // Normalizamos Movimientos sin alterar sus columnas.
    $movementRows = array();
    foreach ($movimientos as $i => $r) {
        $row = $r;
        if (!isset($row['ID']) || $row['ID'] === '') {
            $row['ID'] = 'm-' . ($i + 1);
        }
        $movementRows[] = $row;
    }

    $vehicleExpenses = array();
    foreach ($vehiculoGastos as $i => $r) {
        if (($r['Fecha'] ?? '') === '') continue;
        $vehicleExpenses[] = array('id'=>(string)($r['ID'] ?? ('VE-'.$i)), 'date'=>(string)$r['Fecha'], 'type'=>(string)($r['Tipo'] ?? 'Otros'), 'amount'=>(float)($r['Importe'] ?? 0), 'observations'=>(string)($r['Observaciones'] ?? ''), 'movementId'=>(string)($r['ID movimiento'] ?? ''));
    }
    $vehicleFuel = array();
    foreach ($vehiculoCarburante as $i => $r) {
        if (($r['Fecha'] ?? '') === '') continue;
        $vehicleFuel[] = array('id'=>(string)($r['ID'] ?? ('VF-'.$i)), 'date'=>(string)$r['Fecha'], 'amount'=>(float)($r['Importe'] ?? 0), 'observations'=>(string)($r['Observaciones'] ?? ''), 'movementId'=>(string)($r['ID movimiento'] ?? ''));
    }

    $config = array();
    if (is_file($configFile)) {
        $raw = file_get_contents($configFile);
        $config = json_decode($raw ?: '{}', true);
        if (!is_array($config)) {
            $config = array();
        }
    }

    return array(
        'selectedYear' => (string)($config['selectedYear'] ?? date('Y')),
        'invMonthly' => (float)($config['invMonthly'] ?? 32),
        'penMonthly' => (float)($config['penMonthly'] ?? 70),
        'balances' => $balances,
        'expenses' => $expenses,
        'extraContributions' => $extraContributions,
        'movements' => $movementRows,
        'rules' => $reglas,
        'laboral' => $laboral,
        'laboralConceptos' => $laboralConceptos,
        'laboralCotizaciones' => $laboralCotizaciones,
        'vehicleExpenses' => $vehicleExpenses,
        'vehicleFuel' => $vehicleFuel,
    );
}

function writeNamedSheet(ZipArchive $zip, array $sheetMap, string $sheetName, array $headers, array $rows): void {
    if (!isset($sheetMap[$sheetName])) {
        fail('La hoja "' . $sheetName . '" no existe en el Excel. No se ha modificado el libro.', 500);
    }

    $path = $sheetMap[$sheetName];

    if (!$zip->deleteName($path)) {
        fail('No se puede preparar la hoja "' . $sheetName . '" para su actualización.', 500);
    }

    if (!$zip->addFromString($path, makeSheetXml($headers, $rows))) {
        fail('No se puede escribir la hoja "' . $sheetName . '".', 500);
    }
}

function normaliseNumeric($value): float {
    if ($value === null || $value === '') {
        return 0.0;
    }
    if (is_string($value)) {
        $value = str_replace(',', '.', trim($value));
    }
    return is_numeric($value) ? (float)$value : 0.0;
}

function movementValue(array $movement, string $key): string {
    return isset($movement[$key]) ? (string)$movement[$key] : '';
}

function normaliseMovementDate($value): string {
    $v = trim((string)$value);
    if ($v === '') return '';
    if (preg_match('/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/', $v, $m)) {
        return sprintf('%04d-%02d-%02d', (int)$m[1], (int)$m[2], (int)$m[3]);
    }
    if (preg_match('/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})/', $v, $m)) {
        return sprintf('%04d-%02d-%02d', (int)$m[3], (int)$m[2], (int)$m[1]);
    }
    return strtolower($v);
}

function normaliseMovementText($value): string {
    $v = trim((string)$value);
    $v = preg_replace('/\s+/u', ' ', $v);
    return function_exists('mb_strtolower') ? mb_strtolower($v, 'UTF-8') : strtolower($v);
}

function movementDuplicateKey(array $m): string {
    // No usamos Cuenta porque una importación puede venir sin cuenta indicada.
    // Fecha + fecha valor + banco + concepto + importe + saldo forman una firma
    // suficientemente estable para reconocer una reimportación del mismo movimiento.
    return implode('|', array(
        normaliseMovementText($m['Banco'] ?? ''),
        normaliseMovementDate($m['Fecha'] ?? ''),
        normaliseMovementDate($m['Fecha valor'] ?? ''),
        normaliseMovementText($m['Concepto original'] ?? ($m['Concepto'] ?? '')),
        number_format(normaliseNumeric($m['Importe'] ?? 0), 2, '.', ''),
        number_format(normaliseNumeric($m['Saldo'] ?? 0), 2, '.', '')
    ));
}

function movementRows(array $movements): array {
    $headers = array(
        'ID',
        'Hash',
        'Banco',
        'Cuenta',
        'Fecha',
        'Fecha valor',
        'Concepto original',
        'Importe',
        'Saldo',
        'Tipo',
        'Categoría',
        'Subcategoría',
        'Persona/Entidad',
        'Concepto',
        'Observaciones',
        'Regla',
        'Estado',
        'ID transferencia',
        'Fecha importación'
    );

    $rows = array();

    foreach ($movements as $m) {
        $rows[] = array(
            movementValue($m, 'ID'),
            movementValue($m, 'Hash'),
            movementValue($m, 'Banco'),
            movementValue($m, 'Cuenta'),
            movementValue($m, 'Fecha'),
            movementValue($m, 'Fecha valor'),
            movementValue($m, 'Concepto original'),
            normaliseNumeric($m['Importe'] ?? 0),
            normaliseNumeric($m['Saldo'] ?? 0),
            movementValue($m, 'Tipo'),
            movementValue($m, 'Categoría'),
            movementValue($m, 'Subcategoría'),
            movementValue($m, 'Persona/Entidad'),
            movementValue($m, 'Concepto'),
            movementValue($m, 'Observaciones'),
            movementValue($m, 'Regla'),
            movementValue($m, 'Estado'),
            movementValue($m, 'ID transferencia'),
            movementValue($m, 'Fecha importación'),
        );
    }

    return array($headers, $rows);
}

function updateMovementInWorkbook(string $excelFile, string $lockFile, array $changes): array {
    if (!isset($changes['id']) || trim((string)$changes['id']) === '') {
        fail('Falta el ID del movimiento.', 400);
    }

    $allowed = array('Categoría', 'Subcategoría', 'Observaciones');
    $updates = array();
    foreach ($allowed as $field) {
        if (array_key_exists($field, $changes)) {
            $updates[$field] = (string)$changes[$field];
        }
    }

    if (!$updates) {
        fail('No hay campos de movimiento que actualizar.', 400);
    }

    $lock = fopen($lockFile, 'c');
    if (!$lock || !flock($lock, LOCK_EX)) {
        fail('No se puede bloquear el archivo para actualizar el movimiento.', 503);
    }

    $tmp = null;
    try {
        $tmp = $excelFile . '.tmp-' . bin2hex(random_bytes(5));
        if (!copy($excelFile, $tmp)) {
            fail('No se puede crear la copia temporal del Excel.', 500);
        }

        $zip = new ZipArchive();
        if ($zip->open($tmp) !== true) {
            fail('No se puede abrir la copia temporal del Excel.', 500);
        }

        try {
            $sheetMap = getSheetMap($zip);
            if (!isset($sheetMap['Movimientos'])) {
                fail('La hoja "Movimientos" no existe en el Excel.', 500);
            }

            $sharedStrings = getSharedStrings($zip);
            $xml = $zip->getFromName($sheetMap['Movimientos']);
            if ($xml === false) {
                fail('No se puede leer la hoja "Movimientos".', 500);
            }

            $movements = readSheet($xml, $sharedStrings);
            $found = false;
            $updated = null;

            foreach ($movements as &$movement) {
                if ((string)($movement['ID'] ?? '') !== (string)$changes['id']) {
                    continue;
                }

                foreach ($updates as $field => $value) {
                    $movement[$field] = $value;
                }
                $found = true;
                $updated = $movement;
                break;
            }
            unset($movement);

            if (!$found) {
                $zip->close();
                fail('No se encontró el movimiento con ID "' . (string)$changes['id'] . '".', 404);
            }

            list($headers, $rows) = movementRows($movements);
            if (!$zip->deleteName($sheetMap['Movimientos'])) {
                fail('No se puede preparar la hoja "Movimientos" para su actualización.', 500);
            }
            if (!$zip->addFromString($sheetMap['Movimientos'], makeSheetXml($headers, $rows))) {
                fail('No se puede escribir la hoja "Movimientos".', 500);
            }

            if (!$zip->close()) {
                fail('No se pudo finalizar el archivo Excel.', 500);
            }
        } catch (Throwable $e) {
            $zip->close();
            throw $e;
        }

        if (!rename($tmp, $excelFile)) {
            @unlink($tmp);
            fail('No se pudo sustituir el Excel original.', 500);
        }
        $tmp = null;

        return array('movement' => $updated);
    } finally {
        if ($tmp !== null && is_file($tmp)) {
            @unlink($tmp);
        }
        flock($lock, LOCK_UN);
        fclose($lock);
    }
}

function importMovementsInWorkbook(string $excelFile, string $lockFile, array $incoming): array {
    if (!is_array($incoming)) {
        fail('Los movimientos recibidos no son válidos.', 400);
    }

    $lock = fopen($lockFile, 'c');
    if (!$lock || !flock($lock, LOCK_EX)) {
        fail('No se puede bloquear el archivo para importar movimientos.', 503);
    }

    $tmp = null;
    try {
        $tmp = $excelFile . '.tmp-' . bin2hex(random_bytes(5));
        if (!copy($excelFile, $tmp)) {
            fail('No se puede crear la copia temporal del Excel.', 500);
        }

        $zip = new ZipArchive();
        if ($zip->open($tmp) !== true) {
            fail('No se puede abrir la copia temporal del Excel.', 500);
        }

        try {
            $sheetMap = getSheetMap($zip);
            if (!isset($sheetMap['Movimientos'])) {
                fail('La hoja "Movimientos" no existe en el Excel.', 500);
            }

            $sharedStrings = getSharedStrings($zip);
            $xml = $zip->getFromName($sheetMap['Movimientos']);
            if ($xml === false) {
                fail('No se puede leer la hoja "Movimientos".', 500);
            }

            $existing = readSheet($xml, $sharedStrings);
            $hashes = array();
            $keys = array();
            foreach ($existing as $m) {
                $h = trim((string)($m['Hash'] ?? ''));
                if ($h !== '') $hashes[$h] = true;
                $keys[movementDuplicateKey($m)] = true;
            }

            $read = count($incoming);
            $added = 0;
            $duplicates = 0;
            $now = date('d-m-Y H:i:s');

            foreach ($incoming as $m) {
                if (!is_array($m)) continue;
                $key = movementDuplicateKey($m);
                if (isset($keys[$key])) {
                    $duplicates++;
                    continue;
                }

                // El hash se mantiene para compatibilidad, pero la detección real
                // de duplicados se basa en la firma normalizada del movimiento.
                $hash = hash('sha256', $key);
                $m['Hash'] = $hash;
                $m['ID'] = 'm-' . date('YmdHis') . '-' . bin2hex(random_bytes(4));
                if (!isset($m['Fecha importación']) || trim((string)$m['Fecha importación']) === '') {
                    $m['Fecha importación'] = $now;
                }
                $existing[] = $m;
                $hashes[$hash] = true;
                $keys[$key] = true;
                $added++;
            }

            list($headers, $rows) = movementRows($existing);
            if (!$zip->deleteName($sheetMap['Movimientos'])) {
                fail('No se puede preparar la hoja "Movimientos" para la importación.', 500);
            }
            if (!$zip->addFromString($sheetMap['Movimientos'], makeSheetXml($headers, $rows))) {
                fail('No se puede escribir la hoja "Movimientos".', 500);
            }

            if (!$zip->close()) {
                fail('No se pudo finalizar el archivo Excel.', 500);
            }
        } catch (Throwable $e) {
            $zip->close();
            throw $e;
        }

        if (!rename($tmp, $excelFile)) {
            @unlink($tmp);
            fail('No se pudo sustituir el Excel original.', 500);
        }
        $tmp = null;

        return array('read' => $read, 'added' => $added, 'duplicates' => $duplicates);
    } finally {
        if ($tmp !== null && is_file($tmp)) @unlink($tmp);
        flock($lock, LOCK_UN);
        fclose($lock);
    }
}

function writeWorkbook(string $excelFile, array $state, string $configFile, string $lockFile): void {
    if (!is_dir(dirname($excelFile))) {
        if (!mkdir(dirname($excelFile), 0775, true) && !is_dir(dirname($excelFile))) {
            fail('No se puede crear la carpeta de datos.', 500);
        }
    }

    $lock = fopen($lockFile, 'c');
    if (!$lock || !flock($lock, LOCK_EX)) {
        fail('No se puede bloquear el archivo para guardar.', 503);
    }

    $tmp = null;

    try {
        $tmp = $excelFile . '.tmp-' . bin2hex(random_bytes(5));

        if (!copy($excelFile, $tmp)) {
            fail('No se puede crear la copia temporal del Excel.', 500);
        }

        $zip = new ZipArchive();
        if ($zip->open($tmp) !== true) {
            fail('No se puede abrir la copia temporal del Excel.', 500);
        }

        try {
            $sheetMap = getSheetMap($zip);

            // Hojas antiguas: se actualizan cuando el frontend las envía.
            if (array_key_exists('balances', $state)) {
                $balances = $state['balances'];
                usort($balances, function ($a, $b) {
                    return strcmp((string)($a['date'] ?? ''), (string)($b['date'] ?? ''));
                });

                $rows = array();
                foreach ($balances as $b) {
                    $rows[] = array(
                        (string)($b['date'] ?? ''),
                        normaliseNumeric($b['checking'] ?? 0),
                        normaliseNumeric($b['savings'] ?? 0),
                        normaliseNumeric($b['pension'] ?? 0),
                        normaliseNumeric($b['investment'] ?? 0)
                    );
                }

                writeNamedSheet(
                    $zip,
                    $sheetMap,
                    'Saldos',
                    array('Fecha','Cuenta Corriente','Plan de Ahorro','Plan de Pensiones','Fondo de Inversión'),
                    $rows
                );
            }

            if (array_key_exists('expenses', $state)) {
                $rows = array();

                foreach ($state['expenses'] as $e) {
                    $rows[] = array(
                        (string)($e['date'] ?? ''),
                        (string)($e['concept'] ?? ''),
                        normaliseNumeric($e['amount'] ?? 0),
                        (string)($e['type'] ?? ''),
                        (string)($e['category'] ?? '')
                    );
                }

                writeNamedSheet(
                    $zip,
                    $sheetMap,
                    'Gastos',
                    array('Fecha','Concepto','Importe','Tipo','Categoría'),
                    $rows
                );
            }

            if (array_key_exists('extraContributions', $state)) {
                $rows = array();

                foreach ($state['extraContributions'] as $e) {
                    $rows[] = array(
                        (string)($e['date'] ?? ''),
                        (string)($e['type'] ?? ''),
                        normaliseNumeric($e['amount'] ?? 0),
                        (string)($e['note'] ?? '')
                    );
                }

                writeNamedSheet(
                    $zip,
                    $sheetMap,
                    'AportacionesExtra',
                    array('Fecha','Tipo','Importe','Nota'),
                    $rows
                );
            }

            // Movimientos solo se toca si el frontend los envía explícitamente.
            // Esto evita que una versión antigua del HTML los borre.
            if (array_key_exists('vehicleExpenses', $state)) {
                $rows = array();
                foreach ($state['vehicleExpenses'] as $e) {
                    $rows[] = array((string)($e['id'] ?? ''),(string)($e['date'] ?? ''),(string)($e['type'] ?? 'Otros'),normaliseNumeric($e['amount'] ?? 0),(string)($e['observations'] ?? ''),(string)($e['movementId'] ?? ''));
                }
                writeNamedSheet($zip,$sheetMap,'VehiculoGastos',array('ID','Fecha','Tipo','Importe','Observaciones','ID movimiento'),$rows);
            }
            if (array_key_exists('vehicleFuel', $state)) {
                $rows = array();
                foreach ($state['vehicleFuel'] as $e) {
                    $rows[] = array((string)($e['id'] ?? ''),(string)($e['date'] ?? ''),normaliseNumeric($e['amount'] ?? 0),(string)($e['observations'] ?? ''),(string)($e['movementId'] ?? ''));
                }
                writeNamedSheet($zip,$sheetMap,'VehiculoCarburante',array('ID','Fecha','Importe','Observaciones','ID movimiento'),$rows);
            }

            if (array_key_exists('movements', $state)) {
                list($headers, $rows) = movementRows($state['movements']);

                writeNamedSheet(
                    $zip,
                    $sheetMap,
                    'Movimientos',
                    $headers,
                    $rows
                );
            }

            // Reglas se leen, pero no se sobrescriben todavía.
            // Así conservamos exactamente las reglas actuales.

            if (!$zip->close()) {
                fail('No se pudo finalizar el archivo Excel.', 500);
            }
        } catch (Throwable $e) {
            $zip->close();
            throw $e;
        }

        if (!rename($tmp, $excelFile)) {
            @unlink($tmp);
            fail('No se pudo sustituir el Excel original. Comprueba los permisos de la carpeta.', 500);
        }
        $tmp = null;

        $config = array(
            'selectedYear' => (string)($state['selectedYear'] ?? date('Y')),
            'invMonthly' => (float)($state['invMonthly'] ?? 32),
            'penMonthly' => (float)($state['penMonthly'] ?? 70),
            'updatedAt' => date(DATE_ATOM),
        );

        if (file_put_contents(
            $configFile,
            json_encode($config, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE),
            LOCK_EX
        ) === false) {
            fail('El Excel se guardó, pero no se pudo actualizar el archivo de configuración.', 500);
        }
    } finally {
        if ($tmp !== null && is_file($tmp)) {
            @unlink($tmp);
        }
        flock($lock, LOCK_UN);
        fclose($lock);
    }
}


function removeDuplicateMovementsInWorkbook(string $excelFile, string $lockFile): array {
    $lock = fopen($lockFile, 'c');
    if (!$lock || !flock($lock, LOCK_EX)) fail('No se puede bloquear el archivo para limpiar duplicados.', 503);
    $tmp = null;
    try {
        $tmp = $excelFile . '.tmp-' . bin2hex(random_bytes(5));
        if (!copy($excelFile, $tmp)) fail('No se puede crear la copia temporal del Excel.', 500);
        $zip = new ZipArchive();
        if ($zip->open($tmp) !== true) fail('No se puede abrir la copia temporal del Excel.', 500);
        try {
            $sheetMap = getSheetMap($zip);
            if (!isset($sheetMap['Movimientos'])) fail('La hoja "Movimientos" no existe en el Excel.', 500);
            $sharedStrings = getSharedStrings($zip);
            $xml = $zip->getFromName($sheetMap['Movimientos']);
            if ($xml === false) fail('No se puede leer la hoja "Movimientos".', 500);
            $movements = readSheet($xml, $sharedStrings);
            $seen = array(); $clean = array(); $removed = 0;
            foreach ($movements as $m) {
                $key = movementDuplicateKey($m);
                if (isset($seen[$key])) { $removed++; continue; }
                $seen[$key] = true; $clean[] = $m;
            }
            if ($removed > 0) {
                list($headers, $rows) = movementRows($clean);
                if (!$zip->deleteName($sheetMap['Movimientos']) || !$zip->addFromString($sheetMap['Movimientos'], makeSheetXml($headers, $rows))) {
                    fail('No se pudo reconstruir la hoja "Movimientos".', 500);
                }
            }
            if (!$zip->close()) fail('No se pudo finalizar el archivo Excel.', 500);
        } catch (Throwable $e) { $zip->close(); throw $e; }
        if (!rename($tmp, $excelFile)) { @unlink($tmp); fail('No se pudo sustituir el Excel original.', 500); }
        $tmp = null;
        return array('removed' => $removed, 'remaining' => count($clean));
    } finally {
        if ($tmp !== null && is_file($tmp)) @unlink($tmp);
        flock($lock, LOCK_UN); fclose($lock);
    }
}

$action = $_GET['action'] ?? $_POST['action'] ?? 'state';



function payrollMoney(string $value): float {
    $v = trim($value);
    $v = preg_replace('/[^\d,.\-]/u', '', $v);
    if ($v === '') return 0.0;
    if (strpos($v, ',') !== false && strpos($v, '.') !== false) {
        $v = str_replace('.', '', $v);
        $v = str_replace(',', '.', $v);
    } elseif (strpos($v, ',') !== false) {
        $v = str_replace(',', '.', $v);
    }
    return (float)$v;
}

function payrollFindMoney(string $text, array $labels): float {
    foreach ($labels as $label) {
        // Primero intentamos resolver la línea completa. Esto evita que, por ejemplo,
        // en una línea "IRPF 15,00 % 450,12" se tome 15,00 como importe.
        $lines = preg_split('/\R/u', $text);
        foreach ($lines as $line) {
            if (stripos($line, $label) === false) continue;
            $tail = preg_replace('/^.*?'.preg_quote($label, '/').'/iu', '', $line, 1);
            if (preg_match_all('/-?\d{1,3}(?:[. ]\d{3})*(?:[,\.]\d{1,2})?|-?\d+(?:[,\.]\d{1,2})?/u', $tail, $mm)) {
                foreach ($mm[0] as $raw) {
                    $candidate = trim($raw);
                    $pos = strpos($tail, $candidate);
                    $after = $pos === false ? '' : substr($tail, $pos + strlen($candidate));
                    // Ignorar números que sean porcentajes.
                    if (preg_match('/^\s*%/u', $after)) continue;
                    $value = payrollMoney($candidate);
                    if ($value != 0.0) return $value;
                }
            }
        }
        // Fallback para PDFs cuyo texto no conserva saltos de línea.
        $pattern = '/'.preg_quote($label, '/').'\s*[:\-]?\s*([0-9][0-9\.\,]*)/iu';
        if (preg_match($pattern, $text, $m)) return payrollMoney($m[1]);
    }
    return 0.0;
}

function payrollFindRate(string $text, string $label): float {
    $pattern = '/'.preg_quote($label, '/').'.{0,120}?([0-9]{1,2}(?:[.,][0-9]{1,2})?)\s*%/isu';
    if (preg_match($pattern, $text, $m)) return payrollMoney($m[1]);
    return 0.0;
}

function parsePayrollText(string $text): array {
    $clean = preg_replace('/[ \t]+/u', ' ', $text);
    $clean = preg_replace('/\R+/u', "\n", $clean);

    $period = '';
    if (preg_match('/(?:Fecha\s+emisi[oó]n|Emisi[oó]n)\s*[:\-]?\s*(20\d{2})[-\/](0[1-9]|1[0-2])/iu', $clean, $m)) {
        $period = $m[1].'-'.$m[2];
    } elseif (preg_match('/\b(20\d{2})[-\/](0[1-9]|1[0-2])\b/u', $clean, $m)) {
        $period = $m[1].'-'.$m[2];
    } elseif (preg_match('/(?:periodo|mes|n[oó]mina)\s*[:\-]?\s*(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre)\s+((?:19|20)\d{2})/iu', $clean, $m)) {
        $months = ['enero'=>1,'febrero'=>2,'marzo'=>3,'abril'=>4,'mayo'=>5,'junio'=>6,'julio'=>7,'agosto'=>8,'septiembre'=>9,'setiembre'=>9,'octubre'=>10,'noviembre'=>11,'diciembre'=>12];
        $period = $m[2].'-'.str_pad((string)$months[mb_strtolower($m[1],'UTF-8')],2,'0',STR_PAD_LEFT);
    } elseif (preg_match('/(?:periodo|mes|n[oó]mina)?\s*[:\-]?\s*(0[1-9]|1[0-2])[\/\-]((?:19|20)\d{2})/iu', $clean, $m)) {
        $period = $m[2].'-'.$m[1];
    } elseif (preg_match('/\b((?:19|20)\d{2})[\/\-](0[1-9]|1[0-2])\b/u', $clean, $m)) {
        $period = $m[1].'-'.$m[2];
    } else {
        $period = date('Y-m');
    }

    $issueDate = '';
    if (preg_match('/(?:Fecha\s+emisi[oó]n)\s*[:\-]?\s*([0-9]{1,2}[\/.-][0-9]{1,2}[\/.-]20[0-9]{2})/iu', $clean, $m)) {
        $issueDate = str_replace('.', '/', $m[1]);
    }

    $center = '';
    if (preg_match('/Centro\s+n[oó]mina\s*[:\-]?\s*([^\n]+)/iu', $clean, $m)) $center = trim($m[1]);

    $category = '';
    if (preg_match('/Categor[ií]a[^:\n]*[:\-]\s*([^\n]+)/iu', $clean, $m)) $category = trim($m[1]);
    if ($category === '' && preg_match('/\b(64020\s*-\s*-\s*\(T[ÉE]CNICO FUNCI[ÓO]N ADMINISTRATIVA\))/iu', $clean, $m)) $category = trim($m[1]);

    $gross = payrollFindMoney($clean, ['Total devengos']);
    $discounts = payrollFindMoney($clean, ['Total descuentos','Total descuentos / deducciones','Total descuentos/deducciones']);
    $net = payrollFindMoney($clean, ['Líquido a percibir','Liquido a percibir','Neto a percibir']);
    $irpf = payrollFindMoney($clean, ['IRPF']);
    $irpfRate = payrollFindRate($clean, 'IRPF');
    $base = payrollFindMoney($clean, ['Base de cotización','Base cotización']);
    $ss = payrollFindMoney($clean, ['Cotización Reg. Gral. SS','Cotización Reg. Gral. S.S.','Cotización Rég. Gral. SS']);

    $company = 0.0;
    if (preg_match('/Total empresa\s*[:\-]?\s*([0-9][0-9\.\,]*)/iu', $clean, $m)) $company = payrollMoney($m[1]);
    $cost = $gross + $company;

    $conceptLabels = [
        'SUELDO' => 'Sueldo',
        'COMPLEMENTO DESTINO' => 'Complemento destino',
        'TRIENIOS E.M.55/2003' => 'Trienios',
        'C.ESPECÍFICO/F.R.P.' => 'Complemento específico/F.R.P.',
        'C.ESPECÍFICO/D-EXCL.' => 'Complemento específico/D-EXCL.'
    ];
    $concepts = [];
    foreach ($conceptLabels as $needle => $friendly) {
        $v = payrollFindMoney($clean, [$needle]);
        if ($v != 0.0) $concepts[] = ['key'=>$needle,'concept'=>$friendly,'amount'=>$v];
    }

    $cotLabels = [
        'Cotización Reg. Gral. SS' => 'Cotización Rég. General SS',
        'Cotización desempleo' => 'Desempleo',
        'Formación profesional' => 'Formación profesional',
        'Contingencias comunes' => 'Contingencias comunes',
        'CNAE/EPI incapacidad temporal' => 'CNAE/EPI incapacidad temporal',
        'CNAE/EPI invalidez/muerte/supervivencia' => 'CNAE/EPI invalidez/muerte/supervivencia'
    ];
    $cotizaciones = [];
    foreach ($cotLabels as $needle => $friendly) {
        $pattern = '/'.preg_quote($needle,'/').'.{0,180}?([0-9][0-9\.\,]*)\s*%?.{0,80}?([0-9][0-9\.\,]*)/isu';
        if (preg_match($pattern, $clean, $m)) {
            $cotizaciones[] = ['key'=>$needle,'concept'=>$friendly,'base'=>payrollFindMoney($clean,[$needle]),'rate'=>0,'amount'=>payrollMoney($m[2])];
        }
    }

    return [
        'period'=>$period,'issueDate'=>$issueDate,'center'=>$center,'category'=>$category,
        'gross'=>$gross,'discounts'=>$discounts,'net'=>$net,'irpf'=>$irpf,'irpfRate'=>$irpfRate,
        'base'=>$base,'ss'=>$ss,'company'=>$company,'cost'=>$cost,
        'concepts'=>$concepts,'cotizaciones'=>$cotizaciones
    ];
}

function findPayrollMovement(array $movements, float $net, string $period): array {
    $candidates = [];
    if ($net == 0.0) return $candidates;
    $month = substr($period, 0, 7);
    foreach ($movements as $m) {
        $amount = normaliseNumeric($m['Importe'] ?? 0);
        if ($amount <= 0 || abs($amount - $net) > 0.01) continue;
        $date = normaliseMovementDate($m['Fecha'] ?? '');
        if ($month !== '' && substr($date,0,7) !== $month) continue;
        $concept = normaliseMovementText(($m['Concepto original'] ?? '').' '.($m['Concepto'] ?? ''));
        $score = (strpos($concept,'nomina') !== false || strpos($concept,'nómina') !== false || strpos($concept,'sas') !== false || strpos($concept,'servicio andaluz') !== false) ? 2 : 1;
        $candidates[] = ['id'=>(string)($m['ID'] ?? ''),'date'=>$date,'amount'=>$amount,'concept'=>$m['Concepto original'] ?? ($m['Concepto'] ?? ''),'score'=>$score];
    }
    usort($candidates, function($a,$b){ return $b['score'] <=> $a['score'] ?: strcmp($a['date'],$b['date']); });
    return $candidates;
}

function normalizePayrollType($type){
    $t=mb_strtolower(trim((string)$type),'UTF-8');
    $t=preg_replace('/\s+/u',' ',$t);
    if(in_array($t,['complementaria','complementaria.','compl','complementario','complementaria nómina'],true)) return 'Complementaria';
    if(in_array($t,['extra','extraordinaria','paga extra','extraordinaria.','extraordinario'],true)) return 'Extra';
    return 'Normal';
}

/**
 * Determina el tipo real de nómina a partir del texto extraído del PDF.
 * Se priorizan las menciones explícitas del propio documento y solo se usa
 * Normal como valor por defecto cuando no aparece una indicación clara.
 */
function detectPayrollType(string $text): array {
    // En las nóminas del SAS el tipo aparece de forma explícita en estos
    // campos. No intentamos inferirlo a partir de conceptos de la nómina.
    $clean = preg_replace('/\R+/u', "\n", $text);
    $clean = preg_replace('/[ \t]+/u', ' ', $clean);

    $extractField = static function (string $label, string $text): string {
        $quoted = preg_quote($label, '/');
        if (preg_match('/' . $quoted . '\s*[:\-]?\s*([^\r\n]+)/iu', $text, $m)) {
            return trim(preg_replace('/\s+/u', ' ', $m[1]));
        }
        return '';
    };

    $normaliseValue = static function (string $value): ?string {
        $v = mb_strtolower(trim($value), 'UTF-8');
        $v = preg_replace('/\s+/u', ' ', $v);
        // Nos quedamos con la primera palabra/código, pero aceptamos también
        // las descripciones completas que puedan aparecer en el PDF.
        if (preg_match('/^(?:n\.?\s*)$/iu', $v) || preg_match('/\bnormal\b/iu', $v)) return 'Normal';
        if (preg_match('/^(?:c\.?\s*)$/iu', $v) || preg_match('/\bcomplementaria\b/iu', $v)) return 'Complementaria';
        if (preg_match('/^(?:e\.?\s*)$/iu', $v) || preg_match('/\b(?:extra|extraordinaria)\b/iu', $v)) return 'Extra';
        return null;
    };

    $emision = $extractField('Tip.nóm.emisión', $clean);
    if ($emision === '') $emision = $extractField('Tip.nom.emision', $clean);
    if ($emision === '') $emision = $extractField('Tip.nóm.emision', str_replace('ó','o',$clean));

    $afectacion = $extractField('Tip.nóm.afectación', $clean);
    if ($afectacion === '') $afectacion = $extractField('Tip.nom.afectacion', $clean);
    if ($afectacion === '') $afectacion = $extractField('Tip.nóm.afectación', str_replace('ó','o',$clean));

    $typeEmission = $normaliseValue($emision);
    $typeAffectation = $normaliseValue($afectacion);

    // La clasificación principal será la de emisión. Si no está disponible,
    // utilizamos la de afectación.
    $type = $typeEmission ?: ($typeAffectation ?: 'Normal');
    $sourceParts = [];
    if ($emision !== '') $sourceParts[] = 'Tip.nóm.emisión: ' . $emision;
    if ($afectacion !== '') $sourceParts[] = 'Tip.nóm.afectación: ' . $afectacion;

    return [
        'type' => $type,
        'typeEmission' => $typeEmission ?: '',
        'typeAffectation' => $typeAffectation ?: '',
        'emissionValue' => $emision,
        'affectationValue' => $afectacion,
        'source' => $sourceParts ? implode(' | ', $sourceParts) : 'No se encontraron los campos de tipo; se usa Normal como valor por defecto.'
    ];
}

function addPayrollToWorkbook(string $excelFile, string $lockFile, array $p, string $movementId): void {
    $lock = fopen($lockFile,'c');
    if (!$lock || !flock($lock,LOCK_EX)) fail('No se puede bloquear el Excel para guardar la nómina.',503);
    $tmp = null;
    try {
        $tmp=$excelFile.'.tmp-'.bin2hex(random_bytes(5));
        if(!copy($excelFile,$tmp)) fail('No se puede crear la copia temporal del Excel.',500);
        $zip=new ZipArchive();
        if($zip->open($tmp)!==true) fail('No se puede abrir la copia temporal del Excel.',500);
        try {
            $map=getSheetMap($zip); $ss=getSharedStrings($zip);
            $lab=readNamedSheet($zip,$map,'Laboral',$ss);
            $con=readNamedSheet($zip,$map,'LaboralConceptos',$ss);
            $cot=readNamedSheet($zip,$map,'LaboralCotizaciones',$ss);
            $id='NOM-'.$p['period'].'-'.strtolower($p['type']);
            $replaced=false;
            foreach($lab as &$r){
                if((string)($r['ID']??'')===$id){
                    $r['Fecha emisión']=$p['issueDate']; $r['Centro']=$p['center']; $r['Devengos']=$p['gross'];
                    $r['Descuentos']=$p['discounts']; $r['Neto']=$p['net']; $r['IRPF']=$p['irpf']; $r['IRPF %']=$p['irpfRate'];
                    $r['Base cotización']=$p['base']; $r['SS trabajador']=$p['ss']; $r['Aportación empresa']=$p['company'];
                    $r['Coste laboral']=$p['cost']; $r['ID movimiento']=$movementId; $r['Documento']=$p['document'];
                    $replaced=true; break;
                }
            } unset($r);
            if(!$replaced) $lab[]=['ID'=>$id,'Periodo'=>$p['period'],'Fecha emisión'=>$p['issueDate'],'Centro'=>$p['center'],'Tipo'=>$p['type'],'Días'=>'','Devengos'=>$p['gross'],'Descuentos'=>$p['discounts'],'Neto'=>$p['net'],'IRPF'=>$p['irpf'],'IRPF %'=>$p['irpfRate'],'Base cotización'=>$p['base'],'SS trabajador'=>$p['ss'],'Aportación empresa'=>$p['company'],'Coste laboral'=>$p['cost'],'ID movimiento'=>$movementId,'Documento'=>$p['document'],'Observaciones'=>''];
            $con=array_values(array_filter($con,function($r)use($id){return (string)($r['ID nómina']??'')!==$id;}));
            foreach($p['concepts'] as $x) $con[]=['ID nómina'=>$id,'Clave'=>$x['key'],'Concepto'=>$x['concept'],'Importe'=>$x['amount']];
            $cot=array_values(array_filter($cot,function($r)use($id){return (string)($r['ID nómina']??'')!==$id;}));
            foreach($p['cotizaciones'] as $x) $cot[]=['ID nómina'=>$id,'Clave'=>$x['key'],'Concepto'=>$x['concept'],'Base'=>$x['base'],'Tipo'=>$x['rate'],'Cuota'=>$x['amount']];
            writeNamedSheet($zip,$map,'Laboral',['ID','Periodo','Fecha emisión','Centro','Tipo','Días','Devengos','Descuentos','Neto','IRPF','IRPF %','Base cotización','SS trabajador','Aportación empresa','Coste laboral','ID movimiento','Documento','Observaciones'],array_map(function($r){return array_values($r);},$lab));
            writeNamedSheet($zip,$map,'LaboralConceptos',['ID nómina','Clave','Concepto','Importe'],array_map(function($r){return array_values($r);},$con));
            writeNamedSheet($zip,$map,'LaboralCotizaciones',['ID nómina','Clave','Concepto','Base','Tipo','Cuota'],array_map(function($r){return array_values($r);},$cot));
            if(!$zip->close()) fail('No se pudo finalizar el Excel.',500);
        }catch(Throwable $e){$zip->close();throw $e;}
        if(!rename($tmp,$excelFile)){@unlink($tmp);fail('No se pudo sustituir el Excel original.',500);}
        $tmp=null;
    }finally{if($tmp!==null&&is_file($tmp))@unlink($tmp);flock($lock,LOCK_UN);fclose($lock);}
}

if ($action === 'uploadPayrollPdf' && $_SERVER['REQUEST_METHOD'] === 'POST') {
    if (!isset($_FILES['pdf']) || !is_array($_FILES['pdf'])) fail('No se ha recibido ningún PDF.',400);
    $f=$_FILES['pdf']; if((int)($f['error']??-1)!==UPLOAD_ERR_OK) fail('Error al subir el PDF.',400);
    $name=basename((string)$f['name']); $tmp=(string)$f['tmp_name'];
    if(strtolower(pathinfo($name,PATHINFO_EXTENSION))!=='pdf') fail('Solo se admiten archivos PDF.',400);
    $baseDocs=$baseDir.'/documentos'; $nomDir=$baseDocs.'/nominas';
    foreach([$baseDocs,$nomDir] as $dir) if(!is_dir($dir)&&!@mkdir($dir,0775,true)&&!is_dir($dir)) fail('No se puede crear la carpeta de nóminas.',500);
    $pdftotext=trim((string)@shell_exec('command -v pdftotext 2>/dev/null')); $text='';
    if($pdftotext!==''){ $txt=tempnam(sys_get_temp_dir(),'nom_'); @shell_exec(escapeshellcmd($pdftotext).' -layout '.escapeshellarg($tmp).' '.escapeshellarg($txt).' 2>/dev/null'); if($txt&&is_file($txt)){ $text=(string)@file_get_contents($txt);@unlink($txt); } }
    if($text==='') fail('No se ha podido extraer texto del PDF en el servidor.',500);
    $p=parsePayrollText($text); $detectedType=detectPayrollType($text); $p['type']=$detectedType['type']; $p['Tipo']=$p['type']; $p['typeSource']=$detectedType['source']; $p['document']='';
    $year=substr($p['period'],0,4); $yearDir=$nomDir.'/'.$year;
    if(!is_dir($yearDir)&&!@mkdir($yearDir,0775,true)&&!is_dir($yearDir)) fail('No se puede crear la carpeta del año.',500);
    $safeType=strtolower(normalizePayrollType($p['type']??'Normal'));
    $targetName='Nomina_'.$p['period'].'_'.$safeType.'.pdf'; $target=$yearDir.'/'.$targetName;
    if(is_file($target)) fail('Ya existe una nómina de tipo '.$p['type'].' para '.$p['period'].'.',409);
    if(!@move_uploaded_file($tmp,$target)) fail('PHP no puede escribir el PDF. Comprueba los permisos de '.$yearDir.'.',500);
    $p['document']='documentos/nominas/'.$year.'/'.$targetName;
    $state=loadState($excelFile,$configFile);
    $candidates=findPayrollMovement($state['movements'],$p['net'],$p['period']);
    respond(['ok'=>true,'requiresConfirmation'=>true,'payroll'=>$p,'candidates'=>$candidates]);
}

if ($action === 'viewPayrollPdf' && $_SERVER['REQUEST_METHOD'] === 'GET') {
    $relative = str_replace('\\', '/', trim((string)($_GET['path'] ?? '')));
    $relative = ltrim($relative, '/');
    if ($relative === '' || !preg_match('#^documentos/nominas/[A-Za-z0-9._/-]+\.pdf$#i', $relative)) {
        http_response_code(400);
        exit('Ruta de PDF no válida.');
    }
    $baseReal = realpath($baseDir . DIRECTORY_SEPARATOR . 'documentos' . DIRECTORY_SEPARATOR . 'nominas');
    $file = realpath($baseDir . DIRECTORY_SEPARATOR . str_replace('/', DIRECTORY_SEPARATOR, $relative));
    if ($baseReal === false || $file === false || strpos($file, $baseReal . DIRECTORY_SEPARATOR) !== 0 || !is_file($file)) {
        http_response_code(404);
        exit('PDF no encontrado.');
    }
    header('Content-Type: application/pdf');
    header('Content-Disposition: inline; filename="' . basename($file) . '"');
    header('Content-Length: ' . filesize($file));
    header('Cache-Control: private, max-age=0, must-revalidate');
    readfile($file);
    exit;
}

if ($action === 'deletePayroll' && $_SERVER['REQUEST_METHOD'] === 'POST') {
    $payload=json_decode(file_get_contents('php://input')?:'',true);
    $id=trim((string)($payload['id']??''));
    if($id==='' || !preg_match('/^NOM-20\d{2}-(0[1-9]|1[0-2])(?:-(normal|complementaria|extra))?$/i',$id)) fail('Identificador de nómina no válido.',400);
    $lock=fopen($lockFile,'c');
    if(!$lock || !flock($lock,LOCK_EX)) fail('No se puede bloquear el Excel para eliminar la nómina.',503);
    $tmp=null; $deletedPdf='';
    try {
        $tmp=$excelFile.'.tmp-'.bin2hex(random_bytes(5));
        if(!copy($excelFile,$tmp)) fail('No se puede crear la copia temporal del Excel.',500);
        $zip=new ZipArchive(); if($zip->open($tmp)!==true) fail('No se puede abrir la copia temporal del Excel.',500);
        try {
            $map=getSheetMap($zip); $ss=getSharedStrings($zip);
            $lab=readNamedSheet($zip,$map,'Laboral',$ss);
            $con=readNamedSheet($zip,$map,'LaboralConceptos',$ss);
            $cot=readNamedSheet($zip,$map,'LaboralCotizaciones',$ss);
            $found=null; $newLab=[];
            foreach($lab as $r){
                if((string)($r['ID']??'')===$id){ $found=$r; continue; }
                $newLab[]=$r;
            }
            if($found===null) fail('No se ha encontrado la nómina indicada.',404);
            $con=array_values(array_filter($con,function($r)use($id){return (string)($r['ID nómina']??'')!==$id;}));
            $cot=array_values(array_filter($cot,function($r)use($id){return (string)($r['ID nómina']??'')!==$id;}));
            writeNamedSheet($zip,$map,'Laboral',['ID','Periodo','Fecha emisión','Centro','Tipo','Días','Devengos','Descuentos','Neto','IRPF','IRPF %','Base cotización','SS trabajador','Aportación empresa','Coste laboral','ID movimiento','Documento','Observaciones'],array_map(function($r){return array_values($r);},$newLab));
            writeNamedSheet($zip,$map,'LaboralConceptos',['ID nómina','Clave','Concepto','Importe'],array_map(function($r){return array_values($r);},$con));
            writeNamedSheet($zip,$map,'LaboralCotizaciones',['ID nómina','Clave','Concepto','Base','Tipo','Cuota'],array_map(function($r){return array_values($r);},$cot));
            if(!$zip->close()) fail('No se pudo finalizar el Excel.',500);
        } catch(Throwable $e){$zip->close();throw $e;}
        if(!rename($tmp,$excelFile)){@unlink($tmp);fail('No se pudo sustituir el Excel original.',500);} $tmp=null;
        $document=(string)($found['Documento']??'');
        if($document!=='' && preg_match('#^documentos/nominas/20\d{2}/[A-Za-z0-9._-]+\.pdf$#i',$document)){
            $file=$baseDir.DIRECTORY_SEPARATOR.str_replace('/',DIRECTORY_SEPARATOR,$document);
            if(is_file($file)) { @unlink($file); $deletedPdf=$document; }
        }
        respond(['ok'=>true,'message'=>'Nómina eliminada correctamente.','id'=>$id,'document'=>$deletedPdf]);
    } finally { if($tmp!==null&&is_file($tmp))@unlink($tmp); flock($lock,LOCK_UN); fclose($lock); }
}

if ($action === 'confirmPayrollPdf' && $_SERVER['REQUEST_METHOD'] === 'POST') {
    $payload=json_decode(file_get_contents('php://input')?:'',true);
    if(!is_array($payload)||!isset($payload['payroll'])) fail('Datos de nómina no válidos.',400);
    $p=$payload['payroll']; $movementId=(string)($payload['movementId']??''); $p['type']=normalizePayrollType($p['type']??($p['Tipo']??'Normal')); $p['Tipo']=$p['type'];
    if(empty($p['period'])||empty($p['document'])) fail('Faltan datos de la nómina.',400);
    if(!preg_match('/^20\d{2}-(0[1-9]|1[0-2])$/',(string)$p['period'])) fail('El periodo de la nómina no es válido.',400);
    $document=(string)$p['document'];
    if(!preg_match('#^documentos/nominas/20\d{2}/[A-Za-z0-9._-]+\.pdf$#i',$document)) fail('El documento de la nómina no es válido.',400);
    $documentReal=realpath($baseDir.DIRECTORY_SEPARATOR.str_replace('/',DIRECTORY_SEPARATOR,$document));
    $nominasBase=realpath($baseDir.DIRECTORY_SEPARATOR.'documentos'.DIRECTORY_SEPARATOR.'nominas');
    if($documentReal===false || $nominasBase===false || strpos($documentReal,$nominasBase.DIRECTORY_SEPARATOR)!==0 || !is_file($documentReal)) fail('No se encuentra el PDF de la nómina.',404);
    addPayrollToWorkbook($excelFile,$lockFile,$p,$movementId);
    respond(['ok'=>true,'message'=>'Nómina registrada correctamente.','payrollId'=>'NOM-'.$p['period']]);
}

if ($action === 'state' && $_SERVER['REQUEST_METHOD'] === 'GET') {
    try {
        $state = loadState($excelFile, $configFile);

        respond(array(
            'ok' => true,
            'data' => $state,
            'file' => basename($excelFile),
            'updatedAt' => date(DATE_ATOM, filemtime($excelFile))
        ));
    } catch (Throwable $e) {
        fail($e->getMessage(), 500);
    }
}

if ($action === 'removeDuplicateMovements' && $_SERVER['REQUEST_METHOD'] === 'POST') {
    try {
        $result = removeDuplicateMovementsInWorkbook($excelFile, $lockFile);
        respond(array('ok' => true, 'removed' => $result['removed'], 'remaining' => $result['remaining']));
    } catch (Throwable $e) {
        fail($e->getMessage(), 500);
    }
}

if ($action === 'importMovements' && $_SERVER['REQUEST_METHOD'] === 'POST') {
    $raw = file_get_contents('php://input');
    $payload = json_decode($raw ?: '', true);
    if (!is_array($payload) || !isset($payload['movements']) || !is_array($payload['movements'])) {
        fail('Datos de importación no válidos.', 400);
    }
    try {
        $result = importMovementsInWorkbook($excelFile, $lockFile, $payload['movements']);
        respond(array(
            'ok' => true,
            'message' => 'Importación completada',
            'read' => $result['read'],
            'added' => $result['added'],
            'duplicates' => $result['duplicates'],
            'updatedAt' => date(DATE_ATOM, filemtime($excelFile))
        ));
    } catch (Throwable $e) {
        fail($e->getMessage(), 500);
    }
}

if ($action === 'save' && $_SERVER['REQUEST_METHOD'] === 'POST') {
    $raw = file_get_contents('php://input');
    $payload = json_decode($raw ?: '', true);

    if (!is_array($payload) || !isset($payload['data']) || !is_array($payload['data'])) {
        fail('Datos recibidos no válidos.', 400);
    }

    try {
        writeWorkbook($excelFile, $payload['data'], $configFile, $lockFile);

        respond(array(
            'ok' => true,
            'message' => 'Guardado correctamente',
            'updatedAt' => date(DATE_ATOM, filemtime($excelFile))
        ));
    } catch (Throwable $e) {
        fail($e->getMessage(), 500);
    }
}

if ($action === 'updateMovement' && $_SERVER['REQUEST_METHOD'] === 'POST') {
    $raw = file_get_contents('php://input');
    $payload = json_decode($raw ?: '', true);

    if (!is_array($payload)) {
        fail('Datos recibidos no válidos.', 400);
    }

    try {
        $result = updateMovementInWorkbook($excelFile, $lockFile, $payload);
        respond(array(
            'ok' => true,
            'message' => 'Movimiento actualizado correctamente',
            'movement' => $result['movement'],
            'updatedAt' => date(DATE_ATOM, filemtime($excelFile))
        ));
    } catch (Throwable $e) {
        fail($e->getMessage(), 500);
    }
}

if ($action === 'download' && $_SERVER['REQUEST_METHOD'] === 'GET') {
    if (!is_file($excelFile)) {
        fail('No se encuentra el Excel.', 404);
    }

    header_remove('Content-Type');
    header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    header('Content-Disposition: attachment; filename="finanzas_2026.xlsx"');
    header('Content-Length: ' . filesize($excelFile));
    readfile($excelFile);
    exit;
}

respond(array('ok' => false, 'error' => 'Acción no válida.'), 400);

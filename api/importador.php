<?php
declare(strict_types=1);

header('Content-Type: application/json; charset=utf-8');
header('Cache-Control: no-store');

$baseDir = dirname(__DIR__);
$dataDir = $baseDir . '/datos';
$excelFile = $dataDir . '/finanzas_2026.xlsx';
$autoload = $baseDir . '/vendor/autoload.php';

function out(array $d, int $s = 200): void
{
    http_response_code($s);
    echo json_encode(
        $d,
        JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES
    );
    exit;
}

function n($v): string
{
    $s = trim((string)$v);
    $s = preg_replace('/\s+/u', ' ', $s) ?? $s;
    return mb_strtoupper($s, 'UTF-8');
}

function hn($v): string
{
    $s = n($v);

    $s = strtr($s, [
        'Á' => 'A',
        'É' => 'E',
        'Í' => 'I',
        'Ó' => 'O',
        'Ú' => 'U',
        'Ü' => 'U',
        'Ñ' => 'N'
    ]);

    return preg_replace('/[^A-Z0-9]+/', '', $s) ?? $s;
}

function findCol(array $h, array $a): ?int
{
    foreach ($a as $x) {
        foreach ($h as $i => $v) {
            if (hn($x) === hn($v)) {
                return $i;
            }
        }
    }

    return null;
}

function money($v): float
{
    if (is_numeric($v)) {
        return (float)$v;
    }

    $s = str_replace(
        ['€', ' ', '−'],
        '',
        trim((string)$v)
    );

    if (strpos($s, ',') !== false && strpos($s, '.') !== false) {
        $s = str_replace('.', '', $s);
        $s = str_replace(',', '.', $s);
    } else {
        $s = str_replace(',', '.', $s);
    }

    $s = preg_replace('/[^0-9.\-+]/', '', $s) ?? '0';

    return is_numeric($s) ? (float)$s : 0;
}

function datev($v): string
{
    if ($v instanceof DateTimeInterface) {
        return $v->format('Y-m-d');
    }

    if (is_numeric($v)) {
        try {
            return PhpOffice\PhpSpreadsheet\Shared\Date
                ::excelToDateTimeObject((float)$v)
                ->format('Y-m-d');
        } catch (Throwable $e) {
        }
    }

    $s = trim((string)$v);

    foreach (['d/m/Y', 'd-m-Y', 'Y-m-d', 'd/m/y', 'd-m-y'] as $f) {
        $d = DateTime::createFromFormat($f, $s);

        if ($d && $d->format($f) === $s) {
            return $d->format('Y-m-d');
        }
    }

    $t = strtotime($s);

    return $t ? date('Y-m-d', $t) : '';
}

function hashMov(array $m): string
{
    return hash(
        'sha256',
        implode('|', [
            n($m['Banco']),
            n($m['Cuenta']),
            $m['Fecha'],
            number_format((float)$m['Importe'], 2, '.', ''),
            n($m['Concepto original'])
        ])
    );
}

function defaults(array &$m): void
{
    $t = n($m['Concepto original']);

    $m['Tipo'] = $m['Importe'] < 0 ? 'Gasto' : 'Ingreso';
    $m['Categoría'] = $m['Importe'] < 0 ? 'Otros' : 'Ingresos';
    $m['Subcategoría'] = 'Otros';
    $m['Persona/Entidad'] = '';
    $m['Concepto'] = $m['Concepto original'];
    $m['Observaciones'] = '';
    $m['Regla'] = '';
    $m['Estado'] = 'Pendiente';
    $m['ID transferencia'] = '';

    if (strpos($t, 'BIZUM') !== false) {

        if (
            strpos($t, 'ENVIO') !== false ||
            strpos($t, 'ENVIADO') !== false
        ) {
            $m['Tipo'] = 'Bizum enviado';
            $m['Categoría'] = 'Bizum';
            $m['Subcategoría'] = 'Enviado';

        } elseif (
            strpos($t, 'RECIB') !== false ||
            strpos($t, 'RECEPC') !== false
        ) {
            $m['Tipo'] = 'Bizum recibido';
            $m['Categoría'] = 'Bizum';
            $m['Subcategoría'] = 'Recibido';
        }
    }
}

function rules($book): array
{
    $sh = $book->getSheetByName('Reglas');

    if (!$sh) {
        return [];
    }

    $rows = $sh->toArray(null, true, true, false);

    if (!$rows) {
        return [];
    }

    $heads = array_map('strval', array_shift($rows));
    $r = [];

    foreach ($rows as $row) {
        $x = [];

        foreach ($heads as $i => $h) {
            $x[$h] = $row[$i] ?? '';
        }

        if (trim((string)($x['Patrón'] ?? '')) !== '') {
            $r[] = $x;
        }
    }

    usort(
        $r,
        fn($a, $b) =>
            (int)($b['Prioridad'] ?? 999) <=>
            (int)($a['Prioridad'] ?? 999)
    );

    return $r;
}

function applyRules(array &$m, array $rules): void
{
    foreach ($rules as $r) {

        if (
            strtolower(trim((string)($r['Activa'] ?? ''))) !== 'sí'
        ) {
            continue;
        }

        $pat = n($r['Patrón'] ?? '');
        $field = n($r['Campo'] ?? 'Concepto');

        $value =
            $field === 'BANCO'
                ? n($m['Banco'])
                : (
                    $field === 'CUENTA'
                        ? n($m['Cuenta'])
                        : n($m['Concepto original'])
                );

        if (
            $pat === '' ||
            strpos($value, $pat) === false
        ) {
            continue;
        }

        if (
            ($r['Banco'] ?? '') !== '' &&
            n($r['Banco']) !== n($m['Banco'])
        ) {
            continue;
        }

        if (
            ($r['Cuenta'] ?? '') !== '' &&
            n($r['Cuenta']) !== n($m['Cuenta'])
        ) {
            continue;
        }

        $a = abs((float)$m['Importe']);

        if (
            ($r['Importe desde'] ?? '') !== '' &&
            $a < money($r['Importe desde'])
        ) {
            continue;
        }

        if (
            ($r['Importe hasta'] ?? '') !== '' &&
            $a > money($r['Importe hasta'])
        ) {
            continue;
        }

        foreach (
            ['Tipo', 'Categoría', 'Subcategoría', 'Persona/Entidad']
            as $k
        ) {
            if (($r[$k] ?? '') !== '') {
                $m[$k] = $r[$k];
            }
        }

        $m['Regla'] = $r['Patrón'];
        $m['Estado'] = 'Revisado';

        return;
    }
}

function existing($book): array
{
    $sh = $book->getSheetByName('Movimientos');

    if (!$sh) {
        return [];
    }

    $rows = $sh->toArray(null, true, true, false);

    if (!$rows) {
        return [];
    }

    $heads = array_map('strval', array_shift($rows));
    $o = [];

    foreach ($rows as $row) {
        $m = [];

        foreach ($heads as $i => $h) {
            $m[$h] = $row[$i] ?? '';
        }

        if (($m['Hash'] ?? '') !== '') {
            $o[$m['Hash']] = $m;
        }
    }

    return $o;
}

$HEAD = [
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
];

if (!is_file($autoload)) {
    out([
        'ok' => false,
        'error' => 'Falta vendor/autoload.php. Instala PhpSpreadsheet con Composer.'
    ], 500);
}

require_once $autoload;

if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
    out([
        'ok' => false,
        'error' => 'Usa POST.'
    ], 405);
}

if (
    !isset($_FILES['file']) ||
    $_FILES['file']['error'] !== UPLOAD_ERR_OK
) {
    out([
        'ok' => false,
        'error' => 'Archivo no recibido.'
    ], 400);
}

$bank = trim((string)($_POST['banco'] ?? ''));
$account = trim((string)($_POST['cuenta'] ?? ''));

if (!in_array($bank, ['Openbank', 'Kutxabank'], true)) {
    out([
        'ok' => false,
        'error' => 'Banco no válido.'
    ], 400);
}

if ($account === '') {
    out([
        'ok' => false,
        'error' => 'Cuenta no indicada.'
    ], 400);
}

if (
    !in_array(
        strtolower(pathinfo($_FILES['file']['name'], PATHINFO_EXTENSION)),
        ['xls', 'xlsx'],
        true
    )
) {
    out([
        'ok' => false,
        'error' => 'Solo XLS/XLSX.'
    ], 400);
}

if (!is_file($excelFile)) {
    out([
        'ok' => false,
        'error' => 'No existe datos/finanzas_2026.xlsx.'
    ], 500);
}

try {

    $reader = PhpOffice\PhpSpreadsheet\IOFactory
        ::createReaderForFile($_FILES['file']['tmp_name']);

    $reader->setReadDataOnly(true);

    $in = $reader
        ->load($_FILES['file']['tmp_name'])
        ->getActiveSheet()
        ->toArray(null, true, true, false);

    if (!$in) {
        throw new RuntimeException(
            'Excel de movimientos vacío.'
        );
    }

    $heads = array_map('strval', array_shift($in));

    $dc = findCol($heads, ['Fecha',
    'Fecha Operación',
    'Fecha operación']);
    $vc = findCol($heads, ['Fecha valor']);
    $cc = findCol(
        $heads,
        ['Concepto', 'Descripción', 'Descripcion']
    );
    $ac = findCol(
        $heads,
        ['Importe', 'Cantidad']
    );
    $sc = findCol($heads, ['Saldo']);

    if (
        $dc === null ||
        $cc === null ||
        $ac === null
    ) {
        throw new RuntimeException(
            'No se encuentran Fecha, Concepto y/o Importe en el fichero bancario.'
        );
    }

    $book = PhpOffice\PhpSpreadsheet\IOFactory
        ::load($excelFile);

    $rules = rules($book);
    $all = existing($book);

    $read = 0;
    $new = 0;
    $dup = 0;

    foreach ($in as $row) {

        $date = datev($row[$dc] ?? '');
        $concept = trim((string)($row[$cc] ?? ''));

        if ($date === '' || $concept === '') {
            continue;
        }

        $read++;

        $m = [
            'ID' => '',
            'Hash' => '',
            'Banco' => $bank,
            'Cuenta' => $account,
            'Fecha' => $date,
            'Fecha valor' =>
                $vc !== null
                    ? datev($row[$vc] ?? '')
                    : $date,
            'Concepto original' => $concept,
            'Importe' => money($row[$ac] ?? 0),
            'Saldo' =>
                $sc !== null
                    ? money($row[$sc] ?? 0)
                    : '',
            'Tipo' => '',
            'Categoría' => '',
            'Subcategoría' => '',
            'Persona/Entidad' => '',
            'Concepto' => '',
            'Observaciones' => '',
            'Regla' => '',
            'Estado' => 'Pendiente',
            'ID transferencia' => '',
            'Fecha importación' =>
                date('Y-m-d H:i:s')
        ];

        defaults($m);

        $m['Hash'] = hashMov($m);

        if (isset($all[$m['Hash']])) {
            $dup++;
            continue;
        }

        applyRules($m, $rules);

        $m['ID'] =
            'MOV-' .
            date('YmdHis') .
            '-' .
            bin2hex(random_bytes(3));

        $all[$m['Hash']] = $m;
        $new++;
    }

    $rows = array_values($all);

    usort(
        $rows,
        fn($a, $b) =>
            strcmp(
                (string)$a['Fecha'],
                (string)$b['Fecha']
            )
    );

    $oldSheet = $book->getSheetByName('Movimientos');

    if ($oldSheet) {
        $book->removeSheetByIndex(
            $book->getIndex($oldSheet)
        );
    }

    $sh = $book->createSheet();
    $sh->setTitle('Movimientos');

    foreach ($HEAD as $i => $h) {
        $sh->setCellValueByColumnAndRow(
            $i + 1,
            1,
            $h
        );
    }

    foreach ($rows as $r => $m) {
        foreach ($HEAD as $i => $h) {
            $sh->setCellValueByColumnAndRow(
                $i + 1,
                $r + 2,
                $m[$h] ?? ''
            );
        }
    }

    $sh->freezePane('A2');

    $sh->getAutoFilter()->setRange(
        'A1:S' . max(1, count($rows) + 1)
    );

    $tmp =
        $excelFile .
        '.tmp-' .
        bin2hex(random_bytes(4));

    PhpOffice\PhpSpreadsheet\IOFactory
        ::createWriter($book, 'Xlsx')
        ->save($tmp);

    if (!rename($tmp, $excelFile)) {
        @unlink($tmp);

        throw new RuntimeException(
            'No se pudo reemplazar el Excel.'
        );
    }

    out([
        'ok' => true,
        'leidos' => $read,
        'nuevos' => $new,
        'duplicados' => $dup,
        'total_movimientos' => count($rows)
    ]);

} catch (Throwable $e) {

    error_log(
        '[Finanzas SIC] ' .
        $e->getMessage()
    );

    out([
        'ok' => false,
        'error' => $e->getMessage()
    ], 500);
}

<?php
header('Content-Type: application/json');
error_reporting(E_ALL);
ini_set('display_errors', 0);

// Configuration
$upload_dir = __DIR__ . '/uploads/';
$output_dir = __DIR__ . '/outputs/';
$python_script = __DIR__ . '/clean_data.py';

// Python path - sesuaikan dengan sistem Anda
$python_path = 'C:/Users/Ari Friatna/AppData/Local/Programs/Python/Python313/python.exe';

// Create directories
if (!file_exists($upload_dir)) mkdir($upload_dir, 0777, true);
if (!file_exists($output_dir)) mkdir($output_dir, 0777, true);

// Clean old files
function cleanOldFiles($dir, $maxAge)
{
    $files = glob($dir . '*');
    if (!$files) return;
    $now = time();
    foreach ($files as $file) {
        if (is_file($file) && ($now - filemtime($file)) > $maxAge) {
            @unlink($file);
        }
    }
}
// cleanOldFiles($upload_dir, 3600);
// cleanOldFiles($output_dir, 3600);

try {
    if (!isset($_FILES['file1'])) {
        throw new Exception('Tidak ada file yang diupload');
    }

    $mode = $_POST['mode'] ?? 'single';
    $month_count = (int)($_POST['monthCount'] ?? 1);
    if ($month_count < 1) $month_count = 1;

    $file1 = $_FILES['file1'];

    $allowed_ext = ['xls', 'xlsx'];
    $file1_ext = strtolower(pathinfo($file1['name'], PATHINFO_EXTENSION));

    if (!in_array($file1_ext, $allowed_ext)) {
        throw new Exception('File format tidak didukung. Gunakan .xls atau .xlsx');
    }

    if ($file1['error'] !== UPLOAD_ERR_OK) {
        throw new Exception('Upload file gagal. Error: ' . $file1['error']);
    }

    $timestamp = time() . '_' . rand(1000, 9999);
    $file1_path = $upload_dir . 'file1_' . $timestamp . '.' . $file1_ext;

    if (!move_uploaded_file($file1['tmp_name'], $file1_path)) {
        throw new Exception('Gagal menyimpan file ke server');
    }

    $file2_path = '';
    if ($mode === 'merge') {
        if (!isset($_FILES['file2'])) {
            throw new Exception('File 2 diperlukan untuk mode merge');
        }

        $file2 = $_FILES['file2'];
        $file2_ext = strtolower(pathinfo($file2['name'], PATHINFO_EXTENSION));

        if (!in_array($file2_ext, $allowed_ext)) {
            throw new Exception('File 2 format tidak didukung');
        }

        if ($file2['error'] !== UPLOAD_ERR_OK) {
            throw new Exception('Upload file 2 gagal');
        }

        $file2_path = $upload_dir . 'file2_' . $timestamp . '.' . $file2_ext;

        if (!move_uploaded_file($file2['tmp_name'], $file2_path)) {
            throw new Exception('Gagal menyimpan file 2');
        }
    }

    $output_file = $output_dir . 'stock_clean_' . $timestamp . '.xlsx';

    // Build command dengan escapeshellarg untuk handle spasi di path
    if ($mode === 'merge') {
        $command = escapeshellarg($python_path) . ' ' .
            escapeshellarg($python_script) . ' ' .
            escapeshellarg($file1_path) . ' ' .
            escapeshellarg($file2_path) . ' ' .
            escapeshellarg($output_file) . ' merge ' .
            escapeshellarg($month_count);
    } else {
        $command = escapeshellarg($python_path) . ' ' .
            escapeshellarg($python_script) . ' ' .
            escapeshellarg($file1_path) . ' ' .
            escapeshellarg($output_file) . ' single ' .
            escapeshellarg($month_count);
    }

    // Log command untuk debugging
    $debug_file = __DIR__ . '/debug.log';
    file_put_contents(
        $debug_file,
        date('Y-m-d H:i:s') . "\n" .
            "Command: $command\n\n",
        FILE_APPEND
    );

    // Execute
    exec($command . ' 2>&1', $output, $return_code);

    // Log output
    file_put_contents(
        $debug_file,
        "Return code: $return_code\n" .
            "Output:\n" . implode("\n", $output) . "\n" .
            str_repeat("=", 70) . "\n\n",
        FILE_APPEND
    );

    if ($return_code !== 0) {
        $error_details = implode("\n", $output);

        if (
            strpos($error_details, 'ModuleNotFoundError') !== false ||
            strpos($error_details, 'No module named') !== false
        ) {
            throw new Exception('Module Python tidak ditemukan. Install: pip install pandas openpyxl xlrd');
        }

        throw new Exception('Proses cleaning gagal. Cek file debug.log untuk detail. Error: ' . substr($error_details, 0, 300));
    }

    if (!file_exists($output_file)) {
        throw new Exception('File hasil tidak ditemukan. Cek debug.log');
    }

    $file_size = filesize($output_file);
    if ($file_size === 0) {
        throw new Exception('File hasil kosong (0 bytes)');
    }

    $stats_html = '<ul class="list-disc list-inside space-y-1">';
    $found_stats = false;

    foreach ($output as $line) {
        if (
            stripos($line, 'Total record:') !== false ||
            stripos($line, 'Produk unik:') !== false ||
            stripos($line, 'Warehouse') !== false ||
            stripos($line, 'Baris bersih:') !== false
        ) {
            $stats_html .= '<li>' . htmlspecialchars($line) . '</li>';
            $found_stats = true;
        }
    }

    if (!$found_stats) {
        $stats_html .= '<li>File berhasil diproses!</li>';
    }

    $stats_html .= '<li>Ukuran file: ' . number_format($file_size / 1024, 2) . ' KB</li>';
    $stats_html .= '</ul>';

    echo json_encode([
        'success' => true,
        'message' => 'Data berhasil dibersihkan!',
        'stats' => $stats_html,
        'download_url' => 'outputs/' . basename($output_file)
    ]);

    // @unlink($file1_path);
    // if ($file2_path && file_exists($file2_path)) {
    //     @unlink($file2_path);
    // }
} catch (Exception $e) {
    echo json_encode([
        'success' => false,
        'message' => $e->getMessage()
    ]);

    $error_log = __DIR__ . '/error.log';
    file_put_contents(
        $error_log,
        date('Y-m-d H:i:s') . ' - ' . $e->getMessage() . "\n",
        FILE_APPEND
    );
}

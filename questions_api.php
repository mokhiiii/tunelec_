<?php
// Simple API for managing questions in questions.csv and template.xlsx
$csvFile = __DIR__ . '/questions.csv';
$templatePath = __DIR__ . '/template.xlsx';
$questionRows = [
    5, 8, 10, 11, 13, 14, 16, 17, 19, 20,
    21, 22, 23, 25, 26, 28, 29, 30, 32, 33,
    34, 35, 37, 38, 39
];

header('Content-Type: application/json');

function normalizeQuestions($inputQuestions)
{
    $normalized = [];

    foreach ($inputQuestions as $q) {
        if (is_array($q) && isset($q['question'])) {
            $text = trim((string)$q['question']);
        } else {
            $text = trim((string)$q);
        }

        if ($text !== '') {
            $normalized[] = ['question' => $text];
        }
    }

    return $normalized;
}

function updateTemplateQuestions($templatePath, $questions, $questionRows)
{
    if (!file_exists($templatePath)) {
        return 'Template file not found: template.xlsx';
    }

    try {
        require_once __DIR__ . '/vendor/autoload.php';

        $spreadsheet = \PhpOffice\PhpSpreadsheet\IOFactory::load($templatePath);
        $sheet = $spreadsheet->getActiveSheet();

        $detectedRows = [];
        $highestRow = (int)$sheet->getHighestRow();
        for ($r = 1; $r <= $highestRow; $r++) {
            $colA = trim((string)$sheet->getCell("A{$r}")->getValue());
            $colB = trim((string)$sheet->getCell("B{$r}")->getValue());

            if ($colB !== '' && preg_match('/\d/', $colA)) {
                $detectedRows[] = $r;
            }
        }

        $rowsToUse = count($detectedRows) > 0 ? $detectedRows : $questionRows;

        $max = min(count($questions), count($rowsToUse));
        for ($i = 0; $i < $max; $i++) {
            $row = $rowsToUse[$i];
            $sheet->setCellValue("B{$row}", $questions[$i]['question']);
        }

        for ($i = $max; $i < count($rowsToUse); $i++) {
            $row = $rowsToUse[$i];
            $sheet->setCellValue("B{$row}", '');
        }

        $tmpFile = tempnam(sys_get_temp_dir(), 'template_') . '.xlsx';
        $writer = \PhpOffice\PhpSpreadsheet\IOFactory::createWriter($spreadsheet, 'Xlsx');
        $writer->setPreCalculateFormulas(false);
        $writer->save($tmpFile);
    } catch (Throwable $e) {
        return 'Template update failed: ' . $e->getMessage();
    }

    if (file_exists($templatePath)) {
        @unlink($templatePath);
    }

    if (!@rename($tmpFile, $templatePath)) {
        if (!@copy($tmpFile, $templatePath)) {
            @unlink($tmpFile);
            return 'Unable to write template.xlsx';
        }
        @unlink($tmpFile);
    }

    return null;
}

switch ($_SERVER['REQUEST_METHOD']) {
    case 'GET':
        // Return all questions as JSON
        $questions = [];
        if (file_exists($csvFile)) {
            $f = fopen($csvFile, 'r');
            while (($row = fgetcsv($f)) !== false) {
                // row[0] = question, row[1] = row (line)
                if (isset($row[0])) {
                    $questions[] = [
                        'question' => $row[0],
                        'row' => isset($row[1]) ? $row[1] : ''
                    ];
                }
            }
            fclose($f);
        }
        // Return as array of objects for frontend compatibility
        $questionsObj = array_map(function($q, $i) { return ['id' => $i+1, 'question' => $q['question'], 'row' => $q['row']]; }, $questions, array_keys($questions));
        echo json_encode(['success' => true, 'questions' => $questionsObj]);
        break;
    case 'POST':
        // Add or update questions (replace all)
        $input = json_decode(file_get_contents('php://input'), true);
        if (!isset($input['questions']) || !is_array($input['questions'])) {
            http_response_code(400);
            echo json_encode(['success' => false, 'error' => 'Invalid input']);
            exit;
        }

        $questions = normalizeQuestions($input['questions']);
        if (count($questions) === 0) {
            http_response_code(400);
            echo json_encode(['success' => false, 'error' => 'No valid questions provided']);
            exit;
        }

        $templateError = updateTemplateQuestions($templatePath, $questions, $questionRows);
        if ($templateError !== null) {
            http_response_code(500);
            echo json_encode(['success' => false, 'error' => $templateError]);
            exit;
        }

        $f = fopen($csvFile, 'w');
        foreach ($questions as $q) {
            $text = $q['question'];
            if ($text !== '') {
                fputcsv($f, [$text, '']);
            }
        }
        fclose($f);

        echo json_encode(['success' => true]);
        break;
    default:
        http_response_code(405);
        echo json_encode(['success' => false, 'error' => 'Method not allowed']);
        break;
}

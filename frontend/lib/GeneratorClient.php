<?php
/**
 * The PHP<->Python integration boundary (see docs/architecture.md section
 * 5) -- the main security-sensitive file in the system. Calls the local
 * Python HTTP service over loopback with a shared-secret header, using
 * cURL. Never build this as a shell command -- there is no subprocess
 * involved at all in this design, only an HTTP call.
 */

final class GeneratorClient
{
    /**
     * Posts the answers (already validated) to the Python service and
     * returns ['ok' => true, 'docx' => <binary string>] on success, or
     * ['ok' => false, 'status' => int, 'error' => string] on failure.
     *
     * @param array<string, mixed> $answers
     * @return array<string, mixed>
     */
    public static function generate(array $answers): array
    {
        if (!defined('BYLAWS_SERVICE_URL') || !defined('BYLAWS_SHARED_SECRET')) {
            return ['ok' => false, 'status' => 500, 'error' => 'שירות היצירה אינו מוגדר (חסר config.php).'];
        }

        $body = json_encode($answers, JSON_UNESCAPED_UNICODE);
        if ($body === false) {
            return ['ok' => false, 'status' => 500, 'error' => 'שגיאה בקידוד הנתונים.'];
        }

        $ch = curl_init(BYLAWS_SERVICE_URL);
        curl_setopt_array($ch, [
            CURLOPT_POST => true,
            CURLOPT_POSTFIELDS => $body,
            CURLOPT_HTTPHEADER => [
                'Content-Type: application/json',
                'X-Bylaws-Secret: ' . BYLAWS_SHARED_SECRET,
            ],
            CURLOPT_RETURNTRANSFER => true,
            CURLOPT_TIMEOUT => defined('BYLAWS_REQUEST_TIMEOUT') ? BYLAWS_REQUEST_TIMEOUT : 30,
            // The service is loopback-only by design; still, never follow
            // redirects to an arbitrary Location on a call carrying a secret.
            CURLOPT_FOLLOWLOCATION => false,
        ]);
        $responseBody = curl_exec($ch);
        $httpStatus = curl_getinfo($ch, CURLINFO_HTTP_CODE);
        $curlError = curl_error($ch);
        curl_close($ch);

        if ($responseBody === false) {
            return ['ok' => false, 'status' => 502, 'error' => 'לא ניתן להתחבר לשירות היצירה: ' . $curlError];
        }
        if ($httpStatus !== 200) {
            $decoded = json_decode($responseBody, true);
            $detail = $decoded['error'] ?? ('HTTP ' . $httpStatus);
            $extra = !empty($decoded['details']) ? (' — ' . implode('; ', (array) $decoded['details'])) : '';
            return ['ok' => false, 'status' => $httpStatus, 'error' => 'שירות היצירה החזיר שגיאה: ' . $detail . $extra];
        }

        return ['ok' => true, 'docx' => $responseBody];
    }
}

<?php
/**
 * Copy this file to config.php (gitignored) and fill in real values.
 * config.php is loaded by frontend/lib/GeneratorClient.php.
 */

// Must exactly match BYLAWS_SHARED_SECRET on the Python service (backend/app.py).
// Generate a real random value for production, e.g.: bin2hex(random_bytes(32))
define('BYLAWS_SHARED_SECRET', 'change-me');

// The Python HTTP service's address. Must stay on loopback -- see docs/architecture.md.
define('BYLAWS_SERVICE_URL', 'http://127.0.0.1:8877/generate');

// Request timeout (seconds) for the call to the Python service.
define('BYLAWS_REQUEST_TIMEOUT', 30);

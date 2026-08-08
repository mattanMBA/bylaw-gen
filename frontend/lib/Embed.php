<?php
declare(strict_types=1);

/**
 * Framing policy for the wizard page.
 *
 * The wizard is meant to be embedded into an existing site with an <iframe>
 * (see docs/INTEGRATION.md). Two things have to be true for that to work,
 * and both are easy to get silently wrong:
 *
 * 1. No `X-Frame-Options: SAMEORIGIN`/`DENY` on the response. Plenty of
 *    shared hosts, control panels and security plugins add one globally, and
 *    the only symptom is a blank iframe on the host site with an error the
 *    site owner never sees. header_remove() undoes it for this page.
 * 2. A `Content-Security-Policy: frame-ancestors` naming the host site's
 *    origin(s). Sending this -- rather than sending no framing header at all
 *    -- is what stops arbitrary third-party sites from framing the wizard
 *    and passing it off as their own.
 *
 * Origins come from BYLAWS_ALLOWED_FRAME_ANCESTORS in config.php. An empty
 * list means "never framed", which is the correct default for a fresh
 * install: integration is an explicit, configured act.
 */
final class Embed
{
    /**
     * Allowed frame-ancestor origins from config, cleaned up.
     *
     * CR/LF are stripped even though this value is admin-supplied -- a
     * stray newline pasted into config.php would otherwise let the value
     * inject a second response header. Trailing slashes are trimmed so that
     * both 'https://example.com' and 'https://example.com/' work in config,
     * since CSP only matches the un-slashed form.
     *
     * @return string[]
     */
    public static function allowedAncestors(): array
    {
        if (!defined('BYLAWS_ALLOWED_FRAME_ANCESTORS')) {
            return [];
        }
        $configured = BYLAWS_ALLOWED_FRAME_ANCESTORS;
        if (!is_array($configured)) {
            return [];
        }

        $clean = [];
        foreach ($configured as $origin) {
            if (!is_string($origin)) {
                continue;
            }
            $origin = rtrim(trim(str_replace(["\r", "\n"], '', $origin)), '/');
            // Reject anything that isn't a bare http(s) origin -- notably
            // values with a path or a space, which would break the CSP
            // directive rather than widen it.
            if ($origin === '' || preg_match('#^https?://[^/\s;]+$#', $origin) !== 1) {
                continue;
            }
            $clean[] = $origin;
        }

        return array_values(array_unique($clean));
    }

    /**
     * Origins the page may postMessage to (auto-resize, scroll requests).
     *
     * Same list as allowedAncestors() minus wildcard hosts: `frame-ancestors`
     * accepts 'https://*.example.com', postMessage's targetOrigin does not.
     * A wizard framed by a wildcard-only origin still works, it just can't
     * auto-resize -- documented in docs/INTEGRATION.md.
     *
     * @return string[]
     */
    public static function messageTargets(): array
    {
        return array_values(array_filter(
            self::allowedAncestors(),
            static fn (string $origin): bool => strpos($origin, '*') === false
        ));
    }

    /**
     * Emit the framing headers. Call before any output.
     */
    public static function sendFramingHeaders(): void
    {
        header_remove('X-Frame-Options');

        // 'none' must stand alone in the directive -- browsers treat
        // "'none' <origin>" as malformed, so branch instead of concatenating.
        $ancestors = self::allowedAncestors();
        $directive = $ancestors === []
            ? "'none'"
            : "'self' " . implode(' ', $ancestors);
        header('Content-Security-Policy: frame-ancestors ' . $directive);
    }
}

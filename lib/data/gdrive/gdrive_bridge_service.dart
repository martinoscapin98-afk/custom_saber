import 'dart:convert';
import 'dart:typed_data';

import 'package:http/http.dart' as http;
import 'package:logging/logging.dart';
import 'package:saber/data/prefs.dart';

class GDriveResult {
  const new({
    required this.ok,
    this.message,
    this.error,
    this.fileId,
    this.webViewLink,
    this.folderUrl,
    this.rootFolderUrl,
    this.updated = false,
  });

  final bool ok;
  final String? message;
  final String? error;
  final String? fileId;
  final String? webViewLink;
  final String? folderUrl;
  final String? rootFolderUrl;
  final bool updated;
}

abstract class GDriveBridgeService {
  static final _log = Logger('GDriveBridgeService');

  /// Cached Google Drive webViewLink per Saber note filePath.
  static final Map<String, String> lastLinks = {};

  /// Cached root folder URL returned by ping or upload.
  static String? lastRootFolderUrl;

  static bool get isConfigured =>
      stows.gdriveBridgeUrl.value.trim().isNotEmpty &&
      stows.gdriveBridgeToken.value.trim().isNotEmpty;

  /// URL for the built-in two-pane browser gallery hosted by the Apps Script.
  static String? get browserGalleryUrl {
    if (!isConfigured) return null;
    final uri = Uri.tryParse(stows.gdriveBridgeUrl.value.trim());
    if (uri == null || !uri.hasScheme) return null;
    final rootFolder = stows.gdriveRootFolder.value.trim();
    return uri
        .replace(
          queryParameters: {
            'token': stows.gdriveBridgeToken.value.trim(),
            if (rootFolder.isNotEmpty) 'rootFolder': rootFolder,
          },
        )
        .toString();
  }

  static Future<void> ensurePrefsLoaded() => Future.wait([
    stows.gdriveBridgeUrl.waitUntilRead(),
    stows.gdriveBridgeToken.waitUntilRead(),
    stows.gdriveRootFolder.waitUntilRead(),
    stows.gdriveAutoUpload.waitUntilRead(),
  ]);

  static Future<GDriveResult> testConnection() async {
    await ensurePrefsLoaded();
    if (!isConfigured) {
      return const GDriveResult(
        ok: false,
        error: 'Please set both the Apps Script Web App URL and Secret Token.',
      );
    }

    final result = await _postJson({
      'action': 'ping',
      'token': stows.gdriveBridgeToken.value.trim(),
      'rootFolder': _effectiveRootFolder(),
    });
    if (result.ok && result.rootFolderUrl != null) {
      lastRootFolderUrl = result.rootFolderUrl;
    }
    return result;
  }

  static Future<GDriveResult> uploadPdf({
    required String noteFilePath,
    required Uint8List pdfBytes,
  }) async {
    await ensurePrefsLoaded();
    if (!isConfigured) {
      return const GDriveResult(
        ok: false,
        error: 'Google Drive bridge is not configured in Settings.',
      );
    }

    final (folderPath, fileName) = _splitNotePath(noteFilePath);
    final pdfFileName =
        fileName.toLowerCase().endsWith('.pdf') ? fileName : '$fileName.pdf';

    final result = await _postJson({
      'action': 'upload',
      'token': stows.gdriveBridgeToken.value.trim(),
      'rootFolder': _effectiveRootFolder(),
      'folderPath': folderPath,
      'fileName': pdfFileName,
      'mimeType': 'application/pdf',
      'dataBase64': base64Encode(pdfBytes),
    });

    if (result.ok) {
      if (result.webViewLink != null) {
        lastLinks[noteFilePath] = result.webViewLink!;
      }
      if (result.rootFolderUrl != null) {
        lastRootFolderUrl = result.rootFolderUrl;
      }
    }
    return result;
  }

  static String _effectiveRootFolder() {
    final v = stows.gdriveRootFolder.value.trim();
    return v.isEmpty ? 'Saber Notes' : v;
  }

  static (String folderPath, String fileName) _splitNotePath(String rawPath) {
    final cleaned = rawPath.replaceAll('\\', '/').trim();
    final parts = cleaned.split('/').where((p) => p.isNotEmpty).toList();
    if (parts.isEmpty) return ('', 'Untitled');
    final fileName = parts.removeLast();
    return (parts.join('/'), fileName);
  }

  /// Sends a JSON POST to Google Apps Script and manually follows the
  /// 302 -> GET redirect that Google Apps Script uses for doPost responses.
  static Future<GDriveResult> _postJson(Map<String, dynamic> payload) async {
    final rawUrl = stows.gdriveBridgeUrl.value.trim();
    final uri = Uri.tryParse(rawUrl);
    if (uri == null || !uri.hasScheme) {
      return const GDriveResult(
        ok: false,
        error: 'Invalid Web App URL. Make sure it starts with https://',
      );
    }

    final client = http.Client();
    try {
      final request = http.Request('POST', uri)
        ..followRedirects = false
        ..headers['Content-Type'] = 'application/json; charset=utf-8'
        ..body = jsonEncode(payload);

      final streamed = await client
          .send(request)
          .timeout(const Duration(seconds: 60));
      var response = await http.Response.fromStream(streamed);

      var currentUri = uri;
      var redirects = 0;
      while (const {301, 302, 303, 307, 308}.contains(response.statusCode) &&
          redirects < 5) {
        final location = response.headers['location'];
        if (location == null || location.isEmpty) break;
        final nextUri = currentUri.resolve(location);
        currentUri = nextUri;
        response = await client
            .get(nextUri)
            .timeout(const Duration(seconds: 60));
        redirects++;
      }

      if (response.statusCode < 200 || response.statusCode >= 300) {
        return GDriveResult(
          ok: false,
          error: 'HTTP ${response.statusCode}: ${response.reasonPhrase ?? 'Upload failed'}',
        );
      }

      final dynamic decoded;
      try {
        decoded = jsonDecode(response.body);
      } catch (_) {
        _log.warning('Non-JSON response from Apps Script: ${response.body.length} bytes');
        return const GDriveResult(
          ok: false,
          error:
              'Unexpected response from Apps Script. Make sure deployment is set to "Who has access: Anyone".',
        );
      }

      if (decoded is! Map<String, dynamic>) {
        return const GDriveResult(ok: false, error: 'Malformed JSON response.');
      }

      final ok = decoded['ok'] == true;
      return GDriveResult(
        ok: ok,
        message: decoded['message'] as String?,
        error: decoded['error'] as String?,
        fileId: decoded['fileId'] as String?,
        webViewLink: decoded['webViewLink'] as String?,
        folderUrl: decoded['folderUrl'] as String?,
        rootFolderUrl: decoded['rootFolderUrl'] as String?,
        updated: decoded['updated'] == true,
      );
    } catch (e, st) {
      _log.warning('Google Drive bridge request failed: $e', e, st);
      return GDriveResult(ok: false, error: e.toString());
    } finally {
      client.close();
    }
  }
}

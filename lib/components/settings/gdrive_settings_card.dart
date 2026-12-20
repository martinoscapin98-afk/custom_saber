import 'package:cupertino_ui/cupertino_ui.dart';
import 'package:flutter_hooks/flutter_hooks.dart';
import 'package:material_ui/material_ui.dart';
import 'package:saber/components/theming/adaptive_alert_dialog.dart';
import 'package:saber/components/theming/adaptive_icon.dart';
import 'package:saber/data/gdrive/gdrive_bridge_service.dart';
import 'package:saber/data/prefs.dart';
import 'package:url_launcher/url_launcher.dart';

class const GDriveSettingsCard({super.key}) extends HookWidget {
  @override
  Widget build(BuildContext context) {
    final url = useValueListenable(stows.gdriveBridgeUrl);
    final token = useValueListenable(stows.gdriveBridgeToken);
    final rootFolder = useValueListenable(stows.gdriveRootFolder);
    final autoUpload = useValueListenable(stows.gdriveAutoUpload);
    final testing = useState(false);

    final configured = url.trim().isNotEmpty && token.trim().isNotEmpty;
    final colorScheme = ColorScheme.of(context);

    return Card(
      margin: const EdgeInsets.symmetric(horizontal: 12, vertical: 6),
      child: Padding(
        padding: const EdgeInsets.symmetric(vertical: 6),
        child: Column(
          mainAxisSize: MainAxisSize.min,
          children: [
            ListTile(
              leading: CircleAvatar(
                backgroundColor: configured
                    ? colorScheme.primaryContainer
                    : colorScheme.surfaceContainerHighest,
                child: AdaptiveIcon(
                  icon: configured ? Icons.cloud_done : Icons.add_to_drive,
                  cupertinoIcon: configured
                      ? CupertinoIcons.cloud_upload_fill
                      : CupertinoIcons.cloud,
                ),
              ),
              title: const Text('Google Drive (Apps Script)'),
              subtitle: Text(
                configured
                    ? 'Folder: ${rootFolder.trim().isEmpty ? 'Saber Notes' : rootFolder.trim()}'
                    : 'Tap to connect your Apps Script bridge',
              ),
              trailing: const Icon(Icons.edit),
              onTap: () => _showConfigDialog(context),
            ),
            if (configured) ...[
              SwitchListTile.adaptive(
                secondary: const Icon(Icons.sync),
                title: const Text('Auto-upload PDF on save'),
                subtitle: const Text(
                  'Automatically sync notes to Google Drive like OneNote',
                ),
                value: autoUpload,
                onChanged: (value) {
                  stows.gdriveAutoUpload.value = value;
                },
              ),
              Padding(
                padding: const EdgeInsets.fromLTRB(16, 4, 16, 8),
                child: Wrap(
                  spacing: 8,
                  runSpacing: 8,
                  children: [
                    FilledButton.tonalIcon(
                      onPressed: testing.value
                          ? null
                          : () async {
                              testing.value = true;
                              final GDriveResult res;
                              try {
                                res =
                                    await GDriveBridgeService.testConnection();
                              } finally {
                                if (context.mounted) testing.value = false;
                              }
                              if (!context.mounted) return;
                              ScaffoldMessenger.of(context).showSnackBar(
                                SnackBar(
                                  content: Text(
                                    res.ok
                                        ? (res.message ??
                                            'Connected to Google Drive!')
                                        : 'Failed: ${res.error ?? 'Unknown error'}',
                                  ),
                                ),
                              );
                            },
                      icon: testing.value
                          ? const SizedBox(
                              width: 16,
                              height: 16,
                              child: CircularProgressIndicator(strokeWidth: 2),
                            )
                          : const Icon(Icons.wifi_tethering),
                      label: const Text('Test Connection'),
                    ),
                    OutlinedButton.icon(
                      onPressed: () async {
                        final galleryUrl =
                            GDriveBridgeService.browserGalleryUrl;
                        if (galleryUrl == null) return;
                        await launchUrl(
                          Uri.parse(galleryUrl),
                          mode: LaunchMode.externalApplication,
                        );
                      },
                      icon: const Icon(Icons.open_in_browser),
                      label: const Text('Open Web Viewer'),
                    ),
                  ],
                ),
              ),
            ],
          ],
        ),
      ),
    );
  }

  Future<void> _showConfigDialog(BuildContext context) async {
    final urlController = TextEditingController(
      text: stows.gdriveBridgeUrl.value,
    );
    final tokenController = TextEditingController(
      text: stows.gdriveBridgeToken.value,
    );
    final folderController = TextEditingController(
      text: stows.gdriveRootFolder.value.isEmpty
          ? 'Saber Notes'
          : stows.gdriveRootFolder.value,
    );
    var obscureToken = true;

    await showDialog<void>(
      context: context,
      builder: (context) => StatefulBuilder(
        builder: (context, setState) => AdaptiveAlertDialog(
          title: const Text('Google Drive Bridge'),
          content: SingleChildScrollView(
            child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                const Text(
                  'Paste the Web App URL and Secret Token from your Google Apps Script deployment.',
                ),
                const SizedBox(height: 12),
                TextField(
                  controller: urlController,
                  decoration: const InputDecoration(
                    labelText: 'Apps Script Web App URL',
                    hintText: 'https://script.google.com/macros/s/.../exec',
                    border: OutlineInputBorder(),
                  ),
                  keyboardType: TextInputType.url,
                ),
                const SizedBox(height: 12),
                TextField(
                  controller: tokenController,
                  obscureText: obscureToken,
                  decoration: InputDecoration(
                    labelText: 'Secret Token',
                    border: const OutlineInputBorder(),
                    suffixIcon: IconButton(
                      icon: Icon(
                        obscureToken ? Icons.visibility : Icons.visibility_off,
                      ),
                      onPressed: () =>
                          setState(() => obscureToken = !obscureToken),
                    ),
                  ),
                ),
                const SizedBox(height: 12),
                TextField(
                  controller: folderController,
                  decoration: const InputDecoration(
                    labelText: 'Google Drive Root Folder',
                    hintText: 'Saber Notes',
                    border: OutlineInputBorder(),
                  ),
                ),
              ],
            ),
          ),
          actions: [
            CupertinoDialogAction(
              onPressed: () => Navigator.of(context).pop(),
              child: Text(MaterialLocalizations.of(context).cancelButtonLabel),
            ),
            CupertinoDialogAction(
              isDefaultAction: true,
              onPressed: () {
                stows.gdriveBridgeUrl.value = urlController.text.trim();
                stows.gdriveBridgeToken.value = tokenController.text.trim();
                final folder = folderController.text.trim();
                stows.gdriveRootFolder.value =
                    folder.isEmpty ? 'Saber Notes' : folder;
                Navigator.of(context).pop();
              },
              child: Text(MaterialLocalizations.of(context).okButtonLabel),
            ),
          ],
        ),
      ),
    );

    urlController.dispose();
    tokenController.dispose();
    folderController.dispose();
  }
}

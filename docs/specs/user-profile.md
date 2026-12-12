# User profile paths

The composed GUI, CLI and Machine entry points resolve their profile once before loading configuration or templates. The resulting immutable paths also identify the GUI instance. Reloading configuration, worker threads and later environment changes cannot select another profile within that process. Restart to change a profile.

## Selection

| Selection | User configuration | Template data and state | Default log directory |
|---|---|---|---|
| `DOCWEN_DATA_DIR=<root>` | `<root>/configs` | `<root>` | `<root>/logs` |
| Extracted frozen archive | `<executable-dir>/data/configs` | `<executable-dir>/data` | `<executable-dir>/data/logs` |
| Windows package identity, including MSIX | Platform user-data directory plus `configs` | Platform user-data directory | Platform user-data directory plus `logs` |
| Source or installed Python execution | Platform user-config directory plus `configs` | Platform user-data directory | Platform user-log directory |

Platform directories use the application name `docwen` without an author component. An unknown Windows package-identity probe uses the protected-installation behavior. It never authorizes writing beside an executable. Package resources, including base configuration and built-in templates, remain read-only.

`DOCWEN_CONFIG_DIR` selects the exact user-configuration directory independently of the other components. `DOCWEN_LOG_DIR` selects a log root and writes under its `logs` child. A truthy `DOCWEN_LOG_TO_TEMP` selects the system temporary directory's `docwen/logs`, unless `DOCWEN_LOG_DIR` is also supplied. These two logging overrides disable the GUI directory controls; selecting a whole profile does not. Without a logging environment override, saved custom or temporary logging preferences still apply.

Whitespace-only environment values are absent. Relative profile selections are expanded against the startup working directory and canonicalized once. A GUI launched by Machine receives the startup environment with explicit profile paths made absolute, even if its working directory differs. Consumers preserve the relevant platform home and profile-directory variables, the explicit DocWen profile selectors, and temporary-directory preferences within a bounded environment. They resolve relative selectors before changing the child working directory.

GUI instance identity includes both the canonical data and configuration directories. Separate configurations over the same template data use separate GUI instances. Log preferences do not create another instance. A package upgrade keeps its user-data identity; a copied archive uses the copy's own data unless an explicit environment selection overrides it.

Windows single-instance ownership uses a process-owned named pipe in the same user scope as GUI control. Changing `TEMP`, `TMP` or `TMPDIR` cannot create another owner for the same profile. Normal shutdown closes the ownership handle after control has stopped; process termination releases it without deleting a lock file.

## Copying or importing existing data

Close processes that use the source and destination profiles. For an archive, copy the application's `data` directory together with the executable directory. To import a current profile into a new location, create a new empty directory and copy `configs/`, `templates/` and `template-state.json` into it. Select that directory with `DOCWEN_DATA_DIR` before starting DocWen or its consumer. Logs are optional and are not needed to preserve settings.

If source execution used separate platform configuration and data directories, copy the explicitly chosen user-configuration directory to the new root's `configs/` and the templates and state from the chosen data directory. Existing independent directory overrides remain explicit; selecting DATA does not cancel CONFIG or LOG. Absolute custom output/log paths inside copied settings retain their saved meaning and are not rewritten.

Template files and `template-state.json` must be copied together to preserve canonical template IDs, order, default and disabled state. User TOML overrides retain their rules. Copying preserves the original files. On startup DocWen upgrades supported preferences in the selected copy. It never searches for another profile or merges installations. For selective changes, use template import and the proofreading rule editor's existing previewed import.

## Upgrading a previous release

Close DocWen, including any plugin sessions. Keep a private copy of the old application and its complete profile before starting the new release. Use a separate empty destination for a trial upgrade. Check the selected directories, permissions, template list and a sample conversion before switching permanently.

| Previous release | Where to look and what to copy |
|---|---|
| 0.12 and later | Use the selection table above. Keep the same package identity for an MSIX upgrade. For a different archive location, copy the profile as described above. |
| 0.9 through 0.11 | Copy the platform user-config directory’s `docwen/configs` or the exact `DOCWEN_CONFIG_DIR` override. Even a frozen archive used that location. From 0.11 also copy `templates/` and `template-state.json` together from the platform DocWen user-data directory or `DOCWEN_DATA_DIR`. For earlier templates, import custom files individually. |
| 0.7 and 0.8 | Preserve the installation’s `configs/` and templates. Packaged values and local edits shared files. Compare with a clean copy of that same release and transfer only confirmed choices into a new profile. Selecting an old installation containing `gui_config.toml` or `conversion_config.toml` as the writable configuration directory stops loading. |

For 0.7 and 0.8, reselect language, window mode, output and logging in Settings. Import personal templates and select the defaults again. Copy custom entries from `proofread_typos.toml`’s `[typos]` and `proofread_sensitive.toml`’s `[sensitive_words]` into the respective `[entries]` tables of `proofread/typos.toml` and `proofread/sensitive_words.toml` in the new, empty configuration directory. Keep each list with its key. Compare symbol rules individually in the proofreading editor. Transfer `conversion_config.toml`’s `md_to_docx.list_separator` to `template_fill.toml`’s `list_separator` and `conversion_defaults.toml`’s `image.ocr_language` to `ocr.toml`’s `language`. Check the new copy before opening it. Leave the original installation intact for rollback.

For sparse overrides from 0.9 onwards, absent preferences follow current defaults. An explicit destination value wins over an older key, including an empty separator. These changes apply to the user layer alone.

| Saved preference | Upgrade behavior |
|---|---|
| `image.ocr_language` and `conversion.md_to_docx.list_separator` | Move to `ocr.language` and `template_fill.list_separator`. |
| Document, layout and image `to_md_enable_optimization` and `to_md_optimization_type` | Use one `to_md_optimization` choice. Disabled or missing switch means `none`. Enabled without an ID selects the historical default, `gongwen` for documents or `invoice_cn` for layout and images. Unavailable IDs stay dormant. |
| GUI locale, font and DPI | Keep the previous supported locale as output language if unset. Map extra-large font presets to large. Retire window-only DPI controls because they never scaled all content. |
| Heading renderer | Preserve the old effective text rendering when the template text switch was enabled or absent. Save a version marker so a later explicit native choice survives. |

Retired field processor modules and custom heading cleanup patterns have no automatic replacement. Keep their originals. If obsolete cleanup rules block a migration, close DocWen and move only `numbering/cleanup.toml` out of the trial copy, then review heading cleanup settings after restarting. For damaged inputs or newer versions, repair a separate copy or use the version that wrote the files. Avoid editing files during startup.

## Failure behavior

Resolving a profile does not create directories or modify the environment. An existing file where a required profile directory belongs stops startup, reports the selected path and leaves it unchanged. Unreadable configuration or template state does not cause selection of a different directory. Unwritable settings/template operations report failure at their selected component and do not fall back to another profile.

If the selected file-log directory cannot be opened, file logging remains unavailable and the error is reported through console logging and runtime logging state. DocWen does not silently create a second log directory. The logging page displays an active file only when one exists, reports the failure, and does not invent a home-directory fallback.

## Recovering migrated preferences

DocWen validates all planned preference changes together with runtime overrides before saving a migration. A private `before-preferences-v1-*` directory under the selected configuration directory holds the affected original files. A matching `.toml.absent` marker records a previously missing file. Only directories with a `complete` marker contain a full set. The transaction journal handles interrupted writes on the next launch. Copies can contain private settings. Keep them with the profile.

Close external editors before upgrading. During migration DocWen records the staged file identity and digest before each replacement. If recovery finds an unexpected edit, it keeps the conflicting file and journal and stops. With DocWen closed, copy the entire profile to a separate location, including the journal and edited files. Restore the affected originals from the matching complete recovery set (move aside files marked absent), then restart and reapply your saved edits to the migrated preferences. Keep the backup until you verify the settings.

To roll back, let any interrupted transaction finish recovery, exit all DocWen processes and back up the entire current profile, including edits made since the upgrade. Select the verified recovery set for that upgrade. Restore its TOML files to their original names and move aside only those live files listed as previously absent. Leave unrelated files alone. Start the previous version with the same profile selection and verify the restored preferences. Retain both generations until verified.

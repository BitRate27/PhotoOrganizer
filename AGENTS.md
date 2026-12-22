# AGENTS.md

Guidance for AI coding agents working in this repository.

## What this is

PhotoOrganizer is a single-window Windows Forms app for quickly cropping, straightening and re-saving photos. The user opens a photo (normally by opening the file with the app, which passes its path as the first argument), frames it under a fixed-aspect overlay, and saves the framed area as a JPEG to a chosen storage folder.

- C# / .NET Framework 4.7.2, WinForms, GDI+ (`System.Drawing`). Windows only.
- Old-style (non-SDK) `.csproj` with `packages.config`.
- Dependencies: Magick.NET (HEIC/HEIF decoding), Newtonsoft.Json (settings, geocoding response).

## Build and run

Use Visual Studio 2022 or its MSBuild. **`dotnet build` does not work** with this project (it fails in `GenerateResource`).

```powershell
$msbuild = & "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe" -latest -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' | Select-Object -First 1
& $msbuild PhotoOrganizer.sln /restore /p:RestorePackagesConfig=true /v:minimal /p:Configuration=Debug
```

```powershell
.\bin\Debug\PhotoOrganizer.exe "C:\path\to\photo.jpg"
```

- `packages/` is not in Git. The command above downloads the packages (over 100 MB the first time); Visual Studio does it automatically on build. Build the `.sln`, not the `.csproj`, so they land in the right folder.
- The app is single-instance. If a copy is already running, a new launch hands its file to that copy and exits, so **close the running app before testing a new build** (it also locks the exe).
- There are no automated tests, linter or CI. A clean build is the only automated check; verify behavior by hand (see the checklist below).

## Layout

| Path | Purpose |
| --- | --- |
| `Program.cs` | `Program.Main` and the single-instance check |
| `PhotoViewerForm.cs` | The main window: all its fields, constructor, status line, settings load/save, bring to front, Google Photos watcher on/off |
| `PhotoViewerForm.Layout.cs` | `InitializeComponent()`: builds the window |
| `PhotoViewerForm.Menu.cs` | Menu bar, `SetAspect`, `SetSaveResolution`, Open and Folder dialogs |
| `PhotoViewerForm.Opening.cs` | `OpenFile` (including HEIC), `LoadPhoto`, EXIF orientation and metadata capture |
| `PhotoViewerForm.Editing.cs` | Edit menu commands: rotate, flip, show all, fill, justify, reset |
| `PhotoViewerForm.View.cs` | `updatePictureBoxImage`, `ReplaceCanvas`, resize, and painting of the crop frame and grid |
| `PhotoViewerForm.Mouse.cs` | Wheel zoom, left-drag pan, right-drag level |
| `PhotoViewerForm.Saving.cs` | Save, Save as, JPEG encoding with metadata |
| `PhotoViewerForm.Location.cs` | Photo info line, GPS reading, address lookup, typed-in coordinates |
| `ImageGeometry.cs` | Zoom, crop and output size calculations, canvas drawing, `ZoomImage` |
| `JpegFile.cs` | Names and writes saved photos |
| `FileExistsDialog.cs` | Asks whether to overwrite or save a copy |
| `SingleInstance.cs` | Named pipe that passes a photo to the running copy |
| `PhotoViewerForm.Enhance.cs` | Enhance menu, arrow-key modes, undo and reset |
| `Enhancements.cs` | Enhancement values and the color matrix that applies them |
| `UserSettings.cs` | Data class for `settings.json` |
| `GooglePhotosWatcher.cs` | Detects photos downloaded from Google Photos (see below) |
| `apiKey.cs` | Google Geocoding API key constant (see below) |
| `Properties/` | Generated Visual Studio files; effectively unused |
| `packages/` | Downloaded NuGet packages, ignored by Git; do not edit, search or commit |

`PhotoViewerForm` is one `partial` class spread over the `PhotoViewerForm.*.cs` files. Keep its fields in `PhotoViewerForm.cs`, and put code that doesn't need the window in its own class.

The `.csproj` lists every source file by hand, so **add a `<Compile>` entry for each new `.cs` file** (with `<DependentUpon>PhotoViewerForm.cs</DependentUpon>` for parts of the form).

The UI is built by hand in `InitializeComponent()`. There is no `.Designer.cs`, so don't use the WinForms designer on it. `BuildMenu()` creates the File/Edit/Enhance/View menu bar; each command calls its own method (`SavePhoto`, `RotateClockwise`, and so on). The code's namespace is `PhotoFileViewer`, although the project and assembly are named `PhotoOrganizer`.

## API key: do not commit

The committed `apiKey.cs` contains only the placeholder `YOUR_KEY_HERE`. A developer's copy may contain a real key, hidden from `git status` with `assume-unchanged`. The `.gitignore` entry does **not** protect it, because the file is tracked.

- Never print, log or commit the value, and don't run `git add -f apiKey.cs` or `--no-assume-unchanged`.
- After a fresh clone, run this before adding a real key:

```powershell
git update-index --assume-unchanged apiKey.cs
```

Without a valid key the app still works; it just doesn't show an address.

## How the imaging works

Three coordinate spaces matter; most bugs here come from mixing them up.

1. **`originalImage`**: the decoded photo, with EXIF orientation 3/6/8 already applied.
2. **`fullImage`**: a black square canvas, 3x the photo's longest side (capped at 16000 px), with the photo, including any fine rotation, drawn in the center. The margin gives room to pan and rotate.
3. **`pictureBox`**: the screen view, showing a region of `fullImage`.

State linking them:

- `fullImageClipCenter`: the `fullImage` point at the center of the view.
- `zoomFactor`: `fullImage` pixels per screen pixel, so **larger means zoomed out**.
- `overlayRectangle`: the crop frame, in `pictureBox` coordinates.
- `enhancements`: brightness, contrast, saturation, warmth and tint, applied only while the photo is drawn onto `fullImage`. `originalImage` keeps its own colors. Change them through `SetEnhancements`. Opening a photo keeps the values and draws the new photo with them, but clears the undo history.
- `enhancementMode`: the enhancement that the Up and Down arrows change, or null. Clicking an Enhance item toggles it, and only one is on at a time. It stays on when another photo is opened. `ProcessCmdKey` collects key presses and a timer applies them, so a slow redraw doesn't build up a backlog.
- `rotationAngle`: the fine rotation drawn into `fullImage`. Justify relies on it, so anything that rebuilds or flips the canvas must keep it correct.

Key methods:

- `updatePictureBoxImage()` re-renders the view. After changing any of the state above, call it, then `pictureBox.Refresh()`. Pass `fastPreview: true` only from continuous input (dragging, wheel): it draws quickly at low quality, and `fullQualityTimer` redraws at full quality 200 ms after movement stops. Saving must always use full quality.
- `GetCropOnFullImage()` maps the crop frame to `fullImage`. Saving, Justify and the quality warning all use it.
- `GetZoomLimit(fill)` returns the fill (`true`) or fit (`false`) zoom.
- `UpdateOverlayRectangle()` sizes the crop frame. Call it when the ratio, window size or, for the Original ratio, the photo's shape changes.
- `ImageGeometry.FindEdgesInCrop()` finds photo edges inside the crop frame. Edit > Justify closes the gap when there is exactly one, and otherwise only shows a status message.
- `ImageGeometry.GetFixedResolutionRect()` holds the High/Low output sizes, and `GetResolutionRectForPhoto()` works them out for the Original ratio. The "Original" *save resolution* saves the crop at its native size; it is unrelated to the "Original" *ratio*.

A red crop frame means the crop has fewer pixels than the output, so saving would upscale it.

**Controls:** left-drag pans, right-drag draws a line to level the photo against, the wheel zooms at the cursor, and Ctrl+wheel zooms finely.

## Other behavior

- **HEIC:** Magick.NET is used only when the extension is `.heic`/`.heif` **and** the data is HEIF (`IsHeifData`), and it is told to decode only HEIC. Keep both limits: they stop disguised files reaching ImageMagick's other decoders. JPEG data named `.heic` (older versions saved these) opens through the normal GDI+ path.
- **Saving:** output is always JPEG, named after the source photo (`photo.heic` becomes `photo.jpg`). **Never overwrite an existing file unless the user has just agreed to it**, since it could be an original. If the file exists, Save shows `FileExistsDialog`: Overwrite, Save a copy (the default, adds ` (1)`, ` (2)` and so on) or Cancel. Save as relies on the Windows dialog's own question. `JpegFile.WriteToNewJpegFile` never overwrites; call `WriteOrReplaceFile` only after a yes. Both commands encode the photo and work out its name *before* showing a dialog, because a Google Photos download can replace the open photo meanwhile.
- **Metadata:** `originalPropertyItems` is copied to the saved JPEG, along with editor tags 42043 (software) and 42040 (Windows user name). Orientation is applied to the pixels, so it must not be carried over with its old value. `PropertyItem` has no public constructor, hence `FormatterServices.GetUninitializedObject`.
- **Location:** GPS coordinates are sent to Google's Geocoding API to get an address. If a photo has no GPS data, a text box accepts `lat,lon`, which is written to the EXIF data on save.
- **Google Photos:** while File > Google Photos is ticked, `GooglePhotosWatcher` watches the Windows Downloads folder and passes new photos to `OpenFile`. It accepts only files whose `Zone.Identifier` stream (written by the browser) names Google Photos' exact hosts; keep that check strict so other downloads never open. The tag can arrive after the file, hence the short polling. Google's Photos APIs were rejected because they strip GPS data.
- **Settings:** stored in `%APPDATA%\PhotoOrganizer\settings.json` (`UserSettings` class). They hold the storage folder, ratio, save resolution, window size, Google Photos toggle, and the enhancement values and mode, all restored at startup. Load and save errors are ignored. `SaveUserSettings` does nothing while settings are loading. An opened photo still picks its own ratio.
- **Single instance:** a `Global\PhotoFileViewerMutex` mutex plus the `PhotoFileViewerPipe` named pipe. The pipe listener runs on a background thread, so UI work must be marshalled with `Invoke`/`BeginInvoke`, as `OpenFile` and `UpdateStatus` do.

## Pitfalls when editing

- **Loading a photo:** `OpenFile` decodes the file, with a separate path for HEIC, and both paths call `LoadPhoto`. Put changes to loading in `LoadPhoto` so they apply to every format.
- **Building the canvas:** always use `ImageGeometry.CreateCanvas` or `CreateRotatedCanvas`, pass the current `enhancements`, and swap it in with `ReplaceCanvas`. To redraw without a second canvas, use `DrawPhoto` or `DrawRotatedPhoto`, as `SetEnhancements` does. With no enhancements the photo must be drawn by the plain `DrawImage` call, so saved files stay identical. The two draw with different quality settings on purpose; merging them could change saved photos. Keep `Format32bppPArgb`: fast previews are many times slower in other formats.
- **Adding an aspect ratio** means updating `AspectOptions`, `ImageGeometry.GetFixedResolutionRect` and the grid dimensions in `PictureBox_Paint`.
- **The Original ratio** follows the current photo, so it has no fixed number: use the helpers above instead of `ImageGeometry` directly. They use the photo's exact proportions, so that a fully framed photo saves with no trimmed or black edge. Opening a photo still picks 16:9 or 4:5.
- **Changing the ratio or save resolution** in code: call `SetAspect` or `SetSaveResolution`, never set the fields directly, so the menu ticks and crop frame stay in step.
- **Memory:** the app runs as a 32-bit process (`Prefer32Bit` default) and one canvas can take up to 1 GB. Rotating briefly holds two. Dispose replaced bitmaps and avoid extra full-size copies.
- **Empty `catch { }` blocks are common**, so failures can be silent. When something does nothing, check for a swallowed exception first. Report errors in new code with `UpdateStatus`.
- `ImageGeometry.ZoomImage` returns `null` when the source is empty or the aspect ratios differ (a coarse integer comparison).

## Known issues

Existing behavior, found by reading the code. Don't rely on it, and don't change it as a side effect of other work.

- Right-drag rotation replaces the previous angle instead of adding to it, and Rotate CW discards any fine rotation.
- Opening a photo with GPS data can block the UI for up to 2 seconds while waiting for geocoding.
- Mirrored EXIF orientations (2, 4, 5, 7) are not handled.

## Conventions

- Keep to C# 7.3, the default for .NET Framework 4.7.2: no nullable reference types, `using` declarations or switch expressions.
- Stay on .NET Framework and `packages.config` unless asked to migrate.
- The `.cs` files (except `apiKey.cs`) are UTF-8 with BOM and CRLF in the working tree; preserve that to avoid whole-file diffs.
- Keep changes focused; don't reformat unrelated code.
- Commit messages are short and imperative, e.g. `Add rotate clockwise`.
- Upgrading a package means updating `packages.config` and the versioned paths in `PhotoOrganizer.csproj`. Magick.NET gets frequent security fixes; `NU190x` build warnings mean an upgrade is due.

## Manual test checklist

Use **copies** of photos and a separate storage folder.

1. Open a landscape JPEG, a portrait phone JPEG and a HEIC file; each should appear upright and fill the frame.
2. Pan, zoom, right-drag to level, then use each item in the Edit menu. For Justify, drag one edge into the frame (it should snap to the frame), then two (it should only show a message).
3. Use each item in the Enhance menu, then undo and reset. Click an item itself to turn on its mode and use the Up and Down arrows; its check mark should move when you click another item. Open another photo: the values and mode should carry over. Crop, zoom and leveling should not move, and the saved photo should match the screen.
4. Change the ratio, save resolution and grid in the View menu, and resize the window.
5. Save, then check that the output matches the frame and has the expected dimensions and metadata. Save again and try each answer: Overwrite replaces the file, Save a copy adds a numbered one, and Cancel changes nothing. Saving into the photo's own folder should warn that it is the original. Try Save as with a new name and an existing one.
6. With the app open, then minimized, download a photo from Google Photos; it should open by itself. Other downloads should not.
7. With the app open, launch it with another file; the photo should open in the existing window.

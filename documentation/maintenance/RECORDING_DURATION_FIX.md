# AnchorCast v1.9.0 — recording duration correction

This correction applies to the clean v1.9.0 source project. The application version remains **1.9.0 — Unreleased**.

## What the Windows log showed

The supplied `npm test` log reported 875 tests: 853 passed, 3 failed and 19 skipped. All three failures were in `scripts/test-recording-trim.cjs`:

1. Inspecting an ordinary MP3 disagreed with the independently decoded duration.
2. Inspecting the recorder's pipe-written MP3 also disagreed with that duration.
3. A full six-second selection was rejected as beyond the original recording, instead of being recognized as an unchanged selection.

The original `recordingDuration()` decoded to a null output and treated FFmpeg's `out_time_us` progress as the exact recording length. Progress timestamps are not an authoritative count of decoded samples. The test decoder counted actual audio, so a shorter progress timestamp could trigger all three failures. The supplied log did not include the numerical Windows durations or FFmpeg version.

## Correction

- Decode to explicitly specified signed 16-bit PCM, at 44,100 Hz, mono.
- Count the binary bytes as they arrive and discard each chunk immediately. Duration is `decodedBytes / (44100 * 2)` seconds; the entire recording is never retained in memory.
- Disable text progress on stdout while stdout carries raw audio. Ordinary exports retain their existing progress reporting.
- Wait for successful decoder completion and verify the original file identity before caching. Cancellation, decoder errors, empty output and a partial final sample cannot produce a successful cached duration.
- Preserve the existing trim boundary checks and original-recording protections.
- Let the recorder and synthetic voiceover test suites discover the bundled FFmpeg on Windows and macOS, matching the existing branding and trimming tests.

No dependency upgrade or application-version bump is required. The dependency lockfile is unchanged.

## Apply the small patch

1. Close AnchorCast.
2. Extract `AnchorCast_v1.9.0_Recording_Duration_Fix.zip`.
3. Copy the **contents** of its `anchorcastapp` folder into your existing project folder and replace the matching files. In the supplied log, that folder is `C:\Coding\Java\Anchorcast\anchorcastapp`.
4. The patch includes the corrected source, tests, matching source verifiers/manifests and updated documentation. It does not contain `src/registration-service.json`, user recordings, model files or installed runtimes.
5. Run the commands below from the existing project root.

```powershell
Set-Location 'C:\Coding\Java\Anchorcast\anchorcastapp'
npm run test:audio
npm test
node scripts/verify-maintenance-fix.cjs --source-only
```

Use the small patch for an existing configured checkout. The refreshed complete project ZIP includes the same correction, together with the full clean source. When replacing a complete source tree, preserve your existing public `src/registration-service.json` and native build inputs as described in `GITHUB_UPDATE_GUIDE.md`.

After the tests pass on Windows, rebuild the installer variants you intend to distribute using the existing build commands. For example:

```powershell
npm run build:win:full
npm run build:win:light
```

The correction is also included in the shared macOS source. Build and verify the required macOS variants on the Mac using the existing ARM64/x64 commands.

## Verification

| Check | Result |
| --- | --- |
| Full Node suite (`npm test`) | 890 passed, 0 failed, 0 skipped on Linux |
| Audio suite (`npm run test:audio`) | 211 passed, 0 failed, 0 skipped; a subset of the full suite |
| Existing trimming tests | 57 passed, 0 failed, 0 skipped; included above |
| New duration regressions | 15 passed, 0 failed, 0 skipped; included above |
| Regression proof against original source | Five selected checks failed, including the supplied full-selection error mismatch |
| Source, presentation and bundled-PDF verifiers | Passed |
| Independent source review | Completed; no blocking issue found |

The verification environment used Node v24.22.3 and system FFmpeg 7.1.5. The new simulated-progress regressions explicitly exercise the defect even when the local FFmpeg build reports a correct duration. Native Windows/macOS installers were not built or executed in this environment. Run the tests on the intended build machine; a Linux pass is not a Windows installer certification.

Some platform-specific tests can still skip on Windows. In particular, the codec-metadata inspection test requires the separate `ffprobe` executable, which `ffmpeg-static` does not provide. That skip is separate from the three corrected trim failures. The application duration correction itself uses FFmpeg and does not require ffprobe.

For machine-readable counts, scope and provenance, see the root `COMPLETE_PROJECT_TEST_RESULTS.json`.

## Reference

FFmpeg documents `-progress` as periodic key/value progress output. Its pipe protocol documents stdout as `pipe:1`:

- https://ffmpeg.org/ffmpeg.html
- https://ffmpeg.org/ffmpeg-protocols.html#pipe

The implementation finding above is based on inspection of this project's source and the reproduced regression tests.

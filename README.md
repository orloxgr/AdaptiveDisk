# AdaptiveDisk

**Copy files from damaged disks FAST — skip bad sectors, map readable areas, and recover as much data as possible without wasting hours on unreadable regions.**

AdaptiveDisk is a Windows PowerShell recovery tool designed for failing HDDs and SSDs where normal file copying, Robocopy, or traditional sector-by-sector recovery can become painfully slow.

Instead of repeatedly hammering unreadable areas, AdaptiveDisk maps the disk, identifies problematic regions, skips them during normal copying, and focuses recovery effort only where it is useful.

The goal is simple:

> **Get the readable files off the damaged disk first. Fast.**

## Quick Start

### Run AdaptiveDisk

1. Download `AdaptiveDisk.ps1`.
2. Right-click `AdaptiveDisk.ps1`.
3. Select **Run with PowerShell**.
4. Accept the Windows **User Account Control (UAC)** prompt.

AdaptiveDisk automatically requests Administrator privileges when required.

The interactive recovery wizard will then open:

```text
[1] List and Select Disk
[2] Prepare / Update Disk Map
[3] Show Disk Map
[4] Copy Recoverable Files
[5] Show Lost / Bad Files
[6] Surgical Recovery
[7] Recover UNMAPPED via NTFS File ID
[8] Refine BAD Boundaries
[9] Verify Copied Files
[10] Status / Report
[11] Export HTML Report
[12] Final Recovery Summary
[13] Self-Test
[0] Exit
```

### Run from PowerShell

You can also start AdaptiveDisk manually:

```powershell
.\AdaptiveDisk.ps1
```

If the current PowerShell session is not running as Administrator, AdaptiveDisk will automatically relaunch itself with elevated privileges.

### Self-Test

To run the built-in self-test:

```powershell
.\AdaptiveDisk.ps1 SelfTest
```

---

## Why AdaptiveDisk?

A damaged disk often behaves like this:

```text
GOOD → GOOD → GOOD → BAD → timeout → retry → timeout → retry → ...
```

Traditional copy tools may spend minutes or even hours retrying a tiny unreadable area while terabytes of perfectly readable data are still waiting to be copied.

AdaptiveDisk takes a different approach:

```text
Map the disk
      ↓
Identify GOOD / BAD regions
      ↓
Map files to physical disk locations
      ↓
Copy readable files first
      ↓
Skip known BAD regions immediately
      ↓
Discover new BAD areas during copying
      ↓
Recover partial files separately when useful
```

Instead of treating the entire disk as one sequential stream, AdaptiveDisk tries to understand **where the readable data actually is**.

---

# Main Features

## Copy Files From Damaged Disks FAST

This is the primary purpose of AdaptiveDisk.

AdaptiveDisk combines:

- Disk mapping
- NTFS MFT enumeration
- Physical file extent mapping
- Known BAD-region avoidance
- Runtime BAD discovery
- Persistent recovery state

to avoid wasting time repeatedly reading parts of the disk that are already known to be problematic.

If a file lives entirely in readable regions:

```text
[ GOOD ][ GOOD ][ GOOD ]

        ↓

       COPY
```

it can be copied normally.

If a file intersects a known BAD region:

```text
[ GOOD ][ BAD ][ GOOD ]

        ↓

     SKIP BAD
```

AdaptiveDisk can skip it immediately during the normal copy phase instead of forcing Windows and the drive to struggle with known unreadable sectors.

The result is that the healthy majority of the disk can be copied much faster.

---

## GOOD-First Disk Mapping

AdaptiveDisk does **not** begin by performing a full sector-by-sector scan of the entire drive.

Instead, it uses progressive sampling to identify readable regions quickly.

Additional work is concentrated around failures.

Available scan levels:

| Mode | Approximate sampling |
|---|---:|
| Fast | ~0.86% |
| Balanced | ~1.72% |
| Thorough | ~3.44% |
| Deep | ~6.87% |
| Very Deep | ~13.74% |

This is deliberately different from a traditional full surface scan.

The map represents the disk according to the selected sampling resolution. It does **not** claim that every sector marked GOOD has individually been read.

The scanner is designed to answer the practical recovery question:

> Where can we copy data without spending forever fighting the damaged parts?

---

## Progressive BAD Region Discovery

When a failed location is encountered, AdaptiveDisk does not blindly crawl across the disk sector by sector.

It searches outward using progressively larger offsets until responsive storage is found again.

Conceptually:

```text
Failure at X

X ± 64 MiB
X ± 128 MiB
X ± 256 MiB
X ± 512 MiB
X ± 1 GiB
X ± 2 GiB
X ± 4 GiB
...
```

Once usable areas are found, AdaptiveDisk refines the BAD boundaries locally.

This allows the tool to exclude problematic regions without turning every failure into a massive sequential scan.

---

## Recovery-Gated Scanning

A failing disk may remain busy internally after a timeout.

Immediately probing another location can therefore produce a false timeout even when that second location is readable.

AdaptiveDisk handles this using a recovery gate.

After a serious timeout:

1. The failed request is cancelled.
2. AdaptiveDisk checks a previously known GOOD location.
3. If the known GOOD location also times out, the disk is considered busy.
4. No unrelated location is classified while the drive is still unresponsive.
5. Scanning continues only after the known GOOD anchor responds again.

This reduces false BAD classifications caused by a temporarily blocked drive.

---

# NTFS-Aware Recovery

## MFT-Based File Inventory

AdaptiveDisk can enumerate files directly through the NTFS Master File Table instead of relying only on recursive directory traversal.

This provides several advantages on damaged disks:

- Faster inventory
- Access to NTFS File IDs
- Better handling of partially damaged directory structures
- Physical extent discovery
- Ability to correlate files with BAD disk regions

AdaptiveDisk reconstructs file paths using NTFS file references and parent references.

---

## Physical File Extent Mapping

Knowing that a file exists is not enough.

AdaptiveDisk determines **where the file physically lives on disk**.

Using NTFS retrieval pointers, file logical offsets can be translated into physical disk locations.

That allows AdaptiveDisk to compare:

```text
FILE PHYSICAL EXTENTS

against

KNOWN BAD DISK RANGES
```

before reading the file.

Example:

```text
Disk:

0 GiB                                              4 TiB
|----------------------------------------------------|

GOOD GOOD GOOD | BAD | GOOD GOOD GOOD

                  ↑
             damaged area


File A extents:

        [===========]

Result: GOOD → COPY


File B extents:

               [===========]

Result: intersects BAD → SKIP
```

---

## Persistent Extent Cache

File extent information can be expensive to rediscover repeatedly.

AdaptiveDisk stores a persistent extent cache so subsequent recovery runs can reuse physical file mappings when the file metadata has not changed.

This is especially useful for multi-terabyte recovery jobs that may run across several sessions.

---

# Runtime BAD Discovery

A sparse disk scan cannot guarantee that every damaged sector has already been detected.

A small bad island may exist between two successful scan probes.

AdaptiveDisk therefore continues learning during the actual copy.

If a read unexpectedly fails inside an area previously considered GOOD:

```text
COPY
  ↓
Unexpected read timeout
  ↓
Recovery gate
  ↓
Raw physical confirmation
  ↓
Local BAD-region discovery
  ↓
Update disk map
  ↓
Skip other files touching that region
  ↓
Continue copying
```

The BAD map becomes more useful as real recovery progresses.

A runtime failure is **not automatically added to the map**.

AdaptiveDisk first attempts to confirm the problem using raw physical reads.

If the raw probes do not confirm a BAD region:

```text
MAP CHECK ... NO_RAW_BAD
```

the disk map is left unchanged.

---

# Normal Copy

The normal recovery copy preserves the original directory structure.

Example:

```text
Source:

E:\photos\2024\holiday\image.jpg
```

becomes:

```text
Destination:

F:\photos\2024\holiday\image.jpg
```

AdaptiveDisk does **not** place normally recovered files inside a special recovery directory.

The destination is intended to become a usable copy of the readable source filesystem.

---

## Existing Files

If a destination file already exists with matching expected metadata, AdaptiveDisk can skip it.

This makes repeated recovery runs practical.

A second run does not need to blindly copy everything again.

---

## Physical-Order Recovery

Where practical, AdaptiveDisk can use file extent information to organize copying with awareness of physical disk location.

Reducing unnecessary head movement can be particularly useful with damaged mechanical HDDs.

---

# Surgical Recovery

Files that intersect BAD regions are not necessarily completely lost.

A large video file, archive, image, or disk image may contain hundreds of megabytes or gigabytes of readable data around a relatively small damaged area.

AdaptiveDisk therefore provides a separate **Surgical Recovery** phase.

Surgical output is stored under:

```text
F:\ar\
```

while preserving the relative source path.

Example:

```text
E:\tv\series\episode.mkv
```

becomes:

```text
F:\ar\tv\series\episode.mkv
```

This prevents partial files from being confused with fully recovered files in the normal destination tree.

---

## Fast Surgical Recovery

**Fast** is the recommended surgical recovery mode.

Known BAD areas are not hammered again.

For a file like:

```text
[ GOOD ][ GOOD ][ BAD ][ GOOD ][ GOOD ]
```

AdaptiveDisk performs:

```text
[ COPY ][ COPY ][ ZERO ][ COPY ][ COPY ]
```

Readable portions are preserved.

Known unreadable areas are zero-filled.

This can recover useful portions of very large files without spending hours retrying a small damaged span.

---

## Unexpected Failure During Fast Recovery

Even accepted GOOD regions may contain previously undiscovered damage.

If Fast Surgical Recovery encounters an unexpected failure:

```text
Unexpected failure
      ↓
Recovery gate
      ↓
Confirm raw physical failure
      ↓
Use scan-style local escape
      ↓
Find BAD island boundaries
      ↓
Update JSON disk map
      ↓
Zero-fill the affected logical range
      ↓
Jump over the BAD region
      ↓
Continue recovery
```

Fast recovery therefore remains fast without blindly trusting a sparse scan forever.

---

## Edge Recovery

Edge mode performs limited attempts around the edges of known BAD spans.

The objective is to recover additional readable bytes near BAD boundaries without performing a full exhaustive scrape.

---

## Deep Recovery

Deep mode is intended for situations where maximum recovery matters more than time.

It may perform substantially more aggressive attempts around unreadable areas.

Deep recovery is intentionally separate from the normal fast workflow.

---

# Partial File Reports

When a file cannot be completely recovered, AdaptiveDisk can create a sidecar report:

```text
filename.ext.adaptive-recovery.txt
```

The report can contain information such as:

- Original file size
- Recovered bytes
- Unreadable bytes
- Recovery percentage
- Logical unreadable ranges
- Physical unreadable ranges

This makes it clear which recovered files are complete and which contain zero-filled damaged regions.

---

# Recover UNMAPPED Files

Filesystem damage can occasionally leave an NTFS file record accessible even when its pathname can no longer be opened normally.

AdaptiveDisk can attempt recovery using the NTFS File ID / MFT reference directly.

This bypasses some pathname-related filesystem corruption.

UNMAPPED recovery output is stored separately under the surgical recovery area.

---

# BAD Boundary Refinement

BAD ranges are deliberately conservative.

For example, an initial BAD map may contain:

```text
GOOD |----------- BAD -----------| GOOD
```

but the real unreadable portion may be smaller:

```text
GOOD |------ BAD ------| GOOD
```

AdaptiveDisk can refine existing BAD boundaries without performing another global scan.

A typical target accuracy is:

```text
1 MiB
```

Refining BAD boundaries can recover additional areas previously excluded by conservative mapping.

---

# Verification

AdaptiveDisk includes several verification options.

## Fast Verification

Checks expected destination files using lightweight metadata such as:

- File existence
- File size

Useful for quickly checking a large recovery.

---

## Full Verification

Performs source/destination hashing where readable source data permits it.

This is much slower but provides stronger verification.

---

## Destination-Only Manifest

AdaptiveDisk can generate a SHA-256 manifest from the recovered destination without rereading the damaged source.

This is useful for preserving integrity information after recovery is complete.

---

# Recovery State

AdaptiveDisk is designed around long-running recovery jobs.

Recovery may span hours or days and may be interrupted.

The tool persists state so completed work can be reused.

State can include:

- Disk map
- BAD ranges
- Runtime BAD discoveries
- File extent cache
- Surgical recovery results
- Copy reports
- Verification state
- Recovery generation
- Map revision

The objective is simple:

> Do not redo expensive work unless something relevant has actually changed.

---

# Map Revision and Recovery Generation

AdaptiveDisk distinguishes between different types of map changes.

## MapRevision

`MapRevision` changes whenever the physical BAD map changes materially.

For example:

```text
New BAD region discovered
→ MapRevision increases
```

---

## RecoveryGeneration

`RecoveryGeneration` changes only when previously excluded data may have become recoverable.

For example:

```text
BAD boundary refinement recovers GOOD space
→ RecoveryGeneration increases
```

This prevents a newly discovered BAD region from unnecessarily reopening thousands of already completed recovery jobs.

---

# Resume Logic

AdaptiveDisk tracks surgical results such as:

```text
FULL
PARTIAL
FAILED
```

Already completed files can be skipped on subsequent runs when the relevant map/recovery generation has not changed.

If a stronger recovery mode is selected later, previously failed or partial files may become eligible again.

---

# No-Op Detection

AdaptiveDisk tries to detect operations that have nothing useful to do.

Examples:

```text
Copy already complete
→ Nothing to do
```

```text
Fast Surgical Recovery already completed for current recovery generation
→ Nothing to do
```

```text
UNMAPPED recovery already attempted for all current candidates
→ Nothing to do
```

```text
BAD refinement already produced no improvement for current map revision
→ Nothing to do
```

This avoids spending minutes rebuilding inventories just to discover that no actual work remains.

---

# Adaptive ASCII Disk Map

AdaptiveDisk can display the current disk map directly in the terminal.

The map adapts to the console window dimensions.

Example:

```text
OOOOOOOOOOOOOOOOOOOO|OOOOOOOOOOOOOOOOOOOOOOOOOO
OOOOOO!OOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOO
OOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOO

O = GOOD
| = BAD discovered during scan
! = BAD discovered during recovery
? = unknown / not classified
```

This gives a quick visual representation of where damage is concentrated across the disk.

---

# Interactive Wizard

Start AdaptiveDisk without a command:

```powershell
.\AdaptiveDisk.ps1
```

The wizard provides access to the complete recovery workflow:

```text
[1] List and Select Disk
[2] Prepare / Update Disk Map
[3] Show Disk Map
[4] Copy Recoverable Files
[5] Show Lost / Bad Files
[6] Surgical Recovery
[7] Recover UNMAPPED via NTFS File ID
[8] Refine BAD Boundaries
[9] Verify Copied Files
[10] Status / Report
[11] Export HTML Report
[12] Final Recovery Summary
[13] Self-Test
[0] Exit
```

AdaptiveDisk displays the currently selected source disk and recommends the next useful operation.

Example:

```text
Selected:
Disk 1 | E: | WDC WD40EFRX-68WT0N0 | 3.64 TiB | HDD | SATA

Recommended:
Copy Recoverable Files

Reason:
The disk map is complete and readable files remain to be copied.
```

---

# Disk Selection

AdaptiveDisk displays physical disk information including:

- Disk number
- Drive letter
- Model
- Size
- Media type
- Bus type
- Serial
- Boot status
- System status

Example:

```text
Disk 0 | D: | WDC WD40EFRX-68WT0N0 | 3.64 TiB | HDD | SATA
Disk 1 | E: | WDC WD40EFRX-68WT0N0 | 3.64 TiB | HDD | SATA
Disk 2 | -  | KINGSTON SUV400S37480G | 447 GiB | SSD | SATA
Disk 3 | C: | KINGSTON SNV2S2000G | 1.82 TiB | NVMe/M.2 | NVMe
Disk 4 | F: | Intenso USB 3.0 device | 3.64 TiB | HDD | USB
```

This is especially important on recovery systems containing multiple similar disks.

---

# Typical Recovery Workflow

For a damaged source disk mounted as:

```text
E:\
```

and a healthy destination disk mounted as:

```text
F:\
```

a typical workflow is:

```text
1. List and select the damaged disk

2. Prepare / update the disk map

3. Copy recoverable files

4. Allow AdaptiveDisk to discover additional BAD regions
   during real file copying

5. Run Copy again if the map changed materially

6. Review Lost / BAD files

7. Run Fast Surgical Recovery

8. Attempt UNMAPPED recovery

9. Refine BAD boundaries if useful

10. Re-run recovery only if new GOOD space was recovered

11. Verify the destination

12. Export the final report
```

---

# Example Recovery Layout

Normal readable file:

```text
E:\Movies\Alien\Alien.mkv
```

is copied to:

```text
F:\Movies\Alien\Alien.mkv
```

A partially recoverable damaged file:

```text
E:\Movies\Hannibal\Hannibal.mkv
```

may be recovered separately as:

```text
F:\ar\Movies\Hannibal\Hannibal.mkv
```

with:

```text
F:\ar\Movies\Hannibal\Hannibal.mkv.adaptive-recovery.txt
```

describing any unreadable portions.

---

# Final Recovery Summary

AdaptiveDisk can summarize the final recovery state.

Example:

```text
AdaptiveDisk Recovery Complete / Final State

Map:
completed=True
BAD 3.06 GiB in 36 ranges

Normal-copy unrecovered:
BAD       1887 files / 51.55 GiB
UNMAPPED  5
UNRESOLVED 0

Surgical Recovery:
FULL       1
PARTIAL    32
FAILED     1854
PENDING    0

Recovered bytes:
49.02 GiB

Unreadable bytes:
2.53 GiB

Still without recovered output:
Surgical FAILED 1854
UNMAPPED          5
TOTAL          1859
```

This distinguishes files that were never processed from files where recovery was attempted but no useful output could be produced.

---

# HTML Reports

AdaptiveDisk can export an HTML recovery report containing the current recovery state and accounting information.

This provides a persistent final record without requiring the PowerShell console output to be preserved.

---

# Direct Commands

The interactive wizard is optional.

AdaptiveDisk can also be used directly from PowerShell.

## List disks

```powershell
.\AdaptiveDisk.ps1 List
```

## Scan / prepare disk map

```powershell
.\AdaptiveDisk.ps1 Scan -Map .\disk-map.json
```

## Show disk report

```powershell
.\AdaptiveDisk.ps1 Report -Map .\disk-map.json
```

## Copy recoverable files

```powershell
.\AdaptiveDisk.ps1 Copy -Map .\disk-map.json -Source E:\ -Destination F:\
```

## Show lost / bad files

```powershell
.\AdaptiveDisk.ps1 Lost -Map .\disk-map.json
```

## Surgical recovery

```powershell
.\AdaptiveDisk.ps1 RecoverBad -Map .\disk-map.json
```

## Self-test

```powershell
.\AdaptiveDisk.ps1 SelfTest
```

---

# Recovery Philosophy

AdaptiveDisk is built around a simple principle:

> **Do not spend most of the recovery time fighting the smallest unreadable part of the disk.**

Recover the easy data first.

Map failures.

Avoid known BAD regions.

Learn from real copy failures.

Keep moving.

Only perform aggressive recovery where the data is worth the additional time.

---

# What AdaptiveDisk Does Differently

Traditional approaches often start from the assumption:

> Read everything from beginning to end.

AdaptiveDisk starts from a different question:

> **Which files can I get off this disk right now without waiting on the broken parts?**

That leads to a different recovery workflow:

```text
Traditional:

Disk
 ↓
Sector 1
 ↓
Sector 2
 ↓
Sector 3
 ↓
BAD
 ↓
RETRY
 ↓
RETRY
 ↓
RETRY
 ↓
...
```

AdaptiveDisk:

```text
Disk
 ↓
Map readable areas
 ↓
Map files
 ↓
Copy readable files
 ↓
Skip known damage
 ↓
Learn from failures
 ↓
Recover difficult files separately
```

For a large disk with relatively localized damage, this can make the difference between recovering the useful data promptly and spending an enormous amount of time stalled on a comparatively tiny damaged region.

---

# Requirements

- Windows
- Windows PowerShell
- Administrator privileges
- NTFS source volume for MFT and physical extent functionality
- Separate healthy destination storage for recovered files

Raw disk access and NTFS control operations require elevated privileges.

---

# Important Recovery Principle

AdaptiveDisk is designed primarily to **read from the damaged source and write recovery metadata or recovered files elsewhere**.

The recovery workflow avoids destructive source operations.

When recovering important data from a failing disk, filesystem repair operations that modify the source should generally be considered only after the required data has been recovered.

---

# Current Capabilities

AdaptiveDisk currently includes:

- GOOD-first adaptive disk mapping
- Progressive scan depths
- Recovery-gated timeout handling
- BAD-region discovery
- Runtime BAD discovery
- Persistent JSON disk maps
- Map revisions
- Recovery generations
- NTFS MFT enumeration
- NTFS File-ID access
- Physical file extent mapping
- Persistent extent cache
- BAD-aware file copy
- Existing-file detection
- Physical-location-aware recovery
- Resume support
- Surgical file recovery
- Fast surgical recovery
- Edge recovery
- Deep recovery
- Partial-file sidecar reports
- UNMAPPED recovery
- BAD boundary refinement
- Fast verification
- Full verification
- Destination integrity manifests
- Lost/BAD reporting
- HTML reports
- Final recovery summaries
- Adaptive terminal disk visualization
- Recovery workflow recommendations
- No-op detection
- Self-test functionality
- Interactive wizard
- Direct command-line operation

---

# Project Status

AdaptiveDisk is under active development.

It was created around a practical recovery problem:

**How do you copy several terabytes from a damaged disk without letting a relatively small amount of unreadable storage make the entire recovery unbearably slow?**

AdaptiveDisk's answer is:

**Map it. Skip the broken parts. Copy the good files first. Recover the difficult files separately.**

---

## License

License information to be added.

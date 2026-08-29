# AdaptiveDisk

**Copy files from damaged disks FAST — skip bad sectors, map readable areas, and recover as much data as possible without wasting hours on unreadable regions.**

AdaptiveDisk is a Windows PowerShell recovery tool designed for failing HDDs and SSDs where normal file copying, Robocopy, CHKDSK, or traditional sector-by-sector recovery can become painfully slow.

Instead of repeatedly hammering unreadable areas, AdaptiveDisk builds a map of the disk, identifies problematic regions, skips them during normal copying, and focuses recovery effort only where it is useful.

## Why AdaptiveDisk?

A damaged disk often behaves like this:

```text
GOOD → GOOD → GOOD → BAD → timeout → retry → timeout → retry → ...

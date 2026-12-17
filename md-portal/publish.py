"""Puts a set of new files in place of old ones, so that either all of them change or none do.

A job writes its results into a staging folder inside the destination folder, so every move is a rename
on the same drive. publish() moves the old items into a backup folder beside them, moves the new ones in,
and deletes the backup. If a move fails, it puts everything back. If even that fails, it keeps the backup
and says where it is, because it may hold the only copy of the old files.

This module knows nothing about what the files are. The Word to Markdown tab uses it, and adding or
replacing a template can use it too.
"""
import os
import secrets
import shutil
import time
from pathlib import Path


class PublishError(Exception):
    """The new files could not be put in place. backup is the folder still holding the old ones, or None
    when they were put back."""

    def __init__(self, message, backup=None):
        super().__init__(message)
        self.backup = backup


def move(source, target):
    """One rename. A separate function, so tests can make it fail."""
    os.replace(source, target)


def remove(path):
    path = Path(path)
    if path.is_dir() and not path.is_symlink():
        shutil.rmtree(path)
    elif path.exists() or path.is_symlink():
        path.unlink()


def make_staging(folder, prefix):
    """A new, empty, uniquely named folder inside folder, starting with prefix."""
    while True:
        staging = Path(folder) / f'{prefix}{secrets.token_hex(6)}'
        try:
            staging.mkdir()
            return staging
        except FileExistsError:
            continue


def leftovers(folder, staging_prefix, backup_prefix):
    """Folders a crash left behind in folder: (staging folders, backup folders). Staging folders never hold
    the only copy of anything, so the caller can delete them. Backup folders might."""
    staging, backups = [], []
    try:
        entries = sorted(Path(folder).iterdir())
    except OSError:
        return staging, backups
    for entry in entries:
        if not entry.is_dir() or entry.is_symlink():
            continue
        if entry.name.startswith(staging_prefix):
            staging.append(entry)
        elif entry.name.startswith(backup_prefix):
            backups.append(entry)
    return staging, backups


def backup_name(prefix, label):
    return f"{prefix}{label}-{time.strftime('%Y%m%d-%H%M%S')}"


def publish(staging, folder, names, backup_prefix, label):
    """Replaces the items called names in folder with those in staging.

    Every name is an item of the set. One that exists in folder is replaced, or removed if staging has none
    by that name. One that exists only in staging is added. Nothing else in folder is touched.
    Raises PublishError if the set could not be put in place; folder is then as it was, unless
    PublishError.backup says where the old items are.
    """
    staging, folder = Path(staging), Path(folder)
    old = [name for name in names if (folder / name).exists() or (folder / name).is_symlink()]
    new = [name for name in names if (staging / name).exists()]
    backup = None
    saved, placed = [], []
    try:
        if old:
            backup = folder / backup_name(backup_prefix, label)
            while backup.exists():
                backup = backup.with_name(backup.name + '-' + secrets.token_hex(2))
            backup.mkdir()
            for name in old:
                move(folder / name, backup / name)
                saved.append(name)
        for name in new:
            move(staging / name, folder / name)
            placed.append(name)
    except OSError as error:
        reason = f'{error.strerror or error}' + (f': {error.filename}' if getattr(error, 'filename', None) else '')
        kept = roll_back(folder, backup, saved, placed)
        if kept:
            raise PublishError(f'The new files could not be put in place ({reason}), and the old ones could not '
                               f'all be put back. They are in {kept}.', kept) from error
        raise PublishError(f'The new files could not be put in place ({reason}). The old ones were left as '
                           'they were.') from error
    if backup:
        shutil.rmtree(backup, ignore_errors=True)


def roll_back(folder, backup, saved, placed):
    """Takes out what was placed and moves back what was saved. Returns the backup folder if it must be kept."""
    try:
        for name in placed:
            remove(folder / name)
        for name in saved:
            move(backup / name, folder / name)
    except OSError:
        return backup
    if backup:
        shutil.rmtree(backup, ignore_errors=True)
    return None

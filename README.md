# ISOEditor (1.1.0)

A small, **portable** editor for ISO images on Windows. It opens, changes and creates ISO images: their files
and folders, their boot setup (BIOS and UEFI), and their bytes. It also edits floppy images and reads CD images.

---

## Screenshots

### Files: the folders and files of an image, and what it boots with

![ISOEditor - the Files view](./screenshot1.png)

### Sectors: the bytes, and what they mean

![ISOEditor - the Sectors view](./screenshot2.png)

### Set up UEFI

![ISOEditor - the Set up UEFI window](./screenshot3.png)

---

## Features

- **Files and folders:** add, extract, rename and delete files and folders, with buttons or by dragging to and
  from Explorer. Change the label of the image. Undo and redo.
- **New images:** empty, or from a folder. Empty floppy images from 360 KB to 2.88 MB.
- **File systems:** ISO 9660, Joliet, Rock Ridge and UDF. Files over 4 GB work.
- **Floppy images:** the files in `.img` and `.ima` images with FAT12 or FAT16 are changed in the same way.
- **CD images:** opens BIN/CUE, CloneCD (IMG/CCD) and Nero (NRG) images and saves them as ISO.
- **Audio tracks:** exports the audio tracks of a CD image to MP3 or WAV.
- **Size:** shows how large the image will be, compared with a CD, a DVD and a Blu-ray disc.
- **Boot setup:** shows what the image starts with BIOS, with UEFI and from USB.
  - Copy the boot setup from another ISO image.
  - Use a boot image file, export the one in the image, or remove it.
  - Change the files inside a boot image.
  - Set up UEFI from an `.efi` file or a folder: ISOEditor makes the boot image.
  - The boot setup is kept when files are changed.
- **Sectors:** the image in hex and text, with an explanation of the structure under the cursor: volume
  descriptors, folder records, path tables, UDF descriptors, the boot catalog, MBR and GPT.
  - Go to a sector, or straight to a file's data. Find hex bytes or text.
  - Change bytes. Checksums, and numbers that are stored twice, are updated too; this can be turned off.
- **Portable:** No installation required, and no administrator rights. Preferences are saved in the Windows
  registry; no other changes are made to your PC.

---

## Usage

1. **Click Open...** and choose an image, or click **New...** for an empty image or one made from a folder.
2. **Change the files:** drag files from Explorer into the window, or use **Add...**, **New folder**, **Rename**
   and **Delete**. **Extract...** copies files out of the image; so does dragging them to Explorer. Right-click
   shows what can be done with a file.
3. **Change the boot setup** in the **Boot** panel, if you want to. **Edit the files in it...** opens a boot image;
   **Put it back** puts the changed one into the ISO.
4. **Click Save** or **Save as...** Nothing is written to the image before that.

To export the audio tracks of a CD image, click **Extract...** and choose **Audio tracks...**

To see or change the bytes, choose **Sectors** under **View**.

### Keys

```
Ctrl+N        New empty image    Ctrl+O          Open
Ctrl+S        Save               Ctrl+Z / Ctrl+Y Undo / Redo
F2            Rename             Del             Delete
Backspace     Folder above

In the Sectors view:
Ctrl+G        Go to              Ctrl+F          Find
F3 / Shift+F3 Next / previous    Esc             Stop a search
Ctrl+C        Copy               Ctrl+V          Paste over the bytes
```

---

## Saving

- The image is written to a new file next to the old one, read back and compared. Only then does it replace the
  old one. If saving fails or is cancelled, the old image stays as it was.
- This needs free space for a second copy of the image.
- If something in the image cannot be kept, ISOEditor says what before it saves, and you can cancel.
- Changed files and changed bytes are saved separately: save one before you start with the other.
- CD images are only read. Saving one makes a new ISO, which holds its files but no audio tracks.

---

## Notes

- Tested on Windows 10.
- MP3 uses the encoder in Windows. Windows 8.1 and 10 have it, Windows 7 does not: choose WAV there.
- ISOEditor does not write to USB sticks and does not burn discs.
- An image that has no partition for UEFI can be set up to start with UEFI from a disc, but not from a USB stick
  it was copied to byte by byte.
- Windows does not allow dragging from Explorer to a program that runs as administrator. Use **Add...** and
  **Extract...** then.
- Not supported: floppy images with FAT32, and disk images with partitions.
- Not explained in the Sectors view: Apple partition maps and HFS.

---

## Recent changes

(1.1.0):
- Edits the files in floppy images (FAT12 and FAT16), and makes new ones.
- Edits the files inside the boot image of an ISO.
- Reads BIN/CUE, CloneCD and NRG images, and saves them as ISO.
- Exports audio tracks to MP3 and WAV.
- Fixed: Backspace did nothing in the Label box.

(1.0.0):
- First release.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)

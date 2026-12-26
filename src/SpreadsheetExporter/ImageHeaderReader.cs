using System;
using System.Buffers.Binary;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Reads the format and pixel size of an image from its file structure without decoding the pixels.
/// </summary>
internal static class ImageHeaderReader {
    private const int PngSignatureLength = 8;

    private static ReadOnlySpan<byte> PngSignature => [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];

    internal static bool TryRead(
        ReadOnlySpan<byte> content, out CellImageFormat format, out int width, out int height
    ) {
        if (content.StartsWith(PngSignature)) {
            format = CellImageFormat.Png;
            return TryReadPng(content, out width, out height);
        }

        format = CellImageFormat.Jpeg;
        return TryReadJpeg(content, out width, out height);
    }

    private static bool TryReadPng(ReadOnlySpan<byte> content, out int width, out int height) {
        width = 0;
        height = 0;

        // 每個 chunk 依序為 4 位元組長度、4 位元組型別、資料與 4 位元組 CRC
        int position = PngSignatureLength;
        bool isFirst = true;
        bool hasImageData = false;
        while (content.Length - position >= 12) {
            uint length = BinaryPrimitives.ReadUInt32BigEndian(content[position..]);
            if (length > (uint)(content.Length - position - 12)) {
                return false;
            }

            ReadOnlySpan<byte> type = content.Slice(position + 4, 4);
            if (isFirst) {
                if (length != 13 || !type.SequenceEqual("IHDR"u8)) {
                    return false;
                }

                uint rawWidth = BinaryPrimitives.ReadUInt32BigEndian(content[(position + 8)..]);
                uint rawHeight = BinaryPrimitives.ReadUInt32BigEndian(content[(position + 12)..]);
                if (rawWidth is 0 or > int.MaxValue || rawHeight is 0 or > int.MaxValue) {
                    return false;
                }

                width = (int)rawWidth;
                height = (int)rawHeight;
                isFirst = false;
            } else if (type.SequenceEqual("IDAT"u8)) {
                hasImageData |= length > 0;
            } else if (type.SequenceEqual("IEND"u8)) {
                return hasImageData;
            }

            position += 12 + (int)length;
        }

        return false;
    }

    private static bool TryReadJpeg(ReadOnlySpan<byte> content, out int width, out int height) {
        width = 0;
        height = 0;
        if (content.Length < 2 || content[0] != 0xFF || content[1] != 0xD8) {
            return false;
        }

        int position = 2;
        int frameComponents = 0;
        while (content.Length - position >= 4) {
            byte marker = content[position + 1];

            // 標記前可以有任意個 FF 填充位元組。SOF 之前仍不接受，因為 ClosedXML 讀取尺寸時不處理填充位元組
            if (frameComponents > 0 && content[position] == 0xFF && marker == 0xFF) {
                position++;
                continue;
            }

            if (content[position] != 0xFF || !HasSupportedSegment(marker)) {
                return false;
            }

            // 段落長度包含長度欄位本身，不含標記
            int length = BinaryPrimitives.ReadUInt16BigEndian(content[(position + 2)..]);
            if (length < 2 || length > content.Length - position - 2) {
                return false;
            }

            if (marker is 0xC0 or 0xC1 or 0xC2) {
                // 固定欄位 8 位元組，之後每個色彩元件 3 位元組
                if (frameComponents > 0 || length < 8) {
                    return false;
                }

                frameComponents = content[position + 9];
                if (frameComponents == 0 || length != 8 + (3 * frameComponents)) {
                    return false;
                }

                height = BinaryPrimitives.ReadUInt16BigEndian(content[(position + 5)..]);
                width = BinaryPrimitives.ReadUInt16BigEndian(content[(position + 7)..]);
                if (width == 0 || height == 0) {
                    return false;
                }
            } else if (marker == 0xDA) {
                // 固定欄位 6 位元組，之後每個色彩元件 2 位元組
                if (length < 6) {
                    return false;
                }

                // 沒有先遇到 SOF 時 frameComponents 為 0，任何元件數都不成立
                int scanComponents = content[position + 4];
                if (scanComponents == 0 || scanComponents > frameComponents || length != 6 + (2 * scanComponents)) {
                    return false;
                }

                // SOS 段之後就是影像資料，不再往下走訪。資料中的 FF 後面接 00，接其他值表示已經是下一個標記
                ReadOnlySpan<byte> imageData = content[(position + 2 + length)..];
                return !imageData.IsEmpty && (imageData[0] != 0xFF || (imageData.Length > 1 && imageData[1] == 0x00));
            }

            position += 2 + length;
        }

        return false;
    }

    private static bool HasSupportedSegment(byte marker) {
        // 排除填充位元組、不帶長度的標記（TEM、RSTn、SOI、EOI）與不支援的 SOF
        return marker is not (0x00 or 0x01 or 0xFF
            or >= 0xD0 and <= 0xD9
            or 0xC3 or >= 0xC5 and <= 0xC7
            or >= 0xC9 and <= 0xCB
            or >= 0xCD and <= 0xCF);
    }
}

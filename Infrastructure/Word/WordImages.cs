using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Word;

internal sealed record WordImageInfo(string Format, int PixelWidth, int PixelHeight);

/// <summary>
/// Image format detection and size math shared by both modes. Supported formats: PNG, JPEG,
/// GIF, BMP (headers parsed directly - no imaging dependency). Natural size assumes 96 DPI;
/// when only one dimension is given the other preserves the aspect ratio.
/// </summary>
internal static class WordImages
{
    public static WordImageInfo Detect(byte[] bytes)
    {
        if (bytes.Length >= 24 && bytes.AsSpan(0, 8).SequenceEqual(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }))
        {
            return new WordImageInfo("png", ReadBigEndian32(bytes, 16), ReadBigEndian32(bytes, 20));
        }
        if (bytes.Length >= 10 && bytes[0] == (byte)'G' && bytes[1] == (byte)'I' && bytes[2] == (byte)'F')
        {
            return new WordImageInfo("gif", bytes[6] | (bytes[7] << 8), bytes[8] | (bytes[9] << 8));
        }
        if (bytes.Length >= 26 && bytes[0] == (byte)'B' && bytes[1] == (byte)'M')
        {
            var width = BitConverter.ToInt32(bytes, 18);
            var height = Math.Abs(BitConverter.ToInt32(bytes, 22));
            return new WordImageInfo("bmp", width, height);
        }
        if (bytes.Length >= 4 && bytes[0] == 0xFF && bytes[1] == 0xD8)
        {
            var pos = 2;
            while (pos + 9 < bytes.Length)
            {
                if (bytes[pos] != 0xFF)
                {
                    pos++;
                    continue;
                }
                var marker = bytes[pos + 1];
                if (marker is 0x01 or 0xFF || marker is >= 0xD0 and <= 0xD8)
                {
                    pos += 2;
                    continue;
                }
                var length = (bytes[pos + 2] << 8) | bytes[pos + 3];
                // SOF0..SOF15 except DHT(C4), JPG(C8), DAC(CC): height/width at +5/+7.
                if (marker is >= 0xC0 and <= 0xCF && marker is not (0xC4 or 0xC8 or 0xCC))
                {
                    var height = (bytes[pos + 5] << 8) | bytes[pos + 6];
                    var width = (bytes[pos + 7] << 8) | bytes[pos + 8];
                    return new WordImageInfo("jpeg", width, height);
                }
                pos += 2 + length;
            }
        }
        throw OfficeMcpException.InvalidData("не удалось определить формат изображения: поддерживаются png, jpeg, gif, bmp.");
    }

    /// <summary>Target size in points: both given -> as-is; one -> aspect ratio; none -> pixels at 96 DPI.</summary>
    public static (double Width, double Height) TargetPoints(WordImageInfo image, double? width, double? height)
    {
        if (image.PixelWidth < 1 || image.PixelHeight < 1)
        {
            throw OfficeMcpException.InvalidData("изображение имеет нулевой размер.");
        }
        return (width, height) switch
        {
            ({ } w, { } h) => (w, h),
            ({ } w, null) => (w, w * image.PixelHeight / image.PixelWidth),
            (null, { } h) => (h * image.PixelWidth / image.PixelHeight, h),
            _ => (image.PixelWidth * 0.75, image.PixelHeight * 0.75),
        };
    }

    private static int ReadBigEndian32(byte[] bytes, int offset) =>
        (bytes[offset] << 24) | (bytes[offset + 1] << 16) | (bytes[offset + 2] << 8) | bytes[offset + 3];
}

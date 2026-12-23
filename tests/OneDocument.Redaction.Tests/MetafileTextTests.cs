using RecursiveAI.OneDocument.Redaction;

namespace RecursiveAI.OneDocument.Redaction.Tests;

// Damaged pictures: any bytes are read to a verdict without an exception.
public class MetafileTextTests
{
    [Fact]
    public void DamagedMetafilesGiveAVerdict()
    {
        var random = new Random(4419);
        byte[] emf = new byte[400];
        emf[0] = 1;
        emf[4] = 108;
        " EMF"u8.CopyTo(emf.AsSpan(40));
        byte[] wmf = new byte[400];
        wmf[0] = 1;
        wmf[2] = 9;
        ushort[] functions = [0x0521, 0x0A32, 0x062F, 0x0626, 0];
        uint[] types = [1, 14, 0x46, 0x53, 0x54, 0x6C];
        for (int i = 0; i < 100_000; i++)
        {
            bool enhanced = i % 2 == 0;
            byte[] bytes = (byte[])(enhanced ? emf : wmf).Clone();
            for (int at = enhanced ? 108 : 18; at + 48 <= bytes.Length;)
            {
                int size = random.Next(4, 24) * 4;
                size = Math.Min(size, bytes.Length - at);
                for (int k = 0; k < size; k++)
                {
                    bytes[at + k] = random.Next(3) == 0 ? (byte)random.Next(256) : (byte)random.Next(2);
                }

                if (enhanced)
                {
                    BitConverter.TryWriteBytes(bytes.AsSpan(at), types[random.Next(types.Length)]);
                    BitConverter.TryWriteBytes(bytes.AsSpan(at + 4), size);
                    if (random.Next(2) == 0 && size >= 16)
                    {
                        BitConverter.TryWriteBytes(bytes.AsSpan(at + 12), random.Next(2) == 0 ? 0x2B464D45u : 0x43494447u);
                    }
                }
                else
                {
                    BitConverter.TryWriteBytes(bytes.AsSpan(at), size / 2);
                    BitConverter.TryWriteBytes(bytes.AsSpan(at + 4), functions[random.Next(functions.Length)]);
                    if (random.Next(2) == 0 && size >= 16)
                    {
                        bytes[at + 6] = 15;
                        bytes[at + 7] = 0;
                        "WMFC"u8.CopyTo(bytes.AsSpan(at + 10));
                    }
                }

                at += size;
            }

            // Some are damaged anywhere, header included.
            if (random.Next(4) == 0)
            {
                bytes[random.Next(bytes.Length)] = (byte)random.Next(256);
                bytes = bytes[..random.Next(1, bytes.Length)];
            }

            _ = Pictures.Inspect(bytes, 1 << 20, []);
        }
    }
}

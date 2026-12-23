using RecursiveAI.OneDocument.Formats;

namespace RecursiveAI.OneDocument.Cli;

/// <summary>Checks on the file a command is about to write, made before anything is written.</summary>
internal static class OutputFile
{
    private const int MaxLinks = 40;

    /// <summary>
    /// Gets whether two paths lead to the same existing file: written relative or absolute, through symbolic links, or in another
    /// letter case where the file system ignores it.
    /// </summary>
    public static bool IsSameFile(string output, string input)
    {
        if (!File.Exists(output) || !File.Exists(input))
        {
            return false;
        }

        bool exact = true;
        string a = Resolve(Path.GetFullPath(output), ref exact);
        string b = Resolve(Path.GetFullPath(input), ref exact);

        // A name the directory does not list (a short 8.3 name, a directory that cannot be listed) may be another name of the
        // input, so then equal contents and times count as the same file.
        // Every name is now as its directory lists it; only a Windows drive letter can still differ in case.
        return string.Equals(a, b, OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal) || (!exact && SameContent(output, input));
    }

    /// <summary>Gets whether writing <paramref name="output"/> from <paramref name="input"/> keeps the input's format.</summary>
    public static bool KeepsFormat(string input, string output)
    {
        OfficeFormat named = OfficeFormats.FromExtension(input);

        // Markdown is never recognised from content, and some delimited text is not either; the name decides for those.
        OfficeFormat source = named == OfficeFormat.Markdown ? named : Office.Detect(input);
        if (source == OfficeFormat.Unknown)
        {
            source = named;
        }

        // ".xml" is shared by several formats; a model writes it as Flat OPC.
        return IsXml(output)
            ? source is OfficeFormat.FlatOpcDocument or OfficeFormat.FlatOpcWorkbook or OfficeFormat.FlatOpcPresentation
            : source == OfficeFormats.FromExtension(output);
    }

    /// <summary>Gets whether the extension of an output path says which format to write.</summary>
    public static bool NamesFormat(string output) => IsXml(output) || OfficeFormats.FromExtension(output) != OfficeFormat.Unknown;

    /// <summary>Gets whether the directory the output goes into exists.</summary>
    public static bool HasDirectory(string output) => Directory.Exists(Path.GetDirectoryName(Path.GetFullPath(output)) ?? ".");

    public static int UnknownExtension(TextWriter error, string output)
    {
        error.WriteLine($"error: the extension of '{output}' does not name an output format.");
        return 2;
    }

    public static int MissingDirectory(TextWriter error, string output)
    {
        error.WriteLine($"error: the directory of '{output}' does not exist.");
        return 1;
    }

    public static int WouldReplaceInput(TextWriter error, string output, string input)
    {
        error.WriteLine($"error: '{output}' is the input file '{input}', and writing it would replace it with something else. Name another output.");
        return 2;
    }

    private static bool IsXml(string path) => string.Equals(Path.GetExtension(path), ".xml", StringComparison.OrdinalIgnoreCase);

    // The path with every symbolic link followed and every name spelled as its directory lists it.
    private static string Resolve(string full, ref bool exact)
    {
        string current = Path.GetPathRoot(full) ?? string.Empty;
        var rest = new Stack<string>();
        Push(rest, full[current.Length..]);
        int links = 0;
        while (rest.TryPop(out string? part))
        {
            if (part == ".")
            {
                continue;
            }

            if (part == "..")
            {
                current = Path.GetDirectoryName(current) ?? current;
                continue;
            }

            string next = Path.Combine(current, OnDiskName(current, part, ref exact));
            if (new FileInfo(next).LinkTarget is { } target && ++links <= MaxLinks)
            {
                if (Path.IsPathRooted(target))
                {
                    current = Path.GetPathRoot(target) ?? current;
                    target = target[current.Length..];
                }

                Push(rest, target);
                continue;
            }

            current = next;
        }

        return current;
    }

    private static void Push(Stack<string> stack, string path)
    {
        string[] parts = path.Split([Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar], StringSplitOptions.RemoveEmptyEntries);
        for (int i = parts.Length - 1; i >= 0; i--)
        {
            stack.Push(parts[i]);
        }
    }

    private static string OnDiskName(string directory, string name, ref bool exact)
    {
        try
        {
            string? folded = null;
            foreach (string entry in Directory.EnumerateFileSystemEntries(directory))
            {
                string listed = Path.GetFileName(entry);
                if (string.Equals(listed, name, StringComparison.Ordinal))
                {
                    return name;
                }

                if (folded is null && string.Equals(listed.Normalize(), name.Normalize(), StringComparison.OrdinalIgnoreCase))
                {
                    folded = listed;
                }
            }

            // Not listed as written but it opens: the file system ignores the difference.
            if (folded is not null && Path.Exists(Path.Combine(directory, name)))
            {
                return folded;
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException)
        {
            // Fall through: the name stays as written.
        }

        exact = false;
        return name;
    }

    private static bool SameContent(string a, string b)
    {
        var x = new FileInfo(a);
        var y = new FileInfo(b);
        if (x.Length != y.Length || x.LastWriteTimeUtc != y.LastWriteTimeUtc)
        {
            return false;
        }

        using FileStream s = x.OpenRead();
        using FileStream t = y.OpenRead();
        Span<byte> left = new byte[65536];
        Span<byte> right = new byte[65536];
        int n;
        while ((n = s.ReadAtLeast(left, left.Length, throwOnEndOfStream: false)) > 0)
        {
            if (t.ReadAtLeast(right[..n], n, throwOnEndOfStream: false) != n || !left[..n].SequenceEqual(right[..n]))
            {
                return false;
            }
        }

        return true;
    }
}

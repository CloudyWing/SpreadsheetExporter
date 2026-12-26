using System;
using System.Runtime.CompilerServices;
using CloudyWing.SpreadsheetExporter.Util;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents the properties of a document, such as the title and author.
/// </summary>
/// <remarks>
/// A <see langword="null"/> or empty value is not written to the file.
/// </remarks>
public sealed class DocumentProperties {
    /// <summary>
    /// Gets or sets the title.
    /// </summary>
    /// <value>
    /// The title, or <see langword="null"/> if not specified.
    /// </value>
    /// <exception cref="ArgumentException">The value contains characters that XML 1.0 does not allow.</exception>
    public string? Title {
        get;
        set => field = Validate(value);
    }

    /// <summary>
    /// Gets or sets the author.
    /// </summary>
    /// <value>
    /// The author, or <see langword="null"/> if not specified.
    /// </value>
    /// <exception cref="ArgumentException">The value contains characters that XML 1.0 does not allow.</exception>
    public string? Author {
        get;
        set => field = Validate(value);
    }

    /// <summary>
    /// Gets or sets the company.
    /// </summary>
    /// <value>
    /// The company, or <see langword="null"/> if not specified.
    /// </value>
    /// <exception cref="ArgumentException">The value contains characters that XML 1.0 does not allow.</exception>
    public string? Company {
        get;
        set => field = Validate(value);
    }

    /// <summary>
    /// Gets or sets the subject.
    /// </summary>
    /// <value>
    /// The subject, or <see langword="null"/> if not specified.
    /// </value>
    /// <exception cref="ArgumentException">The value contains characters that XML 1.0 does not allow.</exception>
    public string? Subject {
        get;
        set => field = Validate(value);
    }

    internal bool IsEmpty => string.IsNullOrEmpty(Title)
        && string.IsNullOrEmpty(Author)
        && string.IsNullOrEmpty(Company)
        && string.IsNullOrEmpty(Subject);

    private static string? Validate(string? value, [CallerMemberName] string propertyName = "") {
        return value is not null && !XmlTextUtils.IsValid(value)
            ? throw new ArgumentException("The value contains characters that XML does not allow.", propertyName)
            : value;
    }
}

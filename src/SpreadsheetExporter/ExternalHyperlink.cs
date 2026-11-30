using System;
using System.Diagnostics.CodeAnalysis;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents a hyperlink to an external address. Only the <c>http</c>, <c>https</c> and <c>mailto</c> schemes are allowed.
/// </summary>
public sealed class ExternalHyperlink : CellHyperlink {
    private const string AllowedSchemes = "http, https, mailto";

    /// <summary>
    /// Initializes a new instance of the <see cref="ExternalHyperlink"/> class.
    /// </summary>
    /// <param name="url">The absolute address that uses the <c>http</c>, <c>https</c> or <c>mailto</c> scheme.</param>
    /// <param name="tooltip">The tooltip text, or <see langword="null"/> for no tooltip.</param>
    /// <exception cref="ArgumentNullException"><paramref name="url"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="url"/> is blank, contains control characters, is not an absolute address, uses a scheme other than
    /// <c>http</c>, <c>https</c> or <c>mailto</c>, or has no host or mail address.
    /// </exception>
    public ExternalHyperlink(string url, string? tooltip = null)
        : base(tooltip) {
        ArgumentNullException.ThrowIfNull(url);

        if (!TryParse(url, out Uri? uri, out string? error)) {
            throw new ArgumentException(error, nameof(url));
        }

        Url = url;
        Uri = uri;
    }

    /// <summary>
    /// Gets the address exactly as it was passed to the constructor.
    /// </summary>
    /// <value>
    /// The address string.
    /// </value>
    public string Url { get; }

    /// <summary>
    /// Gets the parsed absolute address.
    /// </summary>
    /// <value>
    /// The absolute <see cref="System.Uri"/>.
    /// </value>
    public Uri Uri { get; }

    internal static bool TryValidate(string? url, out string? error) {
        return TryParse(url, out _, out error);
    }

    private static bool TryParse(string? url, [NotNullWhen(true)] out Uri? uri, [NotNullWhen(false)] out string? error) {
        uri = null;

        if (url is null) {
            error = "The url cannot be null.";
            return false;
        }

        if (string.IsNullOrWhiteSpace(url)) {
            error = "The url cannot be empty or whitespace.";
            return false;
        }

        foreach (char c in url) {
            if (char.IsControl(c)) {
                error = "The url cannot contain control characters.";
                return false;
            }
        }

        if (!Uri.TryCreate(url, UriKind.Absolute, out Uri? result)) {
            error = $"The url '{url}' is not a valid absolute address. Allowed schemes: {AllowedSchemes}.";
            return false;
        }

        bool isHttp = result.Scheme == Uri.UriSchemeHttp || result.Scheme == Uri.UriSchemeHttps;
        bool isMailTo = result.Scheme == Uri.UriSchemeMailto;

        if (!isHttp && !isMailTo) {
            error = $"The url scheme '{result.Scheme}' is not allowed. Allowed schemes: {AllowedSchemes}.";
            return false;
        }

        if (isHttp && result.Host.Length == 0) {
            error = $"The url '{url}' does not specify a host.";
            return false;
        }

        if (isMailTo && result.AbsoluteUri.Length <= Uri.UriSchemeMailto.Length + 1) {
            error = $"The url '{url}' does not specify a mail address.";
            return false;
        }

        uri = result;
        error = null;
        return true;
    }
}

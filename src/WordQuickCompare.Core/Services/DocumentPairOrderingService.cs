namespace WordQuickCompare.Core.Services;

public readonly record struct OrderedDocumentPair(
    string OriginalPath,
    string RevisedPath,
    bool OrderedByModificationTime,
    bool WasSwapped);

public static class DocumentPairOrderingService
{
    public static OrderedDocumentPair OrderByLastWriteTime(string firstPath, string secondPath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(firstPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(secondPath);

        var firstFullPath = Path.GetFullPath(firstPath);
        var secondFullPath = Path.GetFullPath(secondPath);

        try
        {
            if (!File.Exists(firstFullPath) || !File.Exists(secondFullPath))
            {
                return new OrderedDocumentPair(firstFullPath, secondFullPath, false, false);
            }

            var firstModified = File.GetLastWriteTimeUtc(firstFullPath);
            var secondModified = File.GetLastWriteTimeUtc(secondFullPath);
            if (firstModified == secondModified)
            {
                return new OrderedDocumentPair(firstFullPath, secondFullPath, false, false);
            }

            return firstModified < secondModified
                ? new OrderedDocumentPair(firstFullPath, secondFullPath, true, false)
                : new OrderedDocumentPair(secondFullPath, firstFullPath, true, true);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return new OrderedDocumentPair(firstFullPath, secondFullPath, false, false);
        }
    }
}

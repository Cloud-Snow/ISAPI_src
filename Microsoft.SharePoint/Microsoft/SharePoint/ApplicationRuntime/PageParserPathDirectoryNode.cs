namespace Microsoft.SharePoint.ApplicationRuntime;

internal class PageParserPathDirectoryNode : DirectoryNode
{
	private PageParserPathDirectoryNode(StorageType storageType, string virtualPath)
		: base(storageType, virtualPath)
	{
	}

	internal static PageParserPathDirectoryNode CreateRootNode()
	{
		return new PageParserPathDirectoryNode(StorageType.Root, "/");
	}

	internal PageParserSettings GetPageParserSettings(string virtualPath)
	{
		return GetFileData(virtualPath) as PageParserSettings;
	}

	protected override DirectoryNode CreateChildDirectory(StorageType storageType, string directoryName)
	{
		return new PageParserPathDirectoryNode(storageType, directoryName);
	}

	protected override object MergeWildCardData(object currentWildCardData, object newWildCardData)
	{
		return PageParserSettings.MergeEntries(currentWildCardData as PageParserSettings, newWildCardData as PageParserSettings);
	}

	protected override object MergeFileData(object currentFileData, object newFileData)
	{
		return PageParserSettings.MergeEntries(currentFileData as PageParserSettings, newFileData as PageParserSettings);
	}
}

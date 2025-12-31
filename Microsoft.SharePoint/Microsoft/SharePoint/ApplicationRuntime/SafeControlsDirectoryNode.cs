namespace Microsoft.SharePoint.ApplicationRuntime;

internal class SafeControlsDirectoryNode : DirectoryNode
{
	private SafeControlsDirectoryNode(StorageType storageType, string virtualPath)
		: base(storageType, virtualPath)
	{
	}

	internal static SafeControlsDirectoryNode CreateRootNode()
	{
		return new SafeControlsDirectoryNode(StorageType.Root, "/");
	}

	internal bool IsSafeControl(bool isAppWeb, string virtualPath)
	{
		bool flag = false;
		if (GetFileData(virtualPath) is SafeControlConfigUserControlEntry safeControlConfigUserControlEntry)
		{
			flag = safeControlConfigUserControlEntry.IsSafe;
			if (flag && isAppWeb && !safeControlConfigUserControlEntry.SafeForAppWeb)
			{
				flag = false;
			}
		}
		return flag;
	}

	internal bool AllowRemoteDesigner(string virtualPath)
	{
		bool result = false;
		if (GetFileData(virtualPath) is SafeControlConfigUserControlEntry safeControlConfigUserControlEntry)
		{
			result = safeControlConfigUserControlEntry.AllowRemoteDesigner;
		}
		return result;
	}

	internal bool SafeAgainstScript(string virtualPath)
	{
		bool result = false;
		if (GetFileData(virtualPath) is SafeControlConfigUserControlEntry safeControlConfigUserControlEntry)
		{
			result = safeControlConfigUserControlEntry.SafeAgainstScript;
		}
		return result;
	}

	protected override DirectoryNode CreateChildDirectory(StorageType storageType, string directoryName)
	{
		return new SafeControlsDirectoryNode(storageType, directoryName);
	}

	protected override object MergeWildCardData(object currentWildCardData, object newWildCardData)
	{
		return SafeControlConfigUserControlEntry.MergeEntries(currentWildCardData as SafeControlConfigUserControlEntry, newWildCardData as SafeControlConfigUserControlEntry);
	}

	protected override object MergeFileData(object currentFileData, object newFileData)
	{
		return SafeControlConfigUserControlEntry.MergeEntries(currentFileData as SafeControlConfigUserControlEntry, newFileData as SafeControlConfigUserControlEntry);
	}
}

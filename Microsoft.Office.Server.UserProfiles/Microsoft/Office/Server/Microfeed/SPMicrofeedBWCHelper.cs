using System;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedBWCHelper
{
	public static string GetTargetIdentifierForItem(string storeIdentifier, Guid uniqueId, int postId)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier identifier = Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier.FromStoreIdentifier(storeIdentifier);
		return GetTargetIdentifierForItem(identifier, uniqueId, postId);
	}

	public static string GetTargetIdentifierForItem(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier identifier, Guid uniqueId, int postId)
	{
		identifier.UniqueId = uniqueId;
		identifier.PostId = postId;
		return identifier.ToString();
	}

	public static string GetStoreIdentifierForEntity(MicroBlogEntity mbEntity)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier sPMicrofeedStoreIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(mbEntity);
		return sPMicrofeedStoreIdentifier.ToString();
	}

	public static string GetStoreIdentifierForEntityAndPost(MicroBlogEntity mbEntity, Guid uniqueId, int postId)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier sPMicrofeedStoreIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(mbEntity, uniqueId, postId);
		return sPMicrofeedStoreIdentifier.ToString();
	}

	public static string GetStoreIdentifierForPostIdentifier(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier identifier)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier sPMicrofeedStoreIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(identifier);
		return sPMicrofeedStoreIdentifier.ToString();
	}

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier ParseTargetIdentifier(string targetIdentifier)
	{
		return Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier.FromStoreIdentifier(targetIdentifier);
	}
}

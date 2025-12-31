using System;
using System.Globalization;
using Microsoft.Office.Server.FeedCache;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedStoreIdentifier
{
	public const string Prefix = "SPMFSI:";

	public Uri AuthorityUri;

	public Uri WebUri;

	public Guid SiteId;

	public Guid WebId;

	public Guid UniqueId;

	public int PostId;

	public SPServiceContext ServiceContext => MBUtilities.GetContextForSite(SiteId, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No);

	public SPMicrofeedStoreIdentifier(Uri authorityUri, Uri webUri, Guid siteId, Guid webId, Guid uniqueId, int postId)
	{
		AuthorityUri = authorityUri;
		WebUri = webUri;
		SiteId = siteId;
		WebId = webId;
		UniqueId = uniqueId;
		PostId = postId;
	}

	public SPMicrofeedStoreIdentifier(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier postIdentifier)
		: this(postIdentifier.AuthorityUrl, null, postIdentifier.SiteId, postIdentifier.WebId, postIdentifier.PostUniqueId, postIdentifier.RootPostId)
	{
	}

	public SPMicrofeedStoreIdentifier(Uri authorityUri, Uri webUri, Guid siteId, Guid webId)
		: this(authorityUri, webUri, siteId, webId, Guid.Empty, -1)
	{
	}

	public SPMicrofeedStoreIdentifier(MicroBlogEntity entity)
		: this(entity.PersonalURI, entity.PersonalURI, entity.SiteID, entity.WebID)
	{
	}

	public SPMicrofeedStoreIdentifier(MicroBlogEntity entity, Guid uniqueId, int postId)
		: this(entity.PersonalURI, entity.PersonalURI, entity.SiteID, entity.WebID, uniqueId, postId)
	{
	}

	public SPMicrofeedStoreIdentifier(Microsoft.Office.Server.FeedCache.FeedCacheEntity entity)
		: this(new Uri(entity.ParentWebUrl), new Uri(entity.ParentWebUrl), entity.SiteID, entity.WebID)
	{
	}

	public static Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier FromStoreIdentifier(string storeIdentifier)
	{
		if (string.IsNullOrEmpty(storeIdentifier))
		{
			throw new ArgumentNullException("storeIdentifier");
		}
		if (storeIdentifier.StartsWith("SPMFSI:", StringComparison.Ordinal))
		{
			string[] array = storeIdentifier.Substring("SPMFSI:".Length).Split(new string[1] { ";#" }, 4, StringSplitOptions.None);
			return new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(null, null, new Guid(array[0]), new Guid(array[1]), string.IsNullOrEmpty(array[2]) ? Guid.Empty : new Guid(array[2]), string.IsNullOrEmpty(array[3]) ? (-1) : int.Parse(array[3], CultureInfo.InvariantCulture));
		}
		throw new FormatException();
	}

	public override string ToString()
	{
		object[] values = new object[4]
		{
			SiteId.ToString("N"),
			WebId.ToString("N"),
			(UniqueId == Guid.Empty) ? string.Empty : UniqueId.ToString("N"),
			(PostId == -1) ? string.Empty : PostId.ToString(CultureInfo.InvariantCulture)
		};
		return "SPMFSI:" + string.Join(";#", values);
	}
}

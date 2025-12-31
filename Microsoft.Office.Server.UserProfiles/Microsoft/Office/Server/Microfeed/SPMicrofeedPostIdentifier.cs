using System;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedPostIdentifier
{
	internal SPMicrofeedStatusCode Status;

	internal MicroBlogEntityType EntityType;

	internal string ThreadOwnerId;

	internal string ThreadOwnerSid;

	internal string Identifier;

	internal Guid SiteId;

	internal Guid WebId;

	internal Guid PartitionId;

	internal Guid EntityUniqueId;

	internal Guid PostUniqueId;

	internal int RootPostId;

	internal int PostId;

	internal Uri AuthorityUrl;

	internal bool IsRootPostIdentifier => PostId == RootPostId;

	internal static Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier FromString(string identifier, MicroBlogEntity currentUser, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = null;
		try
		{
			sPMicrofeedPostIdentifier = ((!Uri.TryCreate(identifier, UriKind.Absolute, out var result)) ? new Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier(identifier, currentUser, onFail) : FromListItemUrl(result, currentUser, onFail));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2402017u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Microfeed - SPMicrofeedPostIdentifier.FromString Exception caught [{0}]", ex.ToString());
		}
		if (sPMicrofeedPostIdentifier == null && onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
		{
			ULS.SendTraceTag(2402018u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - SPMicrofeedPostIdentifier.FromString Error: InvalidThreadId [{0}]", identifier);
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidThreadId);
		}
		return sPMicrofeedPostIdentifier;
	}

	internal static Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier FromListItemUrl(Uri listItemUrl, MicroBlogEntity currentUser, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = null;
		try
		{
			using Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper sPMicrofeedStoreContextWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
			SPWeb web = sPMicrofeedStoreContextWrapper.Store.WebCache.GetWeb(listItemUrl.AbsoluteUri, elevated: false);
			SPList listFromUrl = web.GetListFromUrl(listItemUrl.AbsoluteUri);
			if (listItemUrl.AbsoluteUri.Contains(listFromUrl.DefaultDisplayFormUrl))
			{
				string s = HttpUtility.ParseQueryString(listItemUrl.Query).Get("ID");
				if (int.TryParse(s, out var result))
				{
					SPListItem itemById = listFromUrl.GetItemById(result);
					sPMicrofeedPostIdentifier = FromListItem(itemById, currentUser, onFail);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2402019u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Microfeed - SPMicrofeedPostIdentifier.FromListItemUrl Exception caught [{0}]", ex.ToString());
		}
		if (sPMicrofeedPostIdentifier == null && onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
		{
			ULS.SendTraceTag(2402048u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - SPMicrofeedPostIdentifier.FromListItemUrl Error: InvalidThreadId [{0}]", listItemUrl.AbsoluteUri);
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidThreadId);
		}
		return sPMicrofeedPostIdentifier;
	}

	internal static Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier FromListItem(SPListItem listItem, MicroBlogEntity currentUser, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = null;
		try
		{
			string text = (string)listItem["RootPostOwnerID"];
			string threadOwnerSid = "1";
			int rootPostId = (((int)listItem["MicroBlogType"] == 2) ? listItem.ID : ((int)listItem["RootPostID"]));
			int iD = listItem.ID;
			Guid uniqueId = listItem.UniqueId;
			SPWeb web = listItem.Web;
			MicroBlogEntityType microBlogEntityType = MicroBlogEntityType.None;
			Guid empty = Guid.Empty;
			if (MBUtilities.IsDottedGuidIdentifier(text))
			{
				microBlogEntityType = MicroBlogEntityType.Site;
				empty = web.Site.ID;
			}
			else
			{
				MicroBlogEntity microBlogEntity = currentUser.UserDictionary.MBEntityFromEntityIdentifier(text, Microsoft.Office.Server.Microfeed.Lookup.Immediate, SPServiceContext.GetContext(web.Site));
				microBlogEntityType = microBlogEntity.EntityType;
				empty = microBlogEntity.UniqueID;
				threadOwnerSid = microBlogEntity.SID;
			}
			sPMicrofeedPostIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier(text, threadOwnerSid, rootPostId, iD, uniqueId, microBlogEntityType, empty, web.Site.ID, web.ID, currentUser.PartitionID, currentUser, onFail);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2402049u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Microfeed - SPMicrofeedPostIdentifier.FromListItem Exception caught [{0}]", ex.ToString());
		}
		if (sPMicrofeedPostIdentifier == null && onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
		{
			ULS.SendTraceTag(2402050u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - SPMicrofeedPostIdentifier.FromListItem Error: InvalidThreadId [{0}]", listItem.Url);
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidThreadId);
		}
		return sPMicrofeedPostIdentifier;
	}

	private SPMicrofeedPostIdentifier(string threadOwnerId, string threadOwnerSid, int rootPostId, int postId, Guid postUniqueId, MicroBlogEntityType entityType, Guid entityUniqueId, Guid siteId, Guid webId, Guid partitionId, MicroBlogEntity currentUser, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		Status = SPMicrofeedStatusCode.Success;
		try
		{
			ThreadOwnerId = threadOwnerId;
			ThreadOwnerSid = threadOwnerSid;
			RootPostId = rootPostId;
			PostId = postId;
			PostUniqueId = postUniqueId;
			EntityType = entityType;
			EntityUniqueId = entityUniqueId;
			SiteId = siteId;
			WebId = webId;
			PartitionId = partitionId;
			Identifier = MBUtilities.ToPostIdentifier(ThreadOwnerId, ThreadOwnerSid, PostUniqueId, RootPostId, PostId);
			InitializeAuthorityUrl(currentUser);
		}
		catch (Exception ex)
		{
			Status = SPMicrofeedStatusCode.InvalidThreadId;
			ULS.SendTraceTag(2402051u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Microfeed - SPMicrofeedPostIdentifier Exception caught [{0}]", ex.ToString());
		}
		if (Status == SPMicrofeedStatusCode.InvalidThreadId && onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
		{
			ULS.SendTraceTag(2402052u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - SPMicrofeedPostIdentifier Error: InvalidThreadId [{0}]", Identifier);
			throw new MicrofeedException(SPMicrofeedStatusCode.InvalidThreadId);
		}
	}

	private SPMicrofeedPostIdentifier(string postIdentifier, MicroBlogEntity currentUser, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail onFail = Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
	{
		Status = SPMicrofeedStatusCode.Success;
		Identifier = postIdentifier;
		if (!MBUtilities.FromPostIdentifier(Identifier, ref ThreadOwnerId, ref ThreadOwnerSid, ref PostUniqueId, ref RootPostId, ref PostId, ref EntityType, ref SiteId, ref WebId, ref EntityUniqueId, ref PartitionId))
		{
			Status = SPMicrofeedStatusCode.InvalidThreadId;
			if (onFail == Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.Yes)
			{
				ULS.SendTraceTag(1680320u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "Microfeed - SPMicrofeedPostIdentifier Error: InvalidThreadId [{0}]", postIdentifier);
				throw new MicrofeedException(SPMicrofeedStatusCode.InvalidThreadId);
			}
		}
		InitializeAuthorityUrl(currentUser);
	}

	private void InitializeAuthorityUrl(MicroBlogEntity currentUser)
	{
		if (currentUser != null)
		{
			if (EntityType == MicroBlogEntityType.Site)
			{
				AuthorityUrl = MBUtilities.GetUriAuthorityForSiteId(SiteId, Identifier, currentUser);
			}
			else if (EntityType == MicroBlogEntityType.User)
			{
				AuthorityUrl = MBUtilities.GetUriAuthorityForUser(this, currentUser);
			}
		}
	}

	internal static bool IsValid(string postIdentifier)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier sPMicrofeedPostIdentifier = FromString(postIdentifier, null, Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No);
		if (sPMicrofeedPostIdentifier != null)
		{
			return sPMicrofeedPostIdentifier.Status == SPMicrofeedStatusCode.Success;
		}
		return false;
	}
}

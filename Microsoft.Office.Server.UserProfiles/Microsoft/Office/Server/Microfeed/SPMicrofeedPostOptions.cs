using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPostOptions", ServerTypeId = "{05945C4B-7E45-4D35-A8AF-D672E62A3973}", ValueObject = true)]
[Obsolete("Please use SPSocialPostCreationData instead", false)]
public class SPMicrofeedPostOptions
{
	private SPMFPDefinition m_PostDefinition;

	internal string userSuppliedContent { get; set; }

	internal string UserSuppliedContent
	{
		get
		{
			if (userSuppliedContent != null)
			{
				return userSuppliedContent;
			}
			return Content;
		}
	}

	[ClientCallable]
	public string DefinitionName { get; set; }

	[ClientCallable]
	public bool UpdateStatusText { get; set; }

	[ClientCallable]
	public string TargetActor { get; set; }

	[ClientCallable]
	public string Content { get; set; }

	[ClientCallable]
	public string PostSource { get; set; }

	[ClientCallable]
	public Uri PostSourceUri { get; set; }

	[ClientCallable]
	public List<string> PeopleList { get; set; }

	[ClientCallable]
	public SPMicrofeedLink MediaLink { get; set; }

	[ClientCallable]
	public SPMicrofeedDataLinkCollection DataLinks { get; set; }

	[ClientCallable]
	public string RefThread_RefRoot { get; set; }

	[ClientCallable]
	public string RefThread_RefReply { get; set; }

	[ClientCallable]
	public string RefThread_ReferenceID { get; set; }

	[ClientCallable]
	public SPMicrofeedContentFormattingOption ContentFormattingOption { get; set; }

	internal bool SkipPostSourceUriValidation { get; set; }

	internal MicroBlogType PostType { get; set; }

	internal Uri ContentUri { get; set; }

	internal MicroBlogEntity CurrentUser { get; set; }

	internal MicroBlogEntity ThreadOwner { get; set; }

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataCollection contentData { get; set; }

	internal SPMicrofeedPost RootPost { get; set; }

	internal SPMicrofeedPost RefRoot { get; set; }

	internal SPMicrofeedPost RefReply { get; set; }

	internal SPMFPDefinition PostDefinition
	{
		get
		{
			if (m_PostDefinition == null && CurrentUser != null && CurrentUser.PostDefinitionManager != null && !string.IsNullOrWhiteSpace(DefinitionName))
			{
				m_PostDefinition = CurrentUser.PostDefinitionManager.GetMicrofeedPostDefinition(DefinitionName);
			}
			return m_PostDefinition;
		}
	}

	public SPMicrofeedPostOptions()
	{
		Content = "";
		PostSource = null;
		TargetActor = null;
		DefinitionName = "Microsoft.SharePoint.Microfeed.UserPost";
		UpdateStatusText = false;
		PeopleList = new List<string>();
		DataLinks = new SPMicrofeedDataLinkCollection();
		MediaLink = null;
		ContentFormattingOption = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithPlaceHolders;
	}

	internal static MicrofeedPostOptions ToClient(SPMicrofeedPostOptions srvrObj)
	{
		MicrofeedPostOptions microfeedPostOptions = new MicrofeedPostOptions();
		if (srvrObj != null)
		{
			microfeedPostOptions.DefinitionName = srvrObj.DefinitionName;
			microfeedPostOptions.Content = srvrObj.UserSuppliedContent;
			microfeedPostOptions.PostSource = srvrObj.PostSource;
			microfeedPostOptions.PostSourceUri = MBUtilities.UriToString(srvrObj.PostSourceUri);
			microfeedPostOptions.PeopleList = srvrObj.PeopleList;
			microfeedPostOptions.MediaLink = SPMicrofeedLink.ToClient(srvrObj.MediaLink);
			microfeedPostOptions.DataLinks = SPMicrofeedDataLinkCollection.ToClient(srvrObj.DataLinks);
			microfeedPostOptions.TargetActor = srvrObj.TargetActor;
			microfeedPostOptions.RefThread_ReferenceID = srvrObj.RefThread_ReferenceID;
			microfeedPostOptions.RefThread_RefRoot = srvrObj.RefThread_RefRoot;
			microfeedPostOptions.RefThread_RefReply = srvrObj.RefThread_RefReply;
		}
		return microfeedPostOptions;
	}

	internal static SPMicrofeedPostOptions ToServer(MicrofeedPostOptions clientObj)
	{
		SPMicrofeedPostOptions sPMicrofeedPostOptions = new SPMicrofeedPostOptions();
		if (clientObj != null)
		{
			sPMicrofeedPostOptions.DefinitionName = clientObj.DefinitionName;
			sPMicrofeedPostOptions.Content = clientObj.Content;
			sPMicrofeedPostOptions.PostSource = clientObj.PostSource;
			sPMicrofeedPostOptions.PostSourceUri = MBUtilities.StringToUri(clientObj.PostSourceUri, UriKind.RelativeOrAbsolute);
			sPMicrofeedPostOptions.PeopleList = new List<string>(clientObj.PeopleList);
			sPMicrofeedPostOptions.MediaLink = SPMicrofeedLink.ToServer(clientObj.MediaLink);
			sPMicrofeedPostOptions.DataLinks = SPMicrofeedDataLinkCollection.ToServer(clientObj.DataLinks);
			sPMicrofeedPostOptions.TargetActor = clientObj.TargetActor;
			sPMicrofeedPostOptions.RefThread_ReferenceID = clientObj.RefThread_ReferenceID;
			sPMicrofeedPostOptions.RefThread_RefRoot = clientObj.RefThread_RefRoot;
			sPMicrofeedPostOptions.RefThread_RefReply = clientObj.RefThread_RefReply;
		}
		return sPMicrofeedPostOptions;
	}

	internal void ValidateURIs()
	{
		if (DataLinks != null)
		{
			foreach (SPMicrofeedDataLink dataLink in DataLinks)
			{
				if (dataLink.UriValue != null)
				{
					MBUtilities.ValidatePostURI(dataLink.UriValue);
				}
			}
		}
		if (MediaLink != null)
		{
			if (MediaLink.Href != null)
			{
				MBUtilities.ValidatePostURI(MediaLink.Href);
			}
			if (MediaLink.PreviewPictureUrl != null)
			{
				MBUtilities.ValidatePostURI(MediaLink.PreviewPictureUrl);
			}
			if (MediaLink.ContentUri != null)
			{
				MBUtilities.ValidatePostURI(MediaLink.ContentUri);
			}
			if (MediaLink.ClickAction != null && MediaLink.ClickAction.ActionUri != null)
			{
				MBUtilities.ValidatePostURI(MediaLink.ClickAction.ActionUri);
			}
		}
		if (ContentUri != null)
		{
			MBUtilities.ValidatePostURI(ContentUri);
		}
	}

	internal void SetRefThreadComponents(SPMicrofeedPost refRoot, SPMicrofeedPost refReply, string refId)
	{
		if (refRoot != null)
		{
			RefThread_RefRoot = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.ToDcsString(new Microsoft.Office.Server.Microfeed.MicrofeedData(refRoot));
		}
		if (refReply != null)
		{
			RefThread_RefReply = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.ToDcsString(new Microsoft.Office.Server.Microfeed.MicrofeedData(refReply));
		}
		if (!string.IsNullOrWhiteSpace(refId))
		{
			RefThread_ReferenceID = refId;
		}
	}

	internal void GetRefThreadComponents(ref SPMicrofeedThread mbThread)
	{
		mbThread.Identifier = RefThread_ReferenceID;
		if (RefThread_RefRoot != null)
		{
			mbThread.RootPost = new SPMicrofeedPost(mbThread, Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.FromDcsString(RefThread_RefRoot));
		}
		if (RefThread_RefReply != null && mbThread.Replies.Count == 0)
		{
			mbThread.Replies.Add(new SPMicrofeedPost(mbThread, Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.MicrofeedData>.FromDcsString(RefThread_RefReply)));
		}
	}

	internal bool IsSecurityTrimmablePost()
	{
		if (PostType == MicroBlogType.RootPost && IsContentUri())
		{
			return true;
		}
		return false;
	}

	internal bool IsContentUri()
	{
		if (ContentUri != null && !string.IsNullOrWhiteSpace(ContentUri.AbsoluteUri))
		{
			return true;
		}
		return false;
	}
}

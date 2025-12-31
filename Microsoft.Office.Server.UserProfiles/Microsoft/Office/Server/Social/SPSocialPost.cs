using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Text;
using System.Text.RegularExpressions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Social;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Social;

[ClientCallableType(Name = "SocialPost", ServerTypeId = "11386A5F-9543-44B8-8A96-1AA33D964F87", ValueObject = true)]
public class SPSocialPost
{
	private static Regex contentRegex = new Regex("\\{\\s*MicrofeedEntity\\s*:\\s*([0-9]+)\\s*\\}|\\{\\s*MicrofeedDatalink\\s*:\\s*([0-9]+)\\s*\\}|\\{\\s*MediaLink\\s*:\\s*([0-9]+)\\s*\\}", RegexOptions.Compiled | RegexOptions.CultureInvariant);

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialLink Source { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialPostType PostType { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Id { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public int AuthorIndex { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public DateTime CreatedTime { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public DateTime ModifiedTime { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public string Text { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialDataOverlay[] Overlays { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialPostActorInfo LikerInfo { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialPostAttributes Attributes { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public Uri PreferredImageUri { get; internal set; }

	[ClientCallableProperty(SetProperty = false)]
	public SPSocialAttachment Attachment { get; internal set; }

	private SPSocialPost()
	{
	}

	internal static SPSocialPost Create(SPMicrofeedThread mfThread, SPMicrofeedPost mfPost, Microsoft.Office.Server.Social.SPSocialActorArrayBuilder actorArrayBuilder)
	{
		if (mfThread == null || mfPost == null || (string.IsNullOrEmpty(mfPost.Content) && mfPost.MediaLink == null))
		{
			return null;
		}
		SPSocialPost sPSocialPost = new SPSocialPost();
		sPSocialPost.Source = new SPSocialLink
		{
			Text = mfPost.PostSource,
			Uri = mfPost.PostSourceUri
		};
		if ((mfPost.MicroBlogType & MicroBlogType.MyRootPosts) != MicroBlogType.None)
		{
			sPSocialPost.PostType = SPSocialPostType.Root;
		}
		else
		{
			sPSocialPost.PostType = SPSocialPostType.Reply;
		}
		sPSocialPost.Id = mfPost.ID;
		sPSocialPost.AuthorIndex = actorArrayBuilder.GetOrAdd(mfPost.Author);
		sPSocialPost.CreatedTime = mfPost.Created;
		sPSocialPost.ModifiedTime = mfPost.Modified;
		sPSocialPost.BuildContent(mfThread, mfPost, actorArrayBuilder);
		sPSocialPost.LikerInfo = CreateLikerInfo(mfThread, mfPost, actorArrayBuilder);
		sPSocialPost.Attributes = GetAttributes(mfPost);
		sPSocialPost.PreferredImageUri = MBUtilities.StringToUri(mfPost.PostImageUri, UriKind.RelativeOrAbsolute);
		sPSocialPost.ConvertMediaLink(mfPost.MediaLink);
		return sPSocialPost;
	}

	internal static SPSocialPost FromClient(SocialPost post)
	{
		if (post != null)
		{
			SPSocialPost sPSocialPost = new SPSocialPost();
			sPSocialPost.Source = SPSocialLink.FromClient(post.Source);
			sPSocialPost.PostType = (SPSocialPostType)post.PostType;
			sPSocialPost.Id = post.Id;
			sPSocialPost.AuthorIndex = post.AuthorIndex;
			sPSocialPost.CreatedTime = post.CreatedTime;
			sPSocialPost.ModifiedTime = post.ModifiedTime;
			sPSocialPost.Text = post.Text;
			sPSocialPost.Overlays = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(post.Overlays, SPSocialDataOverlay.FromClient);
			sPSocialPost.LikerInfo = SPSocialPostActorInfo.FromClient(post.LikerInfo);
			sPSocialPost.Attributes = (SPSocialPostAttributes)post.Attributes;
			sPSocialPost.PreferredImageUri = MBUtilities.StringToUri(post.PreferredImageUri, UriKind.RelativeOrAbsolute);
			sPSocialPost.Attachment = SPSocialAttachment.FromClient(post.Attachment);
			return sPSocialPost;
		}
		return null;
	}

	internal void ProcessCrossDomainImages()
	{
		if (Attachment == null)
		{
			return;
		}
		if (Attachment.AttachmentKind == SPSocialAttachmentKind.Image)
		{
			Attachment.Uri = ProcessAttachedCrossDomainImageUri(Attachment.Uri);
			Attachment.PreviewUri = ProcessAttachedCrossDomainImageUri(Attachment.PreviewUri);
			if (Attachment.ClickAction != null)
			{
				Attachment.ClickAction.ActionUri = ProcessAttachedCrossDomainImageUri(Attachment.ClickAction.ActionUri);
			}
			Attachment.ContentUri = ProcessCrossDomainImageUri(Attachment.ContentUri);
		}
		else if (Attachment.PreviewUri != null && Attachment.PreviewUri.IsAbsoluteUri)
		{
			NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(Attachment.PreviewUri.Query);
			if (nameValueCollection["xdomain"] == "true")
			{
				Attachment.PreviewUri = ProcessCrossDomainImageUri(Attachment.PreviewUri);
			}
		}
	}

	private static Uri ProcessAttachedCrossDomainImageUri(Uri imageUri)
	{
		if (imageUri != null && imageUri.IsAbsoluteUri)
		{
			string value = SPUrlUtility.CombineUrl("/Lists/PublishedFeed", "Attachments");
			if (imageUri.AbsolutePath.IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0)
			{
				return ProcessCrossDomainImageUri(imageUri);
			}
		}
		return imageUri;
	}

	private static Uri ProcessCrossDomainImageUri(Uri imageUri)
	{
		if (imageUri != null && imageUri.IsAbsoluteUri)
		{
			string absoluteUri = imageUri.AbsoluteUri;
			if (!Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsUrlOnSameHostAndPort(absoluteUri))
			{
				return new Uri(Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCrossDomainUserPhotoUrl(null, UserPhotoSize.NotSet, absoluteUri));
			}
		}
		return imageUri;
	}

	private void BuildContent(SPMicrofeedThread mfThread, SPMicrofeedPost mfPost, Microsoft.Office.Server.Social.SPSocialActorArrayBuilder actorArrayBuilder)
	{
		if (string.IsNullOrEmpty(mfPost.Content))
		{
			return;
		}
		checked
		{
			try
			{
				StringBuilder stringBuilder = new StringBuilder(mfPost.Content);
				List<SPSocialDataOverlay> list = new List<SPSocialDataOverlay>();
				int num = 0;
				foreach (Match item in contentRegex.Matches(mfPost.Content))
				{
					string text = null;
					SPSocialDataOverlay sPSocialDataOverlay = null;
					if (item.Groups.Count > 1 && item.Groups[1].Success && int.TryParse(item.Groups[1].Value, out var result))
					{
						text = mfThread.MicrofeedEntities[result].DisplayName ?? string.Empty;
						if (text.Length > 0)
						{
							SPSocialDataOverlay sPSocialDataOverlay2 = new SPSocialDataOverlay();
							sPSocialDataOverlay2.OverlayType = SPSocialDataOverlayType.Actors;
							sPSocialDataOverlay2.Index = item.Index + num;
							sPSocialDataOverlay2.Length = text.Length;
							sPSocialDataOverlay2.ActorIndexes = new int[1] { actorArrayBuilder.GetOrAdd(mfThread.MicrofeedEntities[result]) };
							sPSocialDataOverlay = sPSocialDataOverlay2;
						}
					}
					else if (item.Groups.Count > 2 && item.Groups[2].Success && int.TryParse(item.Groups[2].Value, out result))
					{
						text = mfThread.DataLinks[result].Name ?? string.Empty;
						if (text.Length > 0)
						{
							SPMicrofeedDataLinkTypes dataLinkType = mfThread.DataLinks[result].DataLinkType;
							if (dataLinkType != SPMicrofeedDataLinkTypes.String && dataLinkType != SPMicrofeedDataLinkTypes.NumericString && dataLinkType != SPMicrofeedDataLinkTypes.DateTime)
							{
								SPSocialDataOverlay sPSocialDataOverlay3 = new SPSocialDataOverlay();
								sPSocialDataOverlay3.OverlayType = SPSocialDataOverlayType.Link;
								sPSocialDataOverlay3.Index = item.Index + num;
								sPSocialDataOverlay3.Length = text.Length;
								sPSocialDataOverlay3.LinkUri = mfThread.DataLinks[result].UriValue;
								sPSocialDataOverlay = sPSocialDataOverlay3;
							}
						}
					}
					else if (item.Groups.Count > 3 && item.Groups[3].Success && int.TryParse(item.Groups[3].Value, out result))
					{
						text = mfPost.MediaLink.Name ?? string.Empty;
						if (text.Length > 0)
						{
							SPSocialDataOverlay sPSocialDataOverlay4 = new SPSocialDataOverlay();
							sPSocialDataOverlay4.OverlayType = SPSocialDataOverlayType.Link;
							sPSocialDataOverlay4.Index = item.Index + num;
							sPSocialDataOverlay4.Length = text.Length;
							sPSocialDataOverlay4.LinkUri = mfPost.MediaLink.Href;
							sPSocialDataOverlay = sPSocialDataOverlay4;
						}
					}
					if (text != null)
					{
						stringBuilder.Remove(item.Index + num, item.Length);
						stringBuilder.Insert(item.Index + num, text);
						num += text.Length - item.Length;
						if (sPSocialDataOverlay != null)
						{
							list.Add(sPSocialDataOverlay);
						}
					}
				}
				Text = stringBuilder.ToString();
				Overlays = list.ToArray();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2961753u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Error building post content from [{0}] => [{1}] : Exception {2}", mfPost.Content, Text, ex.ToString());
			}
		}
	}

	private static SPSocialPostActorInfo CreateLikerInfo(SPMicrofeedThread mfThread, SPMicrofeedPost mfPost, Microsoft.Office.Server.Social.SPSocialActorArrayBuilder actorArrayBuilder)
	{
		if (mfPost.Definition != null && mfPost.Definition.CanLike)
		{
			SPSocialPostActorInfo sPSocialPostActorInfo = new SPSocialPostActorInfo();
			sPSocialPostActorInfo.IncludesCurrentUser = mfPost.ILikeIt;
			sPSocialPostActorInfo.TotalCount = mfPost.PeopleCount;
			sPSocialPostActorInfo.Indexes = Microsoft.Office.Server.Social.SPSocialUtil.ConvertArray(mfPost.LikersList, (int index) => actorArrayBuilder.GetOrAdd(mfThread.MicrofeedEntities[index]));
			return sPSocialPostActorInfo;
		}
		return null;
	}

	private static SPSocialPostAttributes GetAttributes(SPMicrofeedPost mfPost)
	{
		SPSocialPostAttributes sPSocialPostAttributes = SPSocialPostAttributes.None;
		if (mfPost.CanLike)
		{
			sPSocialPostAttributes |= SPSocialPostAttributes.CanLike;
		}
		if (mfPost.CanDelete)
		{
			sPSocialPostAttributes |= SPSocialPostAttributes.CanDelete;
		}
		if (mfPost.RenderPostAuthorImage)
		{
			sPSocialPostAttributes |= SPSocialPostAttributes.UseAuthorImage;
		}
		if (mfPost.SmallImageSizePreferred)
		{
			sPSocialPostAttributes |= SPSocialPostAttributes.UseSmallImage;
		}
		if (mfPost.CanFollowUp)
		{
			sPSocialPostAttributes |= SPSocialPostAttributes.CanFollowUp;
		}
		return sPSocialPostAttributes;
	}

	private void ConvertMediaLink(SPMicrofeedLink mfLink)
	{
		if (mfLink != null)
		{
			switch (mfLink.LinkType)
			{
			case SPMicrofeedLinkType.Image:
			case SPMicrofeedLinkType.Movie:
			case SPMicrofeedLinkType.Document:
				Attachment = new SPSocialAttachment(mfLink);
				break;
			}
		}
	}
}

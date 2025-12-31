using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

internal sealed class SPMFPDTemplateParser
{
	private enum TemplateVariableTypes
	{
		None,
		Content,
		Author,
		Owner,
		DataLink,
		Document,
		DocumentLibraryName,
		FollowedContentUri,
		PeopleList,
		ReferenceAuthor,
		RelativeModifiedTime,
		RelativeCreatedTime,
		ThreadOwner
	}

	private const string FollowedContentUriLinkName = "Followed content Uri";

	private const string DocumentLibraryLinkName = "Document library Name";

	private const string DataLinkString = "{DataLink";

	private const char DataLinkEndChar = '}';

	private const char DataLinkStartChar = '{';

	private const char DataLinkSepChar = ':';

	private const string MicrofeedEntityLink = "{{MicrofeedEntity:{0}}}";

	private const string MicrofeedDataLink = "{{MicrofeedDatalink:{0}}}";

	private const string PlaceHolderFormat = "{{{0}}}";

	private const string ErrorStringFormat = "{{Unable to resolve : {0}}}";

	private const string HrefFormat = "<a href=\"{0}\" target=\"_blank\">{1}</a>";

	private const string ContentPlaceHolder = "Content";

	private const string PeopleList_1 = "{0}";

	private const string PeopleList_2 = "PeopleList_2";

	private const string PeopleList_3 = "PeopleList_3";

	private const string PeopleList_4 = "PeopleList_4";

	private const int MaximumTemplateStringReplacements = 50;

	private const int MaximumTemplateStringLength = 1048576;

	private SPMicrofeedThread m_mfThread;

	private SPMicrofeedContentFormattingOption m_FormattingOption;

	private string m_DataLinkVariableName = string.Empty;

	private int m_DataLinkNdx;

	private List<SPMicrofeedDataLink> m_PostDataLinks;

	private SPMicrofeedPost m_mfPost;

	internal SPMFPDTemplateParser(SPMicrofeedThread mfThread)
	{
		m_mfThread = mfThread;
		m_PostDataLinks = new List<SPMicrofeedDataLink>();
	}

	internal SPMFPDTemplateParser(SPMicrofeedPost mfPost)
	{
		m_mfPost = mfPost;
		SetDataLinks();
		m_FormattingOption = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithPlaceHolders;
		m_mfThread = null;
	}

	private void SetDataLinks()
	{
		m_PostDataLinks = m_mfPost.ContentDataCollection.DataLinks();
		foreach (SPMicrofeedDataLink postDataLink in m_PostDataLinks)
		{
			if (string.IsNullOrWhiteSpace(postDataLink.PlaceHolderName))
			{
				postDataLink.PlaceHolderName = postDataLink.UniqueId.ToString("N");
			}
		}
	}

	internal void TemplatizePost(SPMicrofeedContentFormattingOption formattingOption, SPMicrofeedPost mfPost, bool contentOnly, bool useContentTemplate = true)
	{
		m_FormattingOption = formattingOption;
		m_mfPost = mfPost;
		mfPost.AuthorIndex = m_mfThread.AddMicroBlogEntity(mfPost.Author);
		m_PostDataLinks = mfPost.ContentDataCollection.DataLinks();
		mfPost.ConvertToCurrentZone();
		bool isReply = mfPost.MicroBlogType == MicroBlogType.ReplyPost;
		mfPost.Content = FormatPostData((useContentTemplate && !mfPost.Definition.IsUserPost) ? mfPost.Definition.ContentTemplateString(null, isReply) : "", mfPost, mfPost.Content);
		if (!contentOnly)
		{
			mfPost.Title = string.Empty;
			mfPost.BreadCrumb = string.Empty;
			mfPost.Footer = string.Empty;
			PopulateLikersList(mfPost);
		}
	}

	private string ReplacePlaceHolderWithDataLinks(string content)
	{
		if (!string.IsNullOrWhiteSpace(content))
		{
			if (m_FormattingOption == SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues)
			{
				content = SPHttpUtility.HtmlEncode(content);
			}
			foreach (SPMicrofeedDataLink postDataLink in m_PostDataLinks)
			{
				if (!string.IsNullOrWhiteSpace(postDataLink.PlaceHolderName))
				{
					if (m_FormattingOption == SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues)
					{
						postDataLink.PlaceHolderName = SPHttpUtility.HtmlEncode(postDataLink.PlaceHolderName);
					}
					if (content.Contains(postDataLink.PlaceHolderName))
					{
						content = postDataLink.DataLinkType switch
						{
							SPMicrofeedDataLinkTypes.User => ReplacePlaceHolderWithUserEntityLink(content, postDataLink), 
							SPMicrofeedDataLinkTypes.Tag => ReplacePlaceHolderWithTagEntityLink(content, postDataLink), 
							_ => ReplaceDataVariableWithDataLink(content, postDataLink.PlaceHolderName, postDataLink), 
						};
					}
				}
			}
		}
		return content;
	}

	private string ReplacePlaceHolderWithUserEntityLink(string content, SPMicrofeedDataLink dataLink)
	{
		MicroBlogEntity microBlogEntity = null;
		microBlogEntity = (string.IsNullOrWhiteSpace(dataLink.AccountName) ? m_mfPost.CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(dataLink.UniqueId.ToString("N")) : m_mfPost.CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(dataLink.AccountName));
		if (!MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity))
		{
			return ReplaceEntityVariable(content, dataLink.PlaceHolderName, microBlogEntity);
		}
		if (dataLink.UriValue != null)
		{
			dataLink.DataLinkType = SPMicrofeedDataLinkTypes.Uri;
		}
		else
		{
			dataLink.DataLinkType = SPMicrofeedDataLinkTypes.String;
		}
		return ReplaceDataVariableWithDataLink(content, dataLink.PlaceHolderName, dataLink);
	}

	private string ReplacePlaceHolderWithTagEntityLink(string content, SPMicrofeedDataLink dataLink)
	{
		MicroBlogEntity mfEntity = m_mfPost.CurrentUser.UserDictionary.LookUpEntity(dataLink.UniqueId, dataLink.Name);
		return ReplaceEntityVariable(content, dataLink.PlaceHolderName, mfEntity);
	}

	private string FormatPostData(string templateString, SPMicrofeedPost mfPost, string defaultString = null)
	{
		if (string.IsNullOrWhiteSpace(templateString))
		{
			return ReplacePlaceHolderWithDataLinks(defaultString);
		}
		if (m_FormattingOption != SPMicrofeedContentFormattingOption.None)
		{
			templateString = ReplaceContentTemplateVariable(templateString, defaultString);
		}
		templateString = ReplacePlaceHolderWithDataLinks(templateString);
		if (m_FormattingOption == SPMicrofeedContentFormattingOption.None)
		{
			return templateString;
		}
		return ReplaceTemplateVariables(ref templateString, mfPost, defaultString);
	}

	private static string ReplaceContentTemplateVariable(string templateString, string defaultString)
	{
		if (string.IsNullOrEmpty(templateString) || string.IsNullOrEmpty(defaultString))
		{
			return templateString;
		}
		string oldValue = string.Format(CultureInfo.InvariantCulture, "{{{0}}}", new object[1] { "Content" });
		return templateString.Replace(oldValue, defaultString);
	}

	private string ReplaceTemplateVariables(ref string templateString, SPMicrofeedPost mfPost, string defaultString)
	{
		if (string.IsNullOrWhiteSpace(templateString))
		{
			return defaultString;
		}
		string variableName = string.Empty;
		TemplateVariableTypes templateVariableTypes = FetchNextTemplateVariable(templateString, ref variableName);
		int num = 0;
		while (templateVariableTypes != TemplateVariableTypes.None)
		{
			if (checked(num++) > 50)
			{
				throw new InvalidOperationException();
			}
			if (templateString.Length > 1048576)
			{
				throw new InvalidOperationException();
			}
			if (m_FormattingOption == SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues && !string.IsNullOrWhiteSpace(variableName))
			{
				variableName = SPHttpUtility.HtmlEncode(variableName);
			}
			string b = templateString;
			switch (templateVariableTypes)
			{
			case TemplateVariableTypes.Author:
				templateString = ReplaceEntityVariable(templateString, variableName, mfPost.Author);
				break;
			case TemplateVariableTypes.Owner:
				templateString = ReplaceEntityVariable(templateString, variableName, mfPost.RootPostOwner);
				break;
			case TemplateVariableTypes.Content:
				templateString = templateString.Replace(variableName, defaultString);
				break;
			case TemplateVariableTypes.Document:
				templateString = ReplaceEntityVariable(templateString, variableName, mfPost.Author);
				break;
			case TemplateVariableTypes.DocumentLibraryName:
				templateString = ReplaceDocumentLibraryVariable(templateString, variableName, mfPost.Author);
				break;
			case TemplateVariableTypes.FollowedContentUri:
				templateString = ReplaceFollowedContentUriVariable(templateString, variableName);
				break;
			case TemplateVariableTypes.PeopleList:
				templateString = ReplacePeopleListVariable(templateString, variableName, mfPost);
				break;
			case TemplateVariableTypes.ReferenceAuthor:
				templateString = ReplaceReferenceAuthorVariableWithEntityLink(templateString, variableName, mfPost);
				break;
			case TemplateVariableTypes.RelativeModifiedTime:
				templateString = ReplaceTemplateVariablesWithRelativeModifiedTimeLink(templateString, variableName, mfPost);
				break;
			case TemplateVariableTypes.RelativeCreatedTime:
				templateString = ReplaceTemplateVariablesWithRelativeCreatedTimeLink(templateString, variableName, mfPost);
				break;
			case TemplateVariableTypes.ThreadOwner:
				templateString = ReplaceEntityVariable(templateString, variableName, mfPost.RootPostOwner);
				break;
			}
			if (string.Equals(templateString, b, StringComparison.InvariantCultureIgnoreCase))
			{
				templateString = templateString.Replace(variableName, string.Empty);
				ULS.SendTraceTag(2122977u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Failed to replace template variable {0} in template [{1}] for post {2}", variableName, mfPost.DefinitionId, mfPost.ID);
			}
			templateVariableTypes = FetchNextTemplateVariable(templateString, ref variableName);
		}
		return templateString;
	}

	private string ReplaceTemplateVariablesWithRelativeModifiedTimeLink(string templateString, string variableName, SPMicrofeedPost mfPost)
	{
		SPMicrofeedDataLink sPMicrofeedDataLink = null;
		sPMicrofeedDataLink = new SPMicrofeedDataLink(string.Empty, "Relative", mfPost.Modified);
		return ReplaceDataVariableWithDataLink(templateString, variableName, sPMicrofeedDataLink);
	}

	private string ReplaceTemplateVariablesWithRelativeCreatedTimeLink(string templateString, string variableName, SPMicrofeedPost mfPost)
	{
		SPMicrofeedDataLink sPMicrofeedDataLink = null;
		sPMicrofeedDataLink = new SPMicrofeedDataLink(string.Empty, "Relative", mfPost.Created);
		return ReplaceDataVariableWithDataLink(templateString, variableName, sPMicrofeedDataLink);
	}

	private string ReplaceDocumentLibraryVariable(string templateString, string variableName, MicroBlogEntity document)
	{
		SPMicrofeedDataLink sPMicrofeedDataLink = null;
		sPMicrofeedDataLink = new SPMicrofeedDataLink(string.Empty, document.LibraryName, document.LibraryUri.AbsoluteUri, SPMicrofeedDataLinkTypes.DocumentLibrary);
		return ReplaceDataVariableWithDataLink(templateString, variableName, sPMicrofeedDataLink);
	}

	private string ReplaceFollowedContentUriVariable(string templateString, string variableName)
	{
		SPMicrofeedDataLink sPMicrofeedDataLink = null;
		sPMicrofeedDataLink = new SPMicrofeedDataLink(string.Empty, "Followed content Uri", m_mfPost.CurrentUser.FollowedContentURI.AbsoluteUri, SPMicrofeedDataLinkTypes.FollowedContentUri);
		return ReplaceDataVariableWithDataLink(templateString, variableName, sPMicrofeedDataLink);
	}

	private string ReplaceReferenceAuthorVariableWithEntityLink(string templateString, string variableName, SPMicrofeedPost post)
	{
		SPMicrofeedPost sPMicrofeedPost = ((m_mfThread == null) ? post.RefRoot : (m_mfThread.RefRoot ?? post.RefRoot));
		SPMicrofeedPost sPMicrofeedPost2 = null;
		if (m_mfThread.RefReply != null)
		{
			sPMicrofeedPost2 = m_mfThread.RefReply;
		}
		else if (m_mfThread.Replies.Count > 0)
		{
			sPMicrofeedPost2 = m_mfThread.Replies[0];
		}
		if (sPMicrofeedPost2 != null || sPMicrofeedPost != null)
		{
			MicroBlogEntity microBlogEntity = null;
			microBlogEntity = ((post.MicroBlogType != MicroBlogType.RefReply) ? ((sPMicrofeedPost2 == null) ? sPMicrofeedPost.Author : sPMicrofeedPost2.Author) : sPMicrofeedPost.Author);
			templateString = ReplaceEntityVariable(templateString, variableName, microBlogEntity);
		}
		return templateString;
	}

	private string ReplacePeopleListVariable(string templateString, string variableName, SPMicrofeedPost mfPost)
	{
		checked
		{
			if (mfPost.PeopleCount > 0)
			{
				int num = ((mfPost.PeopleCount > 3) ? 2 : mfPost.PeopleCount);
				MicroBlogEntity microBlogEntity = null;
				string empty = string.Empty;
				empty = mfPost.PeopleCount switch
				{
					1 => "{0}", 
					2 => mfPost.Definition.ResourceString("PeopleList_2"), 
					3 => mfPost.Definition.ResourceString("PeopleList_3"), 
					_ => mfPost.Definition.ResourceString("PeopleList_4"), 
				};
				string text = null;
				for (int i = 0; i < num; i++)
				{
					microBlogEntity = mfPost.GetUserFromPeopleList(i);
					text = string.Format(CultureInfo.InvariantCulture, "{{{0}}}", new object[1] { i });
					empty = ReplaceEntityVariable(empty, text, microBlogEntity);
				}
				if (mfPost.PeopleCount > 3)
				{
					text = string.Format(CultureInfo.InvariantCulture, "{{{0}}}", new object[1] { 2 });
					empty = empty.Replace(text, (mfPost.PeopleCount - 2).ToString(CultureInfo.InvariantCulture));
				}
				templateString = templateString.Replace(variableName, empty);
			}
			else
			{
				templateString = VariableErrorString(variableName);
			}
			return templateString;
		}
	}

	private TemplateVariableTypes FetchNextTemplateVariable(string templateString, ref string variableName)
	{
		try
		{
			if (!string.IsNullOrWhiteSpace(templateString))
			{
				string[] names = Enum.GetNames(typeof(TemplateVariableTypes));
				for (int i = 1; i < names.Length; i = checked(i + 1))
				{
					if (names[i] == Enum.GetName(typeof(TemplateVariableTypes), TemplateVariableTypes.DataLink))
					{
						int num = 0;
						int num2 = 0;
						if ((num = templateString.IndexOf("{DataLink", 0, StringComparison.OrdinalIgnoreCase)) == -1)
						{
							continue;
						}
						m_DataLinkVariableName = templateString.Substring(num);
						m_DataLinkNdx = int.MaxValue;
						if ((num2 = templateString.IndexOf('}', num)) != -1)
						{
							m_DataLinkVariableName = templateString.Substring(num, checked(num2 - num + 1));
							if (-1 != m_DataLinkVariableName.IndexOf(':'))
							{
								string s = m_DataLinkVariableName.Replace('{', ' ').Replace('}', ' ').Trim()
									.Split(':')[1].Trim();
								if (!int.TryParse(s, out m_DataLinkNdx))
								{
									m_DataLinkNdx = int.MaxValue;
								}
							}
						}
						return (TemplateVariableTypes)i;
					}
					variableName = string.Format(CultureInfo.InvariantCulture, "{{{0}}}", new object[1] { names[i] });
					if (-1 != templateString.IndexOf(variableName, 0, StringComparison.OrdinalIgnoreCase))
					{
						return (TemplateVariableTypes)i;
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1339907u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SMFPDTemplateParser.FetchNextTemplateVariable : Exception: {0}.", ex.ToString());
		}
		return TemplateVariableTypes.None;
	}

	private string ReplaceEntityVariable(string templateString, string variableName, MicroBlogEntity mfEntity)
	{
		int num = 0;
		if (!string.IsNullOrEmpty(templateString) && mfEntity != null)
		{
			string empty = string.Empty;
			if (!MicroBlogEntity.IsNullOrPlaceholder(mfEntity))
			{
				if (m_FormattingOption == SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithPlaceHolders)
				{
					empty = (((num = m_mfThread.AddMicroBlogEntity(mfEntity)) <= -1) ? templateString.Replace(variableName, VariableErrorString(variableName)) : string.Format(CultureInfo.InvariantCulture, "{{MicrofeedEntity:{0}}}", new object[1] { num }));
				}
				else if (m_FormattingOption == SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues)
				{
					string text = ((mfEntity.EntityURI != null) ? mfEntity.EntityURI.AbsoluteUri : string.Empty);
					empty = string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\" target=\"_blank\">{1}</a>", new object[2]
					{
						text,
						SPHttpUtility.HtmlEncode(mfEntity.DisplayName)
					});
				}
				else
				{
					empty = mfEntity.DisplayName;
				}
			}
			else
			{
				ULS.SendTraceTag(1320396u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMFPDTemplateParser::ReplaceEntityVariable: MicroBlogEntity {0} not found in the cache after resolving. Post Id: {1}.", mfEntity.AccountName, m_mfPost.ID);
				empty = ((m_FormattingOption != SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues) ? mfEntity.AccountName : SPHttpUtility.HtmlEncode(mfEntity.AccountName));
			}
			templateString = templateString.Replace(variableName, empty);
		}
		else
		{
			ULS.SendTraceTag(1339908u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SPMFPDTemplateParser::ReplaceEntityVariable: TemplateString or entity is null. Variable Name: {0}, Post Id: {1}.", variableName, m_mfPost.ID);
		}
		return templateString;
	}

	private string ReplaceDataVariableWithDataLink(string templateString, string variableName, SPMicrofeedDataLink dataLink)
	{
		try
		{
			int num = 0;
			string empty = string.Empty;
			bool flag = dataLink.DataLinkType == SPMicrofeedDataLinkTypes.DateTime && dataLink.Name.Equals("Relative", StringComparison.OrdinalIgnoreCase);
			if (dataLink.DataLinkType == SPMicrofeedDataLinkTypes.DateTime && !flag)
			{
				DateTime result = DateTime.MinValue;
				if (DateTime.TryParse(dataLink.StringValue, CultureInfo.CurrentCulture, DateTimeStyles.AdjustToUniversal, out result))
				{
					try
					{
						dataLink.StringValue = result.ToString(dataLink.Name, CultureInfo.CurrentCulture);
					}
					catch (FormatException)
					{
						dataLink.StringValue = result.ToShortDateString();
					}
					dataLink.DataLinkType = SPMicrofeedDataLinkTypes.String;
				}
			}
			if (dataLink.DataLinkType == SPMicrofeedDataLinkTypes.Interest)
			{
				dataLink.StringValue = m_mfPost.Author.AskMeAboutUri(dataLink.UniqueId, dataLink.Name);
			}
			if (dataLink.DataLinkType == SPMicrofeedDataLinkTypes.Document || dataLink.DataLinkType == SPMicrofeedDataLinkTypes.Tag)
			{
				dataLink.DataLinkType = SPMicrofeedDataLinkTypes.Uri;
			}
			if (m_FormattingOption == SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithPlaceHolders || flag)
			{
				if ((num = m_mfThread.AddDataLink(dataLink)) <= -1)
				{
					return templateString.Replace(variableName, VariableErrorString(variableName));
				}
				empty = string.Format(CultureInfo.InvariantCulture, "{{MicrofeedDatalink:{0}}}", new object[1] { num });
			}
			else
			{
				empty = dataLink.StringValue;
				if (m_FormattingOption == SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues)
				{
					if (dataLink.DataLinkType == SPMicrofeedDataLinkTypes.DocumentLibrary || dataLink.DataLinkType == SPMicrofeedDataLinkTypes.FollowedContentUri || dataLink.DataLinkType == SPMicrofeedDataLinkTypes.Interest || dataLink.DataLinkType == SPMicrofeedDataLinkTypes.Uri)
					{
						string text = MBUtilities.DeserializeUrlFromStorage(dataLink.StringValue);
						empty = string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\" target=\"_blank\">{1}</a>", new object[2]
						{
							text,
							SPHttpUtility.HtmlEncode(dataLink.Name)
						});
					}
					else
					{
						empty = dataLink.StringValue;
					}
				}
				else
				{
					empty = dataLink.Name;
				}
			}
			templateString = templateString.Replace(variableName, empty);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1339909u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SMFPDTemplateParser.ReplaceDataVariableWithDataLink : TemplateString: {0}, variableName: {1}, Exception: {2}.", templateString, variableName, ex2.ToString());
		}
		return templateString;
	}

	internal string SearchTitle()
	{
		bool isReply = m_mfPost.MicroBlogType == MicroBlogType.ReplyPost;
		string text = m_mfPost.Definition.SearchTitleTemplateString(null, isReply);
		if (!string.IsNullOrWhiteSpace(text))
		{
			try
			{
				m_FormattingOption = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues_NoHrefs;
				return FormatPostData(text, m_mfPost);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1339910u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SMFPDTemplateParser.SearchTitle : TemplateString: {0}, Exception: {1}.", text, ex.ToString());
			}
		}
		return string.Empty;
	}

	internal string SearchContent()
	{
		string text = m_mfPost.Definition.ContentTemplateString();
		if (!string.IsNullOrWhiteSpace(text))
		{
			try
			{
				m_FormattingOption = SPMicrofeedContentFormattingOption.ReplaceTemplateVariablesWithValues_NoHrefs;
				return FormatPostData(text, m_mfPost);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1339911u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SMFPDTemplateParser.SearchContent (Setting search content from template string) : TemplateString: {0}, Exception: {1}.", text, ex.ToString());
			}
		}
		else if (!string.IsNullOrWhiteSpace(m_mfPost.Content))
		{
			try
			{
				return ReplacePlaceHolderWithDataLinks(m_mfPost.Content);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1339912u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "SMFPDTemplateParser.SearchContent (Setting search content from template string) : TemplateString: {0}, Exception: {1}.", text, ex2.ToString());
			}
		}
		return string.Empty;
	}

	private string VariableErrorString(string variableName)
	{
		variableName = variableName.Replace("{", "");
		variableName = variableName.Replace("}", "");
		return string.Format(CultureInfo.InvariantCulture, "{{Unable to resolve : {0}}}", new object[1] { variableName });
	}

	private MicroBlogEntity FetchMicrofeedEntity(MicroBlogEntity CurrentUser, string accountName)
	{
		MicroBlogEntity microBlogEntity = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(accountName, Microsoft.Office.Server.Microfeed.Lookup.Deferred, CurrentUser.ServiceContext);
		if (MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity))
		{
			ULS.SendTraceTag(1050145u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "MicroBlogEntity : {0} not found in the cache after resolving.", accountName);
			microBlogEntity = CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(accountName, Microsoft.Office.Server.Microfeed.Lookup.Immediate, CurrentUser.ServiceContext);
		}
		return microBlogEntity;
	}

	private void PopulateLikersList(SPMicrofeedPost mfPost)
	{
		if (!mfPost.Definition.CanLike || mfPost.PeopleCount <= 0)
		{
			return;
		}
		string text = null;
		string text2 = null;
		MicroBlogEntity microBlogEntity = null;
		int num = 0;
		mfPost.LikersList.Clear();
		string b = Microsoft.Office.Server.Microfeed.MicrofeedEntityDictionary.DecodedClaimsProfileLookupName(mfPost.CurrentUser.AccountName);
		for (int i = 0; i < mfPost.ParticipantList.Count && i < Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxLikersInResponse; i = checked(i + 1))
		{
			text = mfPost.ParticipantList[i];
			if (!string.IsNullOrWhiteSpace(text) && !string.Equals(text, b, StringComparison.OrdinalIgnoreCase))
			{
				microBlogEntity = FetchMicrofeedEntity(mfPost.CurrentUser, text);
				text2 = microBlogEntity.DisplayName;
				if (!string.IsNullOrWhiteSpace(text2) && i < Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxLikersInResponse)
				{
					num = m_mfThread.AddMicroBlogEntity(microBlogEntity);
					mfPost.LikersList.Add(num);
				}
			}
		}
	}
}

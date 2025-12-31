using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Microfeed;

internal sealed class MBCProcessor
{
	private Dictionary<string, MicroBlogEntity> m_entities;

	private int m_NumMentions;

	private int m_NumTags;

	private string m_Content = string.Empty;

	private string m_TemplateContent = string.Empty;

	private MicroBlogEntity m_CurrentUser;

	internal string Content { get; private set; }

	internal int MentionMicroBlogEntityCount => m_NumMentions;

	internal int TagMicroBlogEntityCount => m_NumTags;

	internal int UriDataLinkCount
	{
		get
		{
			if (DataLinks != null)
			{
				return DataLinks.UriDataLinks.Count;
			}
			return 0;
		}
	}

	internal IEnumerable<MicroBlogEntity> MicroBlogEntities => m_entities.Values.ToList();

	internal SPMicrofeedDataLinkCollection DataLinks { get; private set; }

	internal MBCProcessor(SPMicrofeedPostOptions postOptions, SPMicrofeedThread mbThread)
	{
		using (new SPMonitoredScope(" MicroBlog - Creating Post : MBU.MBCProcessor"))
		{
			Initialize(postOptions);
			if (ValidateContentIsNotEmpty(postOptions))
			{
				Content = m_Content;
				ResolveDataLinks(mbThread);
				ValidateContentForLengthAndKeyWords();
			}
		}
	}

	internal MBCProcessor(Microsoft.Office.Server.Microfeed.MicrofeedData mbData, MicroBlogEntity entity)
	{
		Initialize(mbData, entity);
		if (ValidateContentIsNotEmpty())
		{
			Content = m_Content;
			ResolveTagDataLinks();
		}
	}

	private void Initialize(Microsoft.Office.Server.Microfeed.MicrofeedData mbData, MicroBlogEntity entity)
	{
		m_entities = new Dictionary<string, MicroBlogEntity>(checked(Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxMentionsPerReply + Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxTagsPerPost));
		m_CurrentUser = entity;
		InitializeContent(mbData);
		List<SPMicrofeedDataLink> list = Microsoft.Office.Server.Microfeed.DcsString<Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataCollection>.FromDcsString(mbData.ContentData)?.DataLinks();
		DataLinks = ((list == null) ? new SPMicrofeedDataLinkCollection() : new SPMicrofeedDataLinkCollection(list));
	}

	private void Initialize(SPMicrofeedPostOptions postOptions)
	{
		m_entities = new Dictionary<string, MicroBlogEntity>(checked(Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxMentionsPerReply + Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxTagsPerPost));
		m_CurrentUser = postOptions.CurrentUser;
		InitializeContent(postOptions);
		DataLinks = ((postOptions.DataLinks == null) ? new SPMicrofeedDataLinkCollection() : postOptions.DataLinks);
	}

	private void InitializeContent(SPMicrofeedPostOptions postOptions)
	{
		postOptions.userSuppliedContent = postOptions.Content;
		m_Content = postOptions.Content;
		if (string.IsNullOrEmpty(m_Content) && postOptions.MediaLink == null)
		{
			m_TemplateContent = m_CurrentUser.PostDefinitionManager.GetMicrofeedPostDefinition(postOptions.DefinitionName).ContentTemplateString();
		}
	}

	private void InitializeContent(Microsoft.Office.Server.Microfeed.MicrofeedData mbData)
	{
		m_Content = mbData.Content;
	}

	private bool ValidateContentIsNotEmpty(SPMicrofeedPostOptions postOptions)
	{
		if (string.IsNullOrWhiteSpace(m_Content) && string.IsNullOrWhiteSpace(m_TemplateContent) && postOptions.MediaLink == null)
		{
			throw new MicrofeedException(SPMicrofeedStatusCode.Invalid_Content_Null_Or_Empty);
		}
		return ValidateContentIsNotEmpty();
	}

	private bool ValidateContentIsNotEmpty()
	{
		if (string.IsNullOrWhiteSpace(m_Content))
		{
			return false;
		}
		return true;
	}

	private void ValidateContentForLengthAndKeyWords()
	{
		string text = ReplaceContentPlaceHolders();
		if (text.Length > Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxContentLength)
		{
			ULS.SendTraceTag(1451231u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MBCProcessor.Ctor, Invalid Content Length : {0}", text.Length);
			throw new MicrofeedException(SPMicrofeedStatusCode.Invalid_Content_Length_Greater_Than_512_Chars);
		}
		string[] array = new string[2] { "{MicrofeedEntity", "{MicrofeedDatalink" };
		string[] array2 = array;
		foreach (string text2 in array2)
		{
			if (-1 != text.IndexOf(text2, StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(1451232u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MBCProcessor.Ctor, Invalid keyWord found in content : {0}", text2);
				throw new MicrofeedException(SPMicrofeedStatusCode.Invalid_KeyWord_Found_In_Content);
			}
		}
	}

	private string ReplaceContentPlaceHolders()
	{
		string text = Content;
		foreach (SPMicrofeedDataLink dataLink in DataLinks)
		{
			if (!string.IsNullOrWhiteSpace(dataLink.PlaceHolderName))
			{
				text = text.Replace(dataLink.PlaceHolderName, dataLink.Name);
			}
		}
		return text;
	}

	private void ResolveDataLinks(SPMicrofeedThread mbThread)
	{
		ResolveUserDataLinks();
		mbThread.Status = ResolveTagDataLinks();
	}

	private SPMicrofeedStatusCode ResolveTagDataLinks()
	{
		ULS.SendTraceTag(2476108u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "MicroblogUtilities:ResolveTagDataLinks");
		List<SPMicrofeedDataLink> tagDataLinks = DataLinks.TagDataLinks;
		TermStore termStore = null;
		bool flag = false;
		SPMicrofeedStatusCode result = SPMicrofeedStatusCode.Success;
		foreach (SPMicrofeedDataLink item in tagDataLinks)
		{
			if (string.IsNullOrWhiteSpace(item.PlaceHolderName) || !Content.Contains(item.PlaceHolderName))
			{
				continue;
			}
			bool flag2 = false;
			if (m_NumTags < Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxTagsPerPost)
			{
				if (item.UniqueId != Guid.Empty)
				{
					AddTagToEntities(item.UniqueId, item.Name);
					flag2 = true;
				}
				else if (SPContext.Current != null && SPContext.Current.Site != null)
				{
					if (termStore == null)
					{
						TaxonomySession taxonomySession = new TaxonomySession(SPContext.Current.Site);
						termStore = taxonomySession.DefaultKeywordsTermStore;
					}
					if (termStore != null && termStore.HashTagsTermSet != null)
					{
						TermCollection terms = termStore.HashTagsTermSet.GetTerms(item.Name, trimUnavailable: false);
						if (terms != null && terms.Count >= 1)
						{
							Term term = terms[0];
							if (term.IsAvailableForTagging)
							{
								item.UniqueId = term.Id;
								AddTagToEntities(term.Id, term.Name);
								flag2 = true;
							}
							else
							{
								result = SPMicrofeedStatusCode.Taxonomy_TagNotAvailabelForTagging;
								ULS.SendTraceTag(2476109u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Tag {0} is not available for tagging", item.Name);
							}
						}
						else
						{
							try
							{
								ULS.SendTraceTag(2476110u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Microfeed - creating hash tag {0}", item.Name);
								if (termStore.HashTagsTermSet.IsOpenForTermCreation)
								{
									Guid guid = Guid.NewGuid();
									Guid guid2 = AddTagToEntities(guid, item.Name);
									if (guid2 != Guid.Empty)
									{
										flag2 = true;
										item.UniqueId = guid2;
									}
									if (flag2 && guid == guid2)
									{
										termStore.HashTagsTermSet.CreateTerm(item.Name, termStore.DefaultLanguage, guid);
										flag = true;
									}
								}
							}
							catch (TermStoreOperationException ex)
							{
								result = SPMicrofeedStatusCode.Taxonomy_TermStoreNotFound;
								ULS.SendTraceTag(2476111u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, ex.ToString());
							}
							catch (Exception ex2)
							{
								ULS.SendTraceTag(2476112u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, ex2.ToString());
								throw new MicrofeedException(SPMicrofeedStatusCode.Taxonomy_TermStoreNotFound, ex2);
							}
						}
					}
					else
					{
						result = SPMicrofeedStatusCode.Taxonomy_TermStoreNotFound;
						ULS.SendTraceTag(2476113u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Monitorable, "Microfeed - cannot connect to taxonomy service");
					}
				}
			}
			if (!flag2)
			{
				Content = Content.Replace(item.PlaceHolderName, item.Name);
				DataLinks.Remove(item);
			}
		}
		if (termStore != null && flag)
		{
			using (new SPMonitoredScope("MBUtilities - server side hashtag creation"))
			{
				termStore.CommitAll();
			}
		}
		ULS.SendTraceTag(2476114u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "Exiting ResolveTagLinks");
		return result;
	}

	private Guid AddTagToEntities(Guid termId, string termName)
	{
		if (!string.IsNullOrEmpty(termName) && m_entities.ContainsKey(termName))
		{
			return m_entities[termName].UniqueID;
		}
		checked
		{
			if (termId != Guid.Empty)
			{
				MicroBlogEntity value = ((m_CurrentUser.UserDictionary != null) ? m_CurrentUser.UserDictionary.LookUpEntity(termId, termName) : new MicroBlogEntity(termId, termName, m_CurrentUser));
				m_entities.Add(termName, value);
				m_NumTags++;
				return termId;
			}
			ULS.SendTraceTag(2482314u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.High, "Trying to add invalid tag entity with Id {0} and name {1}", termId.ToString(), termName);
			return Guid.Empty;
		}
	}

	private void ResolveUserDataLinks()
	{
		if (BulkGetMentionedUsers())
		{
			ValidateAndResolveMentionedUsers();
		}
	}

	private bool BulkGetMentionedUsers()
	{
		bool flag = false;
		List<SPMicrofeedDataLink> userDataLinks = DataLinks.UserDataLinks;
		foreach (SPMicrofeedDataLink item in userDataLinks)
		{
			if (item.DataLinkType == SPMicrofeedDataLinkTypes.User)
			{
				m_CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(item.StringValue);
				flag = true;
			}
		}
		if (flag)
		{
			m_CurrentUser.UserDictionary.LookupUserProfiles(m_CurrentUser.ServiceContext);
			return true;
		}
		return false;
	}

	private void ValidateAndResolveMentionedUsers()
	{
		MicroBlogEntity microBlogEntity = null;
		List<SPMicrofeedDataLink> userDataLinks = DataLinks.UserDataLinks;
		checked
		{
			foreach (SPMicrofeedDataLink item in userDataLinks)
			{
				if (string.IsNullOrWhiteSpace(item.PlaceHolderName))
				{
					continue;
				}
				microBlogEntity = m_CurrentUser.UserDictionary.MBEntityFromEntityIdentifier(item.StringValue);
				bool flag = !MicroBlogEntity.IsNullOrPlaceholder(microBlogEntity);
				if (flag && !microBlogEntity.IsLookedUp)
				{
					flag = false;
				}
				if (flag && !m_entities.ContainsKey(microBlogEntity.AccountName) && m_NumMentions >= Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxMentionsPerReply)
				{
					flag = false;
				}
				if (!flag)
				{
					string newValue = ((!string.IsNullOrEmpty(item.Name)) ? item.Name : item.StringValue);
					Content = Content.Replace(item.PlaceHolderName, newValue);
					DataLinks.Remove(item);
					continue;
				}
				item.Name = microBlogEntity.DisplayName;
				item.UniqueId = microBlogEntity.UniqueID;
				item.UriValue = microBlogEntity.EntityURI;
				item.AccountName = microBlogEntity.AccountName;
				if (Content.Contains(item.PlaceHolderName) && !m_entities.ContainsKey(microBlogEntity.AccountName))
				{
					m_entities.Add(microBlogEntity.AccountName, microBlogEntity);
					m_NumMentions++;
				}
			}
		}
	}
}

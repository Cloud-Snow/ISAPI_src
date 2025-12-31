using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.ServiceModel.Syndication;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents a single atomic activity that is associated with an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> object and that is tracked in an activity feed. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityEvent
{
	private ActivityManager m_objManager;

	private bool m_isNew;

	private bool m_isDirty;

	private bool m_withinFill;

	private bool m_isPublished;

	private long m_ActivityEventId = -1L;

	private Guid m_PartitionId = Guid.Empty;

	private string m_EntityTypeId = string.Empty;

	private long m_EntityId = -1L;

	private long m_ActivityTypeId = -1L;

	private DateTime m_CreationTime = DateTime.UtcNow;

	private DateTime m_LastUpdateTime = DateTime.UtcNow;

	private string m_TemplateVariable = string.Empty;

	private List<Link> m_LinksList;

	private string m_Separator;

	private ActivityTemplateVariable m_ATV;

	private bool m_IsRolledUp;

	private int m_ItemPrivacy = 16;

	/// <summary>Gets the identifier for this ActivityEvent in the social database.</summary>
	public long ActivityEventId
	{
		get
		{
			return m_ActivityEventId;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			m_ActivityEventId = value;
		}
	}

	/// <summary>Gets the partition identifier associated with this ActivityEvent.</summary>
	public Guid PartitionId
	{
		get
		{
			return m_PartitionId;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			m_PartitionId = value;
		}
	}

	/// <summary>Gets the type identifier of the user who published this ActivityEvent.</summary>
	public string EntityTypeId
	{
		get
		{
			return m_EntityTypeId;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			m_EntityTypeId = value;
		}
	}

	/// <summary>Gets the identifier of the user who published this ActivityEvent.</summary>
	public long EntityId
	{
		get
		{
			return m_EntityId;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			m_EntityId = value;
		}
	}

	/// <summary>Gets the type identifier for the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> associated with this <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> object.</summary>
	public long ActivityTypeId
	{
		get
		{
			return m_ActivityTypeId;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			m_ActivityTypeId = value;
		}
	}

	/// <summary>Gets the creation time of this ActivityEvent.</summary>
	public DateTime CreationTime
	{
		get
		{
			return m_CreationTime;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			m_CreationTime = value;
		}
	}

	/// <summary>Gets the DateTime object representing the last time this ActivityEvent was updated.</summary>
	public DateTime LastUpdateTime
	{
		get
		{
			return m_LastUpdateTime;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			if (value.CompareTo(DateTime.UtcNow) <= 0)
			{
				m_LastUpdateTime = value;
			}
			else
			{
				m_LastUpdateTime = DateTime.UtcNow;
			}
		}
	}

	/// <summary>Gets a string value that represents an XML document that contains properties from the <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityTemplateVariable" /> object that can be used as substitution values in a template format that is defined in the <see cref="T:Microsoft.Office.Server.ActivityFeed.SimpleTemplateFormat" /> object.</summary>
	public string TemplateVariable
	{
		get
		{
			return m_TemplateVariable;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			m_TemplateVariable = value;
		}
	}

	/// <summary>Gets a list of hyperlinks that correspond to the ActivityEvent object.</summary>
	public List<Link> LinksList
	{
		get
		{
			if (m_LinksList == null)
			{
				if (ATV.List != null && ATV.List.Items != null)
				{
					m_LinksList = new List<Link>();
					for (int i = 0; i < ATV.List.Items.Length; i = checked(i + 1))
					{
						m_LinksList.Add(ATV.List.Items[i]);
					}
				}
				else
				{
					m_LinksList = new List<Link>();
				}
			}
			return m_LinksList;
		}
		private set
		{
			m_LinksList = value;
			m_isDirty = true;
		}
	}

	/// <summary>Gets or sets a value for displaying instances of this ActivityEvent in a list.</summary>
	public string Separator
	{
		get
		{
			return m_Separator;
		}
		set
		{
			m_Separator = value;
			m_isDirty = true;
		}
	}

	internal ActivityTemplateVariable ATV
	{
		get
		{
			if (m_ATV == null && !string.IsNullOrEmpty(m_TemplateVariable))
			{
				byte[] bytes = m_objManager.Encoding.GetBytes(m_TemplateVariable);
				MemoryStream memoryStream = new MemoryStream(bytes);
				try
				{
					m_ATV = (ActivityTemplateVariable)ActivityTemplateVariable.XmlSerializer.Deserialize(memoryStream);
					PromotePropertiesFromATV();
				}
				catch (Exception e)
				{
					throw new InvalidTemplateVariableException("get", e);
				}
				finally
				{
					memoryStream.Dispose();
				}
			}
			return m_ATV;
		}
		set
		{
			m_ATV = value;
			m_isDirty = true;
		}
	}

	public bool IsRolledUp
	{
		get
		{
			return m_IsRolledUp;
		}
		private set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			m_IsRolledUp = value;
		}
	}

	/// <summary>Gets or sets a value that represents the privacy level of this event. </summary>
	public int ItemPrivacy
	{
		get
		{
			return m_ItemPrivacy;
		}
		set
		{
			if (!m_withinFill)
			{
				m_objManager.ThrowIfNotAdmin();
			}
			m_isDirty = true;
			m_ItemPrivacy = value;
		}
	}

	/// <summary>Gets or sets a value that represents the social entity (for example, user, organization, or group) that owns this activity event.</summary>
	public Entity Owner
	{
		get
		{
			if (ATV != null)
			{
				return ATV.Owner;
			}
			return null;
		}
		set
		{
			if (ATV == null)
			{
				ATV = new ActivityTemplateVariable();
			}
			ATV.Owner = value;
			m_isDirty = true;
		}
	}

	/// <summary>Gets or sets a value for the social entity (for example, user, organization, or group) that publishes this activity event.</summary>
	public Entity Publisher
	{
		get
		{
			if (ATV != null)
			{
				return ATV.Publisher;
			}
			return null;
		}
		set
		{
			if (ATV == null)
			{
				ATV = new ActivityTemplateVariable();
			}
			ATV.Publisher = value;
			m_isDirty = true;
		}
	}

	/// <summary>Gets or sets the DateTime object representing the time when this ActivityEvent was published.</summary>
	public DateTime? PublishDate
	{
		get
		{
			if (ATV != null)
			{
				return ATV.PublishDate;
			}
			return null;
		}
		set
		{
			if (ATV == null)
			{
				ATV = new ActivityTemplateVariable();
			}
			if (value.HasValue)
			{
				ATV.PublishDate = value.Value;
			}
			m_isDirty = true;
		}
	}

	/// <summary>Gets or sets a value for the name of the ActivityEvent object.</summary>
	public string Name
	{
		get
		{
			if (ATV != null)
			{
				return ATV.Name;
			}
			return null;
		}
		set
		{
			if (ATV == null)
			{
				ATV = new ActivityTemplateVariable();
			}
			ATV.Name = value;
			m_isDirty = true;
		}
	}

	/// <summary>Gets or sets a string value that represents this ActivityEvent.</summary>
	public string Value
	{
		get
		{
			if (ATV != null)
			{
				return ATV.Value;
			}
			return null;
		}
		set
		{
			if (ATV == null)
			{
				ATV = new ActivityTemplateVariable();
			}
			ATV.Value = value;
			m_isDirty = true;
		}
	}

	/// <summary>Gets or sets a value that represents a hyperlink corresponding to the activity event.</summary>
	public Link Link
	{
		get
		{
			if (ATV != null)
			{
				return ATV.Link;
			}
			return null;
		}
		set
		{
			if (ATV == null)
			{
				ATV = new ActivityTemplateVariable();
			}
			ATV.Link = value;
			m_isDirty = true;
		}
	}

	/// <summary>Gets or sets a value that represents a hyperlink corresponding to the ActivityEvent.</summary>
	public Link Link2
	{
		get
		{
			if (ATV != null)
			{
				return ATV.Link2;
			}
			return null;
		}
		set
		{
			if (ATV == null)
			{
				ATV = new ActivityTemplateVariable();
			}
			ATV.Link2 = value;
			m_isDirty = true;
		}
	}

	/// <summary>Gets or sets the date associated with this ActivityEvent.</summary>
	public DateTime? DateValue
	{
		get
		{
			if (ATV != null && ATV.DateOnlySpecified)
			{
				return ATV.DateOnly;
			}
			return null;
		}
		set
		{
			if (ATV == null)
			{
				ATV = new ActivityTemplateVariable();
			}
			if (value.HasValue)
			{
				ATV.DateOnly = value.Value;
			}
			m_isDirty = true;
		}
	}

	internal void Initialize(ActivityManager objManager, bool isNew)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		m_objManager = objManager;
		m_isNew = isNew;
		m_PartitionId = m_objManager.PartitionID;
	}

	/// <summary>Releases unmanaged resources associated with this <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> object.</summary>
	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	private void Dispose(bool disposing)
	{
		if (disposing)
		{
			m_objManager = null;
		}
	}

	internal ActivityEvent(ActivityManager objManager, long activityTypeId, string entityTypeId, long entityId, bool isPublished)
	{
		Initialize(objManager, isNew: true);
		m_ActivityTypeId = activityTypeId;
		m_EntityTypeId = entityTypeId;
		m_EntityId = entityId;
		m_isPublished = isPublished;
		m_isDirty = true;
	}

	internal ActivityEvent(ActivityManager objManager, SqlDataReader sqlRecord, bool isPublished)
	{
		Initialize(objManager, isNew: false);
		m_isPublished = isPublished;
		Parse(sqlRecord);
	}

	private void Parse(SqlDataReader sqlRecord)
	{
		m_withinFill = true;
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 0, ref m_PartitionId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 1, ref m_ActivityEventId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 2, ref m_EntityTypeId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 3, ref m_EntityId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 4, ref m_ActivityTypeId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 5, ref m_CreationTime);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 6, ref m_LastUpdateTime);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 7, ref m_TemplateVariable);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlRecord, 8, ref m_IsRolledUp);
		m_withinFill = false;
		m_isDirty = false;
	}

	internal ActivityEvent(ActivityManager objManager, SPMicrofeedPost mfPost, bool isPublished)
	{
		Initialize(objManager, isNew: false);
		m_isPublished = isPublished;
		Parse(mfPost);
	}

	private void Parse(SPMicrofeedPost mfPost)
	{
		try
		{
			ActivityType activityType = m_objManager.ActivityTypes["StatusMessage"];
			MicroBlogEntity author = mfPost.Author;
			string pictureUrl = string.Empty;
			if (author.PictureURI != null)
			{
				pictureUrl = author.PictureURI.ToString();
			}
			MinimalPerson minimalPerson = new MinimalPerson(author.PartitionID, author.RecordID, author.Email, author.DisplayName, author.AccountName, pictureUrl);
			ActivityTemplateVariable activityTemplateVariable = new ActivityTemplateVariable();
			activityTemplateVariable.PublishDate = mfPost.Created.ToUniversalTime();
			activityTemplateVariable.Publisher = minimalPerson.CreateEntity(m_objManager);
			activityTemplateVariable.Owner = minimalPerson.CreateEntity(m_objManager);
			activityTemplateVariable.Value = Microsoft.Office.Server.ActivityFeed.Utilities.CropLongString(mfPost.Content, 200);
			m_ActivityTypeId = activityType.ActivityTypeId;
			m_EntityTypeId = "user";
			m_EntityId = minimalPerson.RecordId;
			m_LastUpdateTime = mfPost.Created.ToUniversalTime();
			m_ATV = activityTemplateVariable;
			m_ItemPrivacy = 1;
			SaveATV();
		}
		catch (MicrofeedException ex)
		{
			ULS.SendTraceTag(897669u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityEvent Parse of SPMicrofeedPost failed, Exception: {0}", ex);
		}
	}

	/// <summary>Static method that creates an ActivityEvent object and associates it with an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> object. </summary>
	/// <param name="objManager">The ActivityManager object that is responsible for gathering this ActivityEvent.</param>
	/// <param name="activityTypeId">The identifier of the ActivityType with which this ActivityEvent is associated. This type defines the display formatting of the event.</param>
	/// <param name="owner">The entity that owns this ActivityEvent.</param>
	/// <param name="publisher">The entity that publishes this ActivityEvent.</param>
	public static ActivityEvent CreateActivityEvent(ActivityManager objManager, long activityTypeId, Entity owner, Entity publisher)
	{
		if (owner == null)
		{
			throw new ArgumentNullException("owner");
		}
		if (publisher == null)
		{
			throw new ArgumentNullException("publisher");
		}
		objManager?.ThrowIfNotAdmin();
		ActivityEvent activityEvent = new ActivityEvent(objManager, activityTypeId, owner.Type, owner.Id, owner.Id == publisher.Id);
		activityEvent.Owner = owner;
		activityEvent.Publisher = publisher;
		return activityEvent;
	}

	internal static ActivityEvent CreateNewPublishedEvent(ActivityManager objManager, long activityTypeId, string entityTypeId, long entityId)
	{
		objManager?.ThrowIfNotAdmin();
		return new ActivityEvent(objManager, activityTypeId, entityTypeId, entityId, isPublished: true);
	}

	internal static ActivityEvent CreateNewConsolidatedEvent(ActivityManager objManager, long activityTypeId, string entityTypeId, long entityId)
	{
		objManager?.ThrowIfNotAdmin();
		return new ActivityEvent(objManager, activityTypeId, entityTypeId, entityId, isPublished: false);
	}

	/// <summary>Do not use. This method is not implemented in the current version of SharePoint Server 2010.</summary>
	/// <param name="objManager"></param>
	/// <param name="entityTypeId"></param>
	/// <param name="entityId"></param>
	/// <param name="minEventTime"></param>
	public static void RemoveOldPublishedEvents(ActivityManager objManager, string entityTypeId, long entityId, DateTime minEventTime)
	{
		objManager?.ThrowIfNotAdmin();
		throw new NotImplementedException();
	}

	/// <summary>Do not use. This method is not implemented in the current version of SharePoint Server 2010.</summary>
	/// <param name="objManager"></param>
	/// <param name="entityTypeId"></param>
	/// <param name="entityId"></param>
	/// <param name="minEventTime"></param>
	public static void RemoveOldConsolidatedEvents(ActivityManager objManager, string entityTypeId, long entityId, DateTime minEventTime)
	{
		objManager?.ThrowIfNotAdmin();
		throw new NotImplementedException();
	}

	/// <summary>Removes and disposes this <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> object.</summary>
	public void Remove()
	{
		m_objManager.ThrowIfNotAdmin();
		if (m_isPublished)
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.DeleteOne(Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingPublished, this, "activityFeed_DeleteActivityEventsPublished", m_objManager);
		}
		else
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.DeleteOne(Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingConsolidated, this, "activityFeed_DeleteActivityEventsConsolidated", m_objManager);
		}
		Dispose();
	}

	/// <summary>Commits any changes to an <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityEvent" /> object to the social database. </summary>
	public void Commit()
	{
		m_objManager.ThrowIfNotAdmin();
		if (!m_isDirty)
		{
			return;
		}
		SaveATV();
		if (m_isNew)
		{
			if (m_isPublished)
			{
				Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingPublished, this, "activityFeed_InsertActivityEventsPublished", m_objManager, isInsert: true);
			}
			else
			{
				Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingConsolidated, this, "activityFeed_InsertActivityEventsConsolidated", m_objManager, isInsert: true);
			}
		}
		else if (m_isPublished)
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingPublished, this, "activityFeed_UpdateActivityEventsPublished", m_objManager, isInsert: false);
		}
		else
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityEventSchema.MappingConsolidated, this, "activityFeed_UpdateActivityEventsConsolidated", m_objManager, isInsert: false);
		}
		m_isNew = false;
		m_isDirty = false;
	}

	internal List<SimpleTemplateFormat> SimpleApplyTemplate(string format, ContentType ct, bool allowCustomFormat)
	{
		if (string.IsNullOrEmpty(format))
		{
			throw new ArgumentNullException("format");
		}
		List<SimpleTemplateFormat> stf = SimpleTemplateFormat.SimpleParse(format);
		SimpleApplyTemplate(ref stf, ct, allowCustomFormat);
		return stf;
	}

	internal void SimpleApplyTemplate(ref List<SimpleTemplateFormat> stf, ContentType ct, bool allowCustomFormat)
	{
		if (stf == null)
		{
			throw new ArgumentNullException("stf");
		}
		for (int i = 0; i < stf.Count; i = checked(i + 1))
		{
			if (stf[i] == null)
			{
				throw new InvalidTemplateException("SimpleTemplateFormat at index " + i.ToString((IFormatProvider)m_objManager.CultureInfo.GetFormat(typeof(NumberFormatInfo))));
			}
			if (string.IsNullOrEmpty(stf[i].Tag) || !string.IsNullOrEmpty(stf[i].Literal))
			{
				continue;
			}
			string text = null;
			if (ActivityTemplateVariable.TagHandlers.ContainsKey(stf[i].Tag))
			{
				text = ActivityTemplateVariable.TagHandlers[stf[i].Tag](stf[i].Tag, ATV, ct, m_objManager.CultureInfo);
			}
			else if (allowCustomFormat)
			{
				try
				{
					ActivityManager.TagSerializer tagSerializer = m_objManager[stf[i].Tag];
					if (tagSerializer != null)
					{
						string text2 = tagSerializer(stf[i].Tag, ATV, ct, m_objManager.CultureInfo);
						if (!string.IsNullOrEmpty(text2))
						{
							text = text2;
						}
					}
				}
				catch (Exception ex)
				{
					text = null;
					ULS.SendTraceTag(1714911588u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in ActivityEvent.SimpleApplyTemplate(): {0}", ex);
				}
			}
			if (!string.IsNullOrEmpty(text))
			{
				stf[i].Literal = text;
			}
		}
	}

	internal string SimpleSerializeTemplate(List<SimpleTemplateFormat> stf, ContentType ct, bool allowCustomFormat)
	{
		if (stf == null)
		{
			throw new ArgumentNullException("stf");
		}
		StringBuilder stringBuilder = new StringBuilder(string.Empty);
		for (int i = 0; i < stf.Count; i = checked(i + 1))
		{
			if (!string.IsNullOrEmpty(stf[i].Literal))
			{
				stringBuilder.Append(stf[i].Literal);
			}
			else
			{
				if (!allowCustomFormat || string.IsNullOrEmpty(stf[i].Tag))
				{
					continue;
				}
				ActivityManager.TagSerializer tagSerializer = m_objManager[stf[i].Tag];
				if (tagSerializer != null)
				{
					string value = tagSerializer(stf[i].Tag, ATV, ct, m_objManager.CultureInfo);
					if (!string.IsNullOrEmpty(value))
					{
						stringBuilder.Append(value);
					}
				}
			}
		}
		return stringBuilder.ToString();
	}

	/// <summary>Creates a new syndication item and fills in its main properties.</summary>
	/// <param name="myActivityType">The ActivityType associated with this feed item.</param>
	/// <param name="myActivityTemplate">The ActivityTemplate that defines display formatting for events in the feed item.</param>
	/// <param name="ct">The ContentType associated with this feed item.</param>
	public SyndicationItem CreateSyndicationItem(ActivityType myActivityType, ActivityTemplate myActivityTemplate, ContentType ct)
	{
		if (myActivityType == null)
		{
			throw new ArgumentNullException("myActivityType");
		}
		if (ActivityTypeId != myActivityType.ActivityTypeId)
		{
			throw new InvalidTypeException("CreateSyndicationItem");
		}
		if (myActivityTemplate == null)
		{
			throw new ArgumentNullException("myActivityTemplate");
		}
		if (ActivityTypeId != myActivityTemplate.ActivityTypeId)
		{
			throw new InvalidTemplateException("CreateSyndicationItem");
		}
		SyndicationItem syndicationItem = new SyndicationItem();
		syndicationItem.Id = ActivityEventId.ToString((IFormatProvider)m_objManager.CultureInfo.GetFormat(typeof(NumberFormatInfo)));
		syndicationItem.BaseUri = new Uri(Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(m_objManager.UserProfileManager.MySiteHostUrl));
		syndicationItem.PublishDate = CreationTime;
		syndicationItem.LastUpdatedTime = new DateTimeOffset(LastUpdateTime);
		bool flag = false;
		try
		{
			if (ATV.Publisher != null)
			{
				SyndicationPerson item = ATV.Publisher.CreateSyndicationPerson();
				syndicationItem.Authors.Add(item);
				flag = true;
			}
			else
			{
				MinimalPerson minimalPerson = new MinimalPerson(m_objManager.PartitionID, m_objManager.CurrentUserId, (!string.IsNullOrEmpty(m_objManager.CurrentUserEmail)) ? m_objManager.CurrentUserEmail : m_objManager.CurrentUserName, m_objManager.CurrentUserEmail, m_objManager.CurrentUserName, null);
				SyndicationPerson item2 = minimalPerson.CreateEntity(m_objManager).CreateSyndicationPerson();
				syndicationItem.Authors.Add(item2);
				flag = true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698183032u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityEvents::CreateSyndicationItem, Exception: foundPublisher {0}: {1}", flag.ToString(), ex);
		}
		string text = null;
		text = myActivityType.ActivityTypeDisplayName;
		syndicationItem.Title = SyndicationContent.CreatePlaintextContent(text);
		syndicationItem.ElementExtensions.Add("ActivityType", "AF", myActivityType.ActivityTypeName);
		string text2 = null;
		string titleDisplayFormat = myActivityTemplate.TitleDisplayFormat;
		if (!string.IsNullOrEmpty(titleDisplayFormat))
		{
			try
			{
				List<SimpleTemplateFormat> list = null;
				list = SimpleApplyTemplate(titleDisplayFormat, ct, allowCustomFormat: false);
				text2 = SimpleSerializeTemplate(list, ct, allowCustomFormat: false);
				if (ct == ContentType.PlainText)
				{
					syndicationItem.Summary = SyndicationContent.CreatePlaintextContent(text2);
				}
				else
				{
					syndicationItem.Summary = SyndicationContent.CreateHtmlContent(text2);
				}
			}
			catch
			{
				syndicationItem.Summary = syndicationItem.Title;
				text2 = text;
			}
		}
		else
		{
			syndicationItem.Summary = syndicationItem.Title;
			text2 = text;
		}
		syndicationItem.Content = syndicationItem.Summary;
		try
		{
			if (!string.IsNullOrEmpty(titleDisplayFormat))
			{
				syndicationItem.ElementExtensions.Add("Template", "AF", titleDisplayFormat);
			}
			ATV.CreateElementExtensions(syndicationItem);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1714911589u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception in ActivityEvent.CreateSyndicationItem(): {0}", ex2);
		}
		return syndicationItem;
	}

	/// <summary>Creates a new feed item and fills in its main properties.</summary>
	/// <param name="activityTypes">A collection of <see cref="T:Microsoft.Office.Server.ActivityFeed.ActivityType" /> objects associated with this feed item.</param>
	/// <param name="ct">The ContentType associated with this feed item.</param>
	public SyndicationItem CreateSyndicationItem(ActivityTypesCollection activityTypes, ContentType ct)
	{
		if (activityTypes == null)
		{
			throw new ArgumentNullException("activityTypes");
		}
		ActivityType activityType = activityTypes[ActivityTypeId];
		if (activityType == null)
		{
			throw new NotFoundActivityTypeException("CreateItemFeed");
		}
		if (activityType.ActivityTemplates == null)
		{
			throw new NotFoundActivityTemplateException("CreateItemFeed");
		}
		ActivityTemplate activityTemplate = activityType.ActivityTemplates[ActivityTemplatesCollection.CreateKey(IsRolledUp)];
		if (activityTemplate == null)
		{
			throw new InvalidTemplateException("CreateItemFeed, " + m_objManager.CultureName);
		}
		return CreateSyndicationItem(activityType, activityTemplate, ct);
	}

	private void PromotePropertiesFromATV()
	{
		if (m_ATV != null)
		{
			m_LastUpdateTime = m_ATV.PublishDate;
			if (m_ATV.List != null && m_ATV.List.Items != null && m_ATV.List.Items.Length > 0)
			{
				m_IsRolledUp = true;
			}
			else
			{
				m_IsRolledUp = false;
			}
		}
	}

	internal void SaveATV()
	{
		MemoryStream memoryStream = new MemoryStream();
		try
		{
			if (m_ATV != null)
			{
				if (m_LinksList != null)
				{
					Link[] array = new Link[m_LinksList.Count];
					m_LinksList.CopyTo(array);
					m_ATV.List = new List();
					m_ATV.List.Items = array;
					m_ATV.List.Separator = Separator;
				}
				if (LastUpdateTime.CompareTo(m_ATV.PublishDate) > 0)
				{
					m_ATV.PublishDate = m_LastUpdateTime;
				}
				ActivityTemplateVariable.XmlSerializer.Serialize(memoryStream, m_ATV);
				if (memoryStream.Length >= 4000)
				{
					throw new ActivityFeedLimitOverflowException(memoryStream.Length.ToString((IFormatProvider)m_objManager.CultureInfo.GetFormat(typeof(NumberFormatInfo))));
				}
				byte[] bytes = memoryStream.ToArray();
				m_TemplateVariable = m_objManager.Encoding.GetString(bytes);
				PromotePropertiesFromATV();
			}
		}
		catch (Exception e)
		{
			throw new InvalidTemplateVariableException("set", e);
		}
		finally
		{
			memoryStream.Dispose();
		}
	}
}

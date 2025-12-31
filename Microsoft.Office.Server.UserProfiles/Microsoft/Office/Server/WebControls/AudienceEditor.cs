using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Xml;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Provides a text control along with the audience picker used to enter and resolve audience names.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[ValidationProperty("Audiences")]
public class AudienceEditor : EntityEditorWithPicker, IToolPaneControl
{
	/// <summary>Specifies the enumeration that defines the values that can be used to configure how the <see cref="T:Microsoft.Office.Server.WebControls.AudienceEditor" /> control behaves.</summary>
	[Flags]
	public enum AudienceType
	{
		/// <summary>Global rules-based audience.</summary>
		GlobalAudience = 1,
		/// <summary>A distribution list.</summary>
		DL = 2,
		/// <summary>A SharePoint group.</summary>
		SharePointGroup = 4
	}

	[StructLayout(LayoutKind.Sequential, Size = 1)]
	internal struct AudienceInfo
	{
		public const string ID = "ID";

		public const string Type = "Type";

		public const string DisplayName = "DisplayName";

		public const string MailNickname = "MailNickname";

		public const string Description = "Description";

		public const string TotalMembers = "TotalMembers";
	}

	internal const char CustomPropertySeparator = ';';

	private Hashtable moreMatches = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));

	private string viewStateTypes = "_$Types$_";

	private string m_strApplicationId;

	private string viewStateMaxResolved = "_$MaxResolved$_";

	/// <summary>Specifies the default value of the max resolved entities field, which is 20.</summary>
	protected int DefaultMaxResolvedEntities = 20;

	private bool ExpectExactMatch { get; set; }

	/// <summary>Gets or sets the types of audiences that the editor supports.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.WebControls.AudienceEditor.AudienceType" /> object that represents the supported audience types.</returns>
	public AudienceType Types
	{
		get
		{
			if (ViewState[viewStateTypes] == null)
			{
				return AudienceType.GlobalAudience;
			}
			return (AudienceType)ViewState[viewStateTypes];
		}
		set
		{
			ViewState[viewStateTypes] = value;
			UpdateCustomProperty();
		}
	}

	internal string ApplicationID
	{
		get
		{
			if (m_strApplicationId == null && SPContext.Current.Site.WebApplication.IsAdministrationWebApplication && SPRequestParameterUtility.HasParameter(HttpContext.Current.Request, "ApplicationID"))
			{
				m_strApplicationId = SPRequestParameterUtility.GetValueCheckType<Guid>(HttpContext.Current.Request, "ApplicationID");
			}
			return m_strApplicationId;
		}
		set
		{
			m_strApplicationId = value;
		}
	}

	/// <summary>Gets or sets the maximum number of audiences that can be picked using the editor.</summary>
	/// <returns>The <see cref="T:System.Int32" /> object that represents the maximum number of audiences that can be picked using the editor.</returns>
	public int MaxResolvedEntities
	{
		get
		{
			if (ViewState[viewStateMaxResolved] == null)
			{
				return DefaultMaxResolvedEntities;
			}
			return (int)ViewState[viewStateMaxResolved];
		}
		set
		{
			if (value > 0)
			{
				ViewState[viewStateMaxResolved] = value;
				return;
			}
			throw new ArgumentOutOfRangeException("MaxResolvedEntities", value, StringResourceManager.GetString("Exception_AuciencePicker_MaxResolvedEntities_LTEZero"));
		}
	}

	/// <summary>Gets or sets the collection string of the IDs of the selected audiences that include the global audience IDs, the distribution list names, and the SharePoint group IDs.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents a collection string of the IDs of the selected audiences that include the global audience IDs, the distribution list names, and the SharePoint group IDs.</returns>
	public string Text
	{
		get
		{
			Validate();
			return AudienceManager.GetAudienceIDsAsText(GetSelectedAudienceIDsStringArray(AudienceType.GlobalAudience), GetSelectedAudienceIDsStringArray(AudienceType.DL), GetSelectedAudienceIDsStringArray(AudienceType.SharePointGroup));
		}
		set
		{
			SetAudiences(value);
		}
	}

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy CurrentUserProfileApplicationProxy
	{
		get
		{
			if (SPContext.Current.Site.WebApplication.IsAdministrationWebApplication && ApplicationID != null)
			{
				Guid guid = new Guid(ApplicationID);
				Microsoft.Office.Server.Administration.UserProfileService value = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
				if (value != null)
				{
					foreach (Microsoft.Office.Server.Administration.UserProfileApplication application in value.Applications)
					{
						if (guid == application.Id)
						{
							return Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(application);
						}
					}
				}
			}
			return Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(SPServiceContext.Current);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.WebControls.AudienceEditor" /> class.</summary>
	public AudienceEditor()
	{
		base.PickerDialogType = typeof(AudiencePickerDialog);
		base.Title = StringResourceManager.GetString("AudienceEditorTitle");
		base.CheckButtonImageName = "/_layouts/images/checkaudience.gif";
	}

	/// <summary>Validates the specified audience.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.WebControls.PickerEntity" /> object that represents the validated audience.</returns>
	/// <param name="entity">The <see cref="T:Microsoft.SharePoint.WebControls.PickerEntity" /> object that represents the audience to be validated.</param>
	public override PickerEntity ValidateEntity(PickerEntity entity)
	{
		return ValidateEntity(entity, Types);
	}

	/// <summary>Queries the matching audiences with the unresolved text, and returns an array of matching entities.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.WebControls.PickerEntity" /> object that represents the array of the entities that match the unresolved text.</returns>
	/// <param name="unresolvedText">The <see cref="T:System.String" /> object that represents the unresolved text.</param>
	protected override PickerEntity[] ResolveErrorBySearch(string unresolvedText)
	{
		return (PickerEntity[])moreMatches[unresolvedText];
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Init" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data. 
	/// </param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		UpdateCustomProperty();
	}

	private PickerEntity ValidateEntity(PickerEntity entity, AudienceType types)
	{
		if (entity.IsResolved)
		{
			return entity;
		}
		try
		{
			int maxResolvedEntities = MaxResolvedEntities;
			SortedList sortedList = new SortedList();
			if ((types & (AudienceType.GlobalAudience | AudienceType.DL)) > (AudienceType)0)
			{
				QueryRuleBasedAudienceAndDL(entity.Key, types, sortedList, maxResolvedEntities);
			}
			maxResolvedEntities = checked(maxResolvedEntities - sortedList.Count);
			if ((types & AudienceType.SharePointGroup) > (AudienceType)0 && maxResolvedEntities > 0)
			{
				QuerySharepointGroup(entity.Key, sortedList, maxResolvedEntities);
			}
			if (sortedList.Count == 0)
			{
				entity.Description = StringResourceManager.GetString("AudiencePickerEntryNotFound");
			}
			else if (1 == sortedList.Count)
			{
				entity = (PickerEntity)sortedList.GetByIndex(0);
			}
			else
			{
				if (PreferContentEditableDiv)
				{
					entity.Description = StringResourceManager.GetString("AudiencePickerMoreResultsReturned");
				}
				else if (IsIE55Plus())
				{
					entity.Description = StringResourceManager.GetString("AudiencePickerMoreResultsReturned");
				}
				else
				{
					entity.Description = StringResourceManager.GetString("AudiencePickerMoreResultsReturnedDownLevel");
				}
				PickerEntity[] array = (PickerEntity[])Array.CreateInstance(typeof(PickerEntity), sortedList.Count);
				sortedList.Values.CopyTo(array, 0);
				moreMatches[entity.Key] = array;
			}
		}
		catch (Exception ex)
		{
			entity.Description = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("AudiencePickerEntryValidationError"), new object[1] { ex.Message });
			return entity;
		}
		return entity;
	}

	internal object[] GetSelectedAudienceIDs(AudienceType targetTypes)
	{
		ArrayList arrayList = new ArrayList();
		foreach (PickerEntity entity in base.Entities)
		{
			if (!entity.IsResolved)
			{
				continue;
			}
			int num = int.Parse((string)entity.EntityData["Type"], CultureInfo.InvariantCulture);
			if (((uint)num & (uint)targetTypes) != 0)
			{
				switch (targetTypes)
				{
				case AudienceType.GlobalAudience:
					arrayList.Add(new Guid(entity.Key));
					continue;
				case AudienceType.DL:
					arrayList.Add(entity.Key);
					continue;
				case AudienceType.SharePointGroup:
					arrayList.Add(entity.Key);
					continue;
				}
				ULS.SendTraceTag(1869375594u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "AudiencePicker:GetSelectedAudienceIDs(): Unknown audience Type: {0} within resolved entity: {1}. ", new object[2] { num, entity.Key }));
			}
		}
		return arrayList.ToArray();
	}

	internal string[] GetSelectedAudienceIDsStringArray(AudienceType targetTypes)
	{
		ArrayList arrayList = new ArrayList();
		foreach (PickerEntity entity in base.Entities)
		{
			if (entity.IsResolved)
			{
				int num = int.Parse((string)entity.EntityData["Type"], CultureInfo.InvariantCulture);
				if (((uint)num & (uint)targetTypes) != 0)
				{
					arrayList.Add(entity.Key);
				}
			}
		}
		return (string[])arrayList.ToArray(typeof(string));
	}

	private void SetAudiences(string text)
	{
		if (base.Validated)
		{
			return;
		}
		if (string.IsNullOrEmpty(text))
		{
			base.Entities.Clear();
			return;
		}
		ArrayList arrayList = new ArrayList();
		string[] globalAudienceIDs = null;
		string[] dlDistinguishedNames = null;
		string[] sharePointGroupNames = null;
		AudienceManager.GetAudienceIDsFromText(text, out globalAudienceIDs, out dlDistinguishedNames, out sharePointGroupNames);
		string[] array = globalAudienceIDs;
		foreach (string key in array)
		{
			PickerEntity pickerEntity = new PickerEntity();
			pickerEntity.Key = key;
			arrayList.Add(ValidateEntity(pickerEntity, AudienceType.GlobalAudience));
		}
		string[] array2 = dlDistinguishedNames;
		foreach (string key2 in array2)
		{
			PickerEntity pickerEntity2 = new PickerEntity();
			pickerEntity2.Key = key2;
			arrayList.Add(ValidateEntity(pickerEntity2, AudienceType.DL));
		}
		bool expectExactMatch = ExpectExactMatch;
		ExpectExactMatch = true;
		string[] array3 = sharePointGroupNames;
		foreach (string key3 in array3)
		{
			PickerEntity pickerEntity3 = new PickerEntity();
			pickerEntity3.Key = key3;
			arrayList.Add(ValidateEntity(pickerEntity3, AudienceType.SharePointGroup));
		}
		ExpectExactMatch = expectExactMatch;
		UpdateEntities(arrayList);
	}

	private void QueryRuleBasedAudienceAndDL(string text, AudienceType types, SortedList searchResult, int maxResolved)
	{
		if (searchResult == null)
		{
			throw new ArgumentNullException("searchResult");
		}
		int total = 0;
		SearchAudienceAndDL(CurrentUserProfileApplicationProxy, text, types, 0, maxResolved, searchResult, out total);
	}

	private void QuerySharepointGroup(string text, SortedList searchResult, int maxResolved)
	{
		if (searchResult == null)
		{
			throw new ArgumentNullException("searchResult");
		}
		int total = 0;
		if (ExpectExactMatch && searchResult.Count == 0)
		{
			SearchSharePointGroup(text, exactMatchOnly: true, 0, maxResolved, searchResult, out total);
			if (total == 1)
			{
				return;
			}
			searchResult.Clear();
		}
		SearchSharePointGroup(text, exactMatchOnly: false, 0, maxResolved, searchResult, out total);
	}

	private void UpdateCustomProperty()
	{
		base.CustomProperty = Types.ToString();
		if (!string.IsNullOrEmpty(ApplicationID))
		{
			base.CustomProperty = base.CustomProperty + ';' + ApplicationID;
		}
	}

	internal static PickerEntity GetEntityFromSPGroup(SPGroup group, string description)
	{
		if (group == null)
		{
			throw new ArgumentNullException("group");
		}
		string text = SafeHtmlWrapper.StripHtmlToPlainText(description);
		PickerEntity pickerEntity = new PickerEntity();
		pickerEntity.IsResolved = true;
		pickerEntity.Key = group.Name;
		pickerEntity.DisplayText = group.Name;
		pickerEntity.Description = text;
		pickerEntity.EntityData.Clear();
		pickerEntity.EntityData.Add("Type", 4.ToString(CultureInfo.InvariantCulture));
		pickerEntity.EntityData.Add("Description", text);
		pickerEntity.EntityData.Add("MailNickname", string.Empty);
		if (group.CanCurrentUserViewMembership)
		{
			pickerEntity.EntityData.Add("TotalMembers", group.Users.Count.ToString(CultureInfo.InvariantCulture));
		}
		else
		{
			pickerEntity.EntityData.Add("TotalMembers", string.Empty);
		}
		return pickerEntity;
	}

	internal static PickerEntity GetEntityFromDataReader(IDataReader reader)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("users");
		}
		PickerEntity pickerEntity = new PickerEntity();
		pickerEntity.IsResolved = true;
		pickerEntity.Key = reader["AudienceID"].ToString();
		pickerEntity.DisplayText = (Convert.IsDBNull(reader["AudienceName"]) ? pickerEntity.Key : (reader["AudienceName"] as string).Trim());
		pickerEntity.DisplayText = ((pickerEntity.DisplayText.Length == 0) ? pickerEntity.Key : pickerEntity.DisplayText);
		pickerEntity.Description = reader["Description"] as string;
		pickerEntity.EntityData.Clear();
		pickerEntity.EntityData.Add("Type", ((int)(AudienceType)reader["Type"]).ToString(CultureInfo.InvariantCulture));
		pickerEntity.EntityData.Add("Description", reader["Description"] as string);
		pickerEntity.EntityData.Add("MailNickname", reader["MailNickname"] as string);
		pickerEntity.EntityData.Add("TotalMembers", reader["TotalMembers"].ToString());
		return pickerEntity;
	}

	internal static string GetSortedIndexText(PickerEntity entity)
	{
		return entity.DisplayText + entity.Key;
	}

	internal static void SearchAudienceAndDL(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, string searchText, AudienceType types, int pageIndex, int pageSize, SortedList sortedResult, out int total)
	{
		if (searchText == null)
		{
			throw new ArgumentException(StringResourceManager.GetString("AudiencePickerNoSearchTextError"), "searchText");
		}
		if (sortedResult == null)
		{
			throw new ArgumentNullException("sortedResult");
		}
		total = 0;
		Guid rawPartitionID = userProfileApplicationProxy.GetRawPartitionID(SPServiceContext.Current.SiteSubscriptionId);
		Guid guid = rawPartitionID;
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = userProfileApplicationProxy.GetProfileDatabaseSqlSession(guid, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.Audience_SearchAudienceAndDL);
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = guid;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@SearchString", SqlDbType.NVarChar, 250).Value = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.SafeSqlLikeClauseLiteral(searchText, encodeApostrophe: false);
		sqlCommand.Parameters.Add("@SearchStringUnEncoded", SqlDbType.NVarChar, 250).Value = searchText;
		sqlCommand.Parameters.Add("@AudienceType", SqlDbType.Int).Value = (int)types;
		sqlCommand.Parameters.Add("@PageIndex", SqlDbType.Int).Value = pageIndex;
		sqlCommand.Parameters.Add("@PageSize", SqlDbType.Int).Value = pageSize;
		try
		{
			sqlCommand.Parameters.Add("@AudienceGuid", SqlDbType.UniqueIdentifier).Value = new Guid(searchText);
		}
		catch (FormatException)
		{
		}
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@TotalRowCount", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		List<PickerEntity> list = new List<PickerEntity>();
		using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
		{
			while (sqlDataReader.Read())
			{
				PickerEntity entityFromDataReader = GetEntityFromDataReader(sqlDataReader);
				list.Add(entityFromDataReader);
				if (entityFromDataReader.DisplayText.Equals(searchText, StringComparison.OrdinalIgnoreCase))
				{
					string sortedIndexText = GetSortedIndexText(entityFromDataReader);
					if (!sortedResult.ContainsKey(sortedIndexText))
					{
						sortedResult.Add(sortedIndexText, entityFromDataReader);
					}
					total = 1;
					return;
				}
			}
		}
		foreach (PickerEntity item in list)
		{
			string sortedIndexText2 = GetSortedIndexText(item);
			if (!sortedResult.ContainsKey(sortedIndexText2))
			{
				sortedResult.Add(sortedIndexText2, item);
			}
		}
		total = (int)sqlCommand.Parameters["@TotalRowCount"].Value;
	}

	internal static void SearchSharePointGroup(string searchText, bool exactMatchOnly, int pageIndex, int pageSize, SortedList sortedResult, out int total)
	{
		if (searchText == null)
		{
			throw new ArgumentException(StringResourceManager.GetString("AudiencePickerNoSearchTextError"), "searchText");
		}
		if (sortedResult == null)
		{
			throw new ArgumentNullException("sortedResult");
		}
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		SPGroupCollection siteGroups = contextWeb.SiteGroups;
		SPQuery sPQuery = new SPQuery();
		if (exactMatchOnly)
		{
			sPQuery.Query = "<Where><And><Eq><FieldRef Name=\"ContentType\"></FieldRef><Value Type=\"Text\">SharePointGroup</Value></Eq><Eq><FieldRef Name=\"Name\"></FieldRef>" + EncodeSearchTextWithinValue(searchText) + "</Eq></And></Where>";
		}
		else
		{
			sPQuery.Query = "<Where><And><Eq><FieldRef Name=\"ContentType\"></FieldRef><Value Type=\"Text\">SharePointGroup</Value></Eq><Or><BeginsWith><FieldRef Name=\"Name\"></FieldRef>" + EncodeSearchTextWithinValue(searchText) + "</BeginsWith><Contains><FieldRef Name=\"Notes\"></FieldRef>" + EncodeSearchTextWithinValue(searchText) + "</Contains></Or></And></Where><OrderBy><FieldRef Name=\"Name\" Ascending=\"TRUE\"></FieldRef></OrderBy>";
		}
		sPQuery.RowLimit = checked((uint)pageSize);
		SPListItemCollection items = contextWeb.SiteUserInfoList.GetItems(sPQuery);
		total = 0;
		if (items == null || items.Count <= 0)
		{
			return;
		}
		total = items.Count;
		foreach (SPListItem item in items)
		{
			SPGroup byID = siteGroups.GetByID((int)item["ID"]);
			string text = (string)item["Notes"];
			if (text == null)
			{
				text = string.Empty;
			}
			PickerEntity entityFromSPGroup = GetEntityFromSPGroup(byID, text);
			sortedResult.Add(entityFromSPGroup.DisplayText, entityFromSPGroup);
		}
	}

	internal static string EncodeSearchTextWithinValue(string searchText)
	{
		StringWriter stringWriter = null;
		XmlTextWriter xmlTextWriter = null;
		string text = null;
		try
		{
			stringWriter = new StringWriter(new StringBuilder(), CultureInfo.InvariantCulture);
			xmlTextWriter = new XmlTextWriter(stringWriter);
			xmlTextWriter.WriteStartElement("Value");
			xmlTextWriter.WriteAttributeString("Type", "Text");
			xmlTextWriter.WriteValue(searchText);
			xmlTextWriter.WriteEndElement();
			return stringWriter.GetStringBuilder().ToString();
		}
		finally
		{
			xmlTextWriter?.Close();
			stringWriter?.Close();
		}
	}
}

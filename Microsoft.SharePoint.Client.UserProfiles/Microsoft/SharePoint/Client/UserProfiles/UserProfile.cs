using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.UserProfile", ServerTypeId = "{a3b3b313-df8c-4192-b623-57b8fa3872d9}")]
public class UserProfile : ClientObject
{
	[Remote]
	public string AccountName
	{
		get
		{
			CheckUninitializedProperty("AccountName");
			return (string)base.ObjectData.Properties["AccountName"];
		}
	}

	[Remote]
	public string DisplayName
	{
		get
		{
			CheckUninitializedProperty("DisplayName");
			return (string)base.ObjectData.Properties["DisplayName"];
		}
		set
		{
			base.ObjectData.Properties["DisplayName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DisplayName", value));
			}
		}
	}

	[Remote]
	public FollowedContent FollowedContent
	{
		get
		{
			FollowedContent followedContent;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("FollowedContent", out var value))
			{
				followedContent = (FollowedContent)value;
			}
			else
			{
				followedContent = new FollowedContent(base.Context, new ObjectPathProperty(base.Context, base.Path, "FollowedContent"));
				base.ObjectData.ClientObjectProperties["FollowedContent"] = followedContent;
			}
			return followedContent;
		}
	}

	[Remote]
	public string FollowPersonalSiteUrl
	{
		get
		{
			CheckUninitializedProperty("FollowPersonalSiteUrl");
			return (string)base.ObjectData.Properties["FollowPersonalSiteUrl"];
		}
	}

	[Remote]
	public bool IsPeopleListPublic
	{
		get
		{
			CheckUninitializedProperty("IsPeopleListPublic");
			return (bool)base.ObjectData.Properties["IsPeopleListPublic"];
		}
	}

	[Remote]
	public bool IsPrivacySettingOn
	{
		get
		{
			CheckUninitializedProperty("IsPrivacySettingOn");
			return (bool)base.ObjectData.Properties["IsPrivacySettingOn"];
		}
	}

	[Remote]
	public bool IsSelf
	{
		get
		{
			CheckUninitializedProperty("IsSelf");
			return (bool)base.ObjectData.Properties["IsSelf"];
		}
	}

	[Remote]
	public string JobTitle
	{
		get
		{
			CheckUninitializedProperty("JobTitle");
			return (string)base.ObjectData.Properties["JobTitle"];
		}
	}

	[Remote]
	public int MySiteFirstRunExperience
	{
		get
		{
			CheckUninitializedProperty("MySiteFirstRunExperience");
			return (int)base.ObjectData.Properties["MySiteFirstRunExperience"];
		}
		set
		{
			base.ObjectData.Properties["MySiteFirstRunExperience"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MySiteFirstRunExperience", value));
			}
		}
	}

	[Remote]
	public string MySiteHostUrl
	{
		get
		{
			CheckUninitializedProperty("MySiteHostUrl");
			return (string)base.ObjectData.Properties["MySiteHostUrl"];
		}
	}

	[Remote]
	public int O15FirstRunExperience
	{
		get
		{
			CheckUninitializedProperty("O15FirstRunExperience");
			return (int)base.ObjectData.Properties["O15FirstRunExperience"];
		}
		set
		{
			base.ObjectData.Properties["O15FirstRunExperience"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "O15FirstRunExperience", value));
			}
		}
	}

	[Remote]
	public Site PersonalSite
	{
		get
		{
			Site site;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("PersonalSite", out var value))
			{
				site = (Site)value;
			}
			else
			{
				site = new Site(base.Context, new ObjectPathProperty(base.Context, base.Path, "PersonalSite"));
				base.ObjectData.ClientObjectProperties["PersonalSite"] = site;
			}
			return site;
		}
	}

	[Remote]
	public PersonalSiteCapabilities PersonalSiteCapabilities
	{
		get
		{
			CheckUninitializedProperty("PersonalSiteCapabilities");
			return (PersonalSiteCapabilities)base.ObjectData.Properties["PersonalSiteCapabilities"];
		}
	}

	[Remote]
	public string PersonalSiteFirstCreationError
	{
		get
		{
			CheckUninitializedProperty("PersonalSiteFirstCreationError");
			return (string)base.ObjectData.Properties["PersonalSiteFirstCreationError"];
		}
	}

	[Remote]
	public DateTime PersonalSiteFirstCreationTime
	{
		get
		{
			CheckUninitializedProperty("PersonalSiteFirstCreationTime");
			return (DateTime)base.ObjectData.Properties["PersonalSiteFirstCreationTime"];
		}
	}

	[Remote]
	public PersonalSiteInstantiationState PersonalSiteInstantiationState
	{
		get
		{
			CheckUninitializedProperty("PersonalSiteInstantiationState");
			return (PersonalSiteInstantiationState)base.ObjectData.Properties["PersonalSiteInstantiationState"];
		}
	}

	[Remote]
	public DateTime PersonalSiteLastCreationTime
	{
		get
		{
			CheckUninitializedProperty("PersonalSiteLastCreationTime");
			return (DateTime)base.ObjectData.Properties["PersonalSiteLastCreationTime"];
		}
	}

	[Remote]
	public int PersonalSiteNumberOfRetries
	{
		get
		{
			CheckUninitializedProperty("PersonalSiteNumberOfRetries");
			return (int)base.ObjectData.Properties["PersonalSiteNumberOfRetries"];
		}
	}

	[Remote]
	public bool PictureImportEnabled
	{
		get
		{
			CheckUninitializedProperty("PictureImportEnabled");
			return (bool)base.ObjectData.Properties["PictureImportEnabled"];
		}
		set
		{
			base.ObjectData.Properties["PictureImportEnabled"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PictureImportEnabled", value));
			}
		}
	}

	[Remote]
	public string PictureUrl
	{
		get
		{
			CheckUninitializedProperty("PictureUrl");
			return (string)base.ObjectData.Properties["PictureUrl"];
		}
	}

	[Remote]
	public string PublicUrl
	{
		get
		{
			CheckUninitializedProperty("PublicUrl");
			return (string)base.ObjectData.Properties["PublicUrl"];
		}
	}

	[Remote]
	public string SipAddress
	{
		get
		{
			CheckUninitializedProperty("SipAddress");
			return (string)base.ObjectData.Properties["SipAddress"];
		}
	}

	[Remote]
	public string UrlToCreatePersonalSite
	{
		get
		{
			CheckUninitializedProperty("UrlToCreatePersonalSite");
			return (string)base.ObjectData.Properties["UrlToCreatePersonalSite"];
		}
	}

	public void CreatePersonalSite()
	{
		CreatePersonalSite(0);
	}

	public void CreatePersonalSiteEnque()
	{
		CreatePersonalSiteEnque(isInteractive: false);
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserProfile(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "AccountName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AccountName"] = reader.ReadString();
			break;
		case "DisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayName"] = reader.ReadString();
			break;
		case "FollowedContent":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("FollowedContent", FollowedContent, reader);
			FollowedContent.FromJson(reader);
			break;
		case "FollowPersonalSiteUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FollowPersonalSiteUrl"] = reader.ReadString();
			break;
		case "IsPeopleListPublic":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPeopleListPublic"] = reader.ReadBoolean();
			break;
		case "IsPrivacySettingOn":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPrivacySettingOn"] = reader.ReadBoolean();
			break;
		case "IsSelf":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSelf"] = reader.ReadBoolean();
			break;
		case "JobTitle":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["JobTitle"] = reader.ReadString();
			break;
		case "MySiteFirstRunExperience":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MySiteFirstRunExperience"] = reader.ReadInt32();
			break;
		case "MySiteHostUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MySiteHostUrl"] = reader.ReadString();
			break;
		case "O15FirstRunExperience":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["O15FirstRunExperience"] = reader.ReadInt32();
			break;
		case "PersonalSite":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("PersonalSite", PersonalSite, reader);
			PersonalSite.FromJson(reader);
			break;
		case "PersonalSiteCapabilities":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PersonalSiteCapabilities"] = reader.ReadEnum<PersonalSiteCapabilities>();
			break;
		case "PersonalSiteFirstCreationError":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PersonalSiteFirstCreationError"] = reader.ReadString();
			break;
		case "PersonalSiteFirstCreationTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PersonalSiteFirstCreationTime"] = reader.ReadDateTime();
			break;
		case "PersonalSiteInstantiationState":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PersonalSiteInstantiationState"] = reader.ReadEnum<PersonalSiteInstantiationState>();
			break;
		case "PersonalSiteLastCreationTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PersonalSiteLastCreationTime"] = reader.ReadDateTime();
			break;
		case "PersonalSiteNumberOfRetries":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PersonalSiteNumberOfRetries"] = reader.ReadInt32();
			break;
		case "PictureImportEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PictureImportEnabled"] = reader.ReadBoolean();
			break;
		case "PictureUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PictureUrl"] = reader.ReadString();
			break;
		case "PublicUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PublicUrl"] = reader.ReadString();
			break;
		case "SipAddress":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SipAddress"] = reader.ReadString();
			break;
		case "UrlToCreatePersonalSite":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UrlToCreatePersonalSite"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public void ShareAllSocialData(bool shareAll)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ShareAllSocialData", new object[1] { shareAll });
		context.AddQuery(query);
	}

	[Remote]
	public void SetMySiteFirstRunExperience(int value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetMySiteFirstRunExperience", new object[1] { value });
		context.AddQuery(query);
	}

	[Remote]
	public void CreatePersonalSiteEnque(bool isInteractive)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CreatePersonalSiteEnque", new object[1] { isInteractive });
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<int> CreatePersonalSiteSyncFromWorkItem(ClientRuntimeContext context, Guid workItemType)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a3b3b313-df8c-4192-b623-57b8fa3872d9}", "CreatePersonalSiteSyncFromWorkItem", new object[1] { workItemType });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void CreatePersonalSite(int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CreatePersonalSite", new object[1] { lcid });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<int> CreatePersonalSiteFromWorkItem(Guid workItemType)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CreatePersonalSiteFromWorkItem", new object[1] { workItemType });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}

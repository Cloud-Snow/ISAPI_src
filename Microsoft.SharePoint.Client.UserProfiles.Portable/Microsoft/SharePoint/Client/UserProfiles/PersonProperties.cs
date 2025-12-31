using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.PersonProperties", ServerTypeId = "{9a467bf8-bbfb-4a76-9c41-0753ecf7218f}")]
public class PersonProperties : ClientObject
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
	public IEnumerable<string> DirectReports
	{
		get
		{
			CheckUninitializedProperty("DirectReports");
			return (IEnumerable<string>)base.ObjectData.Properties["DirectReports"];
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
	public string Email
	{
		get
		{
			CheckUninitializedProperty("Email");
			return (string)base.ObjectData.Properties["Email"];
		}
	}

	[Remote]
	public IEnumerable<string> ExtendedManagers
	{
		get
		{
			CheckUninitializedProperty("ExtendedManagers");
			return (IEnumerable<string>)base.ObjectData.Properties["ExtendedManagers"];
		}
	}

	[Remote]
	public IEnumerable<string> ExtendedReports
	{
		get
		{
			CheckUninitializedProperty("ExtendedReports");
			return (IEnumerable<string>)base.ObjectData.Properties["ExtendedReports"];
		}
	}

	[Remote]
	public bool IsFollowed
	{
		get
		{
			CheckUninitializedProperty("IsFollowed");
			return (bool)base.ObjectData.Properties["IsFollowed"];
		}
	}

	[Remote]
	public string LatestPost
	{
		get
		{
			CheckUninitializedProperty("LatestPost");
			return (string)base.ObjectData.Properties["LatestPost"];
		}
	}

	[Remote]
	public IEnumerable<string> Peers
	{
		get
		{
			CheckUninitializedProperty("Peers");
			return (IEnumerable<string>)base.ObjectData.Properties["Peers"];
		}
	}

	[Remote]
	public string PersonalUrl
	{
		get
		{
			CheckUninitializedProperty("PersonalUrl");
			return (string)base.ObjectData.Properties["PersonalUrl"];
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
	public string Title
	{
		get
		{
			CheckUninitializedProperty("Title");
			return (string)base.ObjectData.Properties["Title"];
		}
	}

	[Remote]
	public IDictionary<string, string> UserProfileProperties
	{
		get
		{
			CheckUninitializedProperty("UserProfileProperties");
			return (IDictionary<string, string>)base.ObjectData.Properties["UserProfileProperties"];
		}
	}

	[Remote]
	public string UserUrl
	{
		get
		{
			CheckUninitializedProperty("UserUrl");
			return (string)base.ObjectData.Properties["UserUrl"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PersonProperties(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DirectReports":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DirectReports"] = reader.ReadList<string>();
			break;
		case "DisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayName"] = reader.ReadString();
			break;
		case "Email":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Email"] = reader.ReadString();
			break;
		case "ExtendedManagers":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExtendedManagers"] = reader.ReadList<string>();
			break;
		case "ExtendedReports":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExtendedReports"] = reader.ReadList<string>();
			break;
		case "IsFollowed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsFollowed"] = reader.ReadBoolean();
			break;
		case "LatestPost":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LatestPost"] = reader.ReadString();
			break;
		case "Peers":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Peers"] = reader.ReadList<string>();
			break;
		case "PersonalUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PersonalUrl"] = reader.ReadString();
			break;
		case "PictureUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PictureUrl"] = reader.ReadString();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		case "UserProfileProperties":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UserProfileProperties"] = reader.ReadDictionary<string>();
			break;
		case "UserUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UserUrl"] = reader.ReadString();
			break;
		}
		return flag;
	}
}

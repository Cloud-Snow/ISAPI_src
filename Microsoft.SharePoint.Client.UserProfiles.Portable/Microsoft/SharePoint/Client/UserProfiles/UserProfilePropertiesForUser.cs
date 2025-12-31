using System.ComponentModel;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.UserProfilePropertiesForUser", ServerTypeId = "{1add223c-ff83-471f-8e55-519fe8a0ca31}")]
public class UserProfilePropertiesForUser : ClientObject
{
	[Remote]
	public string AccountName
	{
		get
		{
			CheckUninitializedProperty("AccountName");
			return (string)base.ObjectData.Properties["AccountName"];
		}
		set
		{
			base.ObjectData.Properties["AccountName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AccountName", value));
			}
		}
	}

	public UserProfilePropertiesForUser(ClientRuntimeContext context, string accountName, string[] propertyNames)
		: this(context, new ObjectPathConstructor(context, "{1add223c-ff83-471f-8e55-519fe8a0ca31}", new object[2] { accountName, propertyNames }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserProfilePropertiesForUser(ClientRuntimeContext context, ObjectPath objectPath)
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
		string text;
		if ((text = peekedName) != null && text == "AccountName")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AccountName"] = reader.ReadString();
		}
		return flag;
	}

	[Remote]
	public ClientArrayResult<string> GetPropertyNames()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetPropertyNames", null);
		context.AddQuery(clientAction);
		ClientArrayResult<string> clientArrayResult = new ClientArrayResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientArrayResult);
		return clientArrayResult;
	}
}

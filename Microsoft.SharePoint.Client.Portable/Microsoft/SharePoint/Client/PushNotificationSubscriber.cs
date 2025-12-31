using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.PushNotificationSubscriber", ServerTypeId = "{1489add2-5d3a-4de8-9445-49259462dceb}")]
public sealed class PushNotificationSubscriber : ClientObject
{
	[Remote]
	public string CustomArgs
	{
		get
		{
			CheckUninitializedProperty("CustomArgs");
			return (string)base.ObjectData.Properties["CustomArgs"];
		}
		set
		{
			base.ObjectData.Properties["CustomArgs"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CustomArgs", value));
			}
		}
	}

	[Remote]
	public Guid DeviceAppInstanceId
	{
		get
		{
			CheckUninitializedProperty("DeviceAppInstanceId");
			return (Guid)base.ObjectData.Properties["DeviceAppInstanceId"];
		}
	}

	[Remote]
	public DateTime LastModifiedTimeStamp
	{
		get
		{
			CheckUninitializedProperty("LastModifiedTimeStamp");
			return (DateTime)base.ObjectData.Properties["LastModifiedTimeStamp"];
		}
	}

	[Remote]
	public DateTime RegistrationTimeStamp
	{
		get
		{
			CheckUninitializedProperty("RegistrationTimeStamp");
			return (DateTime)base.ObjectData.Properties["RegistrationTimeStamp"];
		}
	}

	[Remote]
	public string ServiceToken
	{
		get
		{
			CheckUninitializedProperty("ServiceToken");
			return (string)base.ObjectData.Properties["ServiceToken"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length == 0)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["ServiceToken"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ServiceToken", value));
			}
		}
	}

	[Remote]
	public string SubscriberType
	{
		get
		{
			CheckUninitializedProperty("SubscriberType");
			return (string)base.ObjectData.Properties["SubscriberType"];
		}
		set
		{
			base.ObjectData.Properties["SubscriberType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SubscriberType", value));
			}
		}
	}

	[Remote]
	public User User
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("User", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "User"));
				base.ObjectData.ClientObjectProperties["User"] = user;
			}
			return user;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PushNotificationSubscriber(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CustomArgs":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CustomArgs"] = reader.ReadString();
			break;
		case "DeviceAppInstanceId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DeviceAppInstanceId"] = reader.ReadGuid();
			break;
		case "LastModifiedTimeStamp":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastModifiedTimeStamp"] = reader.ReadDateTime();
			break;
		case "RegistrationTimeStamp":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RegistrationTimeStamp"] = reader.ReadDateTime();
			break;
		case "ServiceToken":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServiceToken"] = reader.ReadString();
			break;
		case "SubscriberType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SubscriberType"] = reader.ReadString();
			break;
		case "User":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("User", User, reader);
			User.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}
}

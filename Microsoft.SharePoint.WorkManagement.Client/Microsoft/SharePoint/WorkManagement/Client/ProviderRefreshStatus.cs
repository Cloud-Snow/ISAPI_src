using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.ProviderRefreshStatus", ServerTypeId = "{1b347470-e983-40ee-a794-0719de3b37e6}")]
public sealed class ProviderRefreshStatus : ClientObject
{
	[Remote]
	public string ProviderKey
	{
		get
		{
			CheckUninitializedProperty("ProviderKey");
			return (string)base.ObjectData.Properties["ProviderKey"];
		}
		set
		{
			base.ObjectData.Properties["ProviderKey"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProviderKey", value));
			}
		}
	}

	[Remote]
	public string ProviderLocalizedName
	{
		get
		{
			CheckUninitializedProperty("ProviderLocalizedName");
			return (string)base.ObjectData.Properties["ProviderLocalizedName"];
		}
		set
		{
			base.ObjectData.Properties["ProviderLocalizedName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProviderLocalizedName", value));
			}
		}
	}

	[Remote]
	public DateTime RefreshFinished
	{
		get
		{
			CheckUninitializedProperty("RefreshFinished");
			return (DateTime)base.ObjectData.Properties["RefreshFinished"];
		}
		set
		{
			base.ObjectData.Properties["RefreshFinished"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RefreshFinished", value));
			}
		}
	}

	[Remote]
	public DateTime RefreshStarted
	{
		get
		{
			CheckUninitializedProperty("RefreshStarted");
			return (DateTime)base.ObjectData.Properties["RefreshStarted"];
		}
		set
		{
			base.ObjectData.Properties["RefreshStarted"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RefreshStarted", value));
			}
		}
	}

	[Remote]
	public int RootLocationId
	{
		get
		{
			CheckUninitializedProperty("RootLocationId");
			return (int)base.ObjectData.Properties["RootLocationId"];
		}
		set
		{
			base.ObjectData.Properties["RootLocationId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RootLocationId", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProviderRefreshStatus(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ProviderKey":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProviderKey"] = reader.ReadString();
			break;
		case "ProviderLocalizedName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProviderLocalizedName"] = reader.ReadString();
			break;
		case "RefreshFinished":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RefreshFinished"] = reader.ReadDateTime();
			break;
		case "RefreshStarted":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RefreshStarted"] = reader.ReadDateTime();
			break;
		case "RootLocationId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RootLocationId"] = reader.ReadInt32();
			break;
		}
		return flag;
	}
}

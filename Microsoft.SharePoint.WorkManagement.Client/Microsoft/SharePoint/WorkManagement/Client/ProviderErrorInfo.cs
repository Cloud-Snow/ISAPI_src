using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.ProviderErrorInfo", ServerTypeId = "{86fad6b1-b741-43fd-8822-ee12938c5c13}")]
public sealed class ProviderErrorInfo : ClientObject
{
	[Remote]
	public string CorrelationId
	{
		get
		{
			CheckUninitializedProperty("CorrelationId");
			return (string)base.ObjectData.Properties["CorrelationId"];
		}
		set
		{
			base.ObjectData.Properties["CorrelationId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CorrelationId", value));
			}
		}
	}

	[Remote]
	public DateTime LastSuccessfulRefresh
	{
		get
		{
			CheckUninitializedProperty("LastSuccessfulRefresh");
			return (DateTime)base.ObjectData.Properties["LastSuccessfulRefresh"];
		}
		set
		{
			base.ObjectData.Properties["LastSuccessfulRefresh"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LastSuccessfulRefresh", value));
			}
		}
	}

	[Remote]
	public string LocalizedName
	{
		get
		{
			CheckUninitializedProperty("LocalizedName");
			return (string)base.ObjectData.Properties["LocalizedName"];
		}
		set
		{
			base.ObjectData.Properties["LocalizedName"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LocalizedName", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProviderErrorInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CorrelationId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CorrelationId"] = reader.ReadString();
			break;
		case "LastSuccessfulRefresh":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastSuccessfulRefresh"] = reader.ReadDateTime();
			break;
		case "LocalizedName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LocalizedName"] = reader.ReadString();
			break;
		}
		return flag;
	}
}

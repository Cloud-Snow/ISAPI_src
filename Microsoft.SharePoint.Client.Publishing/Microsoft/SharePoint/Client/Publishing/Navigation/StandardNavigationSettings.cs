using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing.Navigation;

[ScriptType("SP.Publishing.Navigation.StandardNavigationSettings", ServerTypeId = "{5ebdd423-1350-43f9-ad8c-cbe0887c7c42}")]
public sealed class StandardNavigationSettings : ClientObject
{
	[Remote]
	public StandardNavigationSource Source
	{
		get
		{
			CheckUninitializedProperty("Source");
			return (StandardNavigationSource)base.ObjectData.Properties["Source"];
		}
		set
		{
			base.ObjectData.Properties["Source"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Source", value));
			}
		}
	}

	[Remote]
	public Guid TermSetId
	{
		get
		{
			CheckUninitializedProperty("TermSetId");
			return (Guid)base.ObjectData.Properties["TermSetId"];
		}
		set
		{
			base.ObjectData.Properties["TermSetId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TermSetId", value));
			}
		}
	}

	[Remote]
	public Guid TermStoreId
	{
		get
		{
			CheckUninitializedProperty("TermStoreId");
			return (Guid)base.ObjectData.Properties["TermStoreId"];
		}
		set
		{
			base.ObjectData.Properties["TermStoreId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TermStoreId", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public StandardNavigationSettings(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Source":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Source"] = reader.ReadEnum<StandardNavigationSource>();
			break;
		case "TermSetId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TermSetId"] = reader.ReadGuid();
			break;
		case "TermStoreId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TermStoreId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}
}

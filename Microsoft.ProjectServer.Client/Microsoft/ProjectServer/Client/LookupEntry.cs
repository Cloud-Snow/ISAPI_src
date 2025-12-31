using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.LookupEntry", ServerTypeId = "{3e819ea7-2e1b-45a1-98b2-0179382830c0}")]
public class LookupEntry : ClientObject
{
	[Remote]
	public Guid AppAlternateId
	{
		get
		{
			CheckUninitializedProperty("AppAlternateId");
			return (Guid)base.ObjectData.Properties["AppAlternateId"];
		}
	}

	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
			}
		}
	}

	[Remote]
	public string FullValue
	{
		get
		{
			CheckUninitializedProperty("FullValue");
			return (string)base.ObjectData.Properties["FullValue"];
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public string InternalName
	{
		get
		{
			CheckUninitializedProperty("InternalName");
			return (string)base.ObjectData.Properties["InternalName"];
		}
	}

	[Remote]
	public decimal SortIndex
	{
		get
		{
			CheckUninitializedProperty("SortIndex");
			return (decimal)base.ObjectData.Properties["SortIndex"];
		}
		set
		{
			base.ObjectData.Properties["SortIndex"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SortIndex", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LookupEntry(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AppAlternateId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AppAlternateId"] = reader.ReadGuid();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "FullValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FullValue"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "InternalName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["InternalName"] = reader.ReadString();
			break;
		case "SortIndex":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SortIndex"] = reader.ReadDecimal();
			break;
		}
		return flag;
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}

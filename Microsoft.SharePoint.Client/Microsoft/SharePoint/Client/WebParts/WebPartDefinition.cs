using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WebParts;

[ScriptType("SP.WebParts.WebPartDefinition", ServerTypeId = "{44bf1024-6127-432a-8e3d-fb317fb4541e}")]
public class WebPartDefinition : ClientObject
{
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
	public WebPart WebPart
	{
		get
		{
			WebPart webPart;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("WebPart", out var value))
			{
				webPart = (WebPart)value;
			}
			else
			{
				webPart = new WebPart(base.Context, new ObjectPathProperty(base.Context, base.Path, "WebPart"));
				base.ObjectData.ClientObjectProperties["WebPart"] = webPart;
			}
			return webPart;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WebPartDefinition(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "WebPart":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("WebPart", WebPart, reader);
			WebPart.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public void SaveWebPartChanges()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SaveWebPartChanges", null);
		context.AddQuery(query);
	}

	[Remote]
	public void CloseWebPart()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CloseWebPart", null);
		context.AddQuery(query);
	}

	[Remote]
	public void OpenWebPart()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "OpenWebPart", null);
		context.AddQuery(query);
	}

	[Remote]
	public void DeleteWebPart()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteWebPart", null);
		context.AddQuery(query);
	}

	[Remote]
	public void MoveWebPartTo(string zoneID, int zoneIndex)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (zoneID == null)
			{
				throw ClientUtility.CreateArgumentNullException("zoneID");
			}
			if (zoneID != null && zoneID.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("zoneID");
			}
			if (zoneID != null && zoneID.Length > 64)
			{
				throw ClientUtility.CreateArgumentException("zoneID");
			}
			if (zoneIndex < 0)
			{
				throw ClientUtility.CreateArgumentException("zoneIndex");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "MoveWebPartTo", new object[2] { zoneID, zoneIndex });
		context.AddQuery(query);
	}
}

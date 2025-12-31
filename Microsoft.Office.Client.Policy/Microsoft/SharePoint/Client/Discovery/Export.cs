using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Discovery;

[ScriptType("SP.Discovery.Export", ServerTypeId = "{a0c1ea79-9e20-4f8e-96b7-b18956a5cffb}")]
public class Export : ClientObject
{
	[Remote]
	public ExportStatus Status
	{
		get
		{
			CheckUninitializedProperty("Status");
			return (ExportStatus)base.ObjectData.Properties["Status"];
		}
		set
		{
			base.ObjectData.Properties["Status"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Status", value));
			}
		}
	}

	public Export(ClientRuntimeContext context, ListItem item)
		: this(context, new ObjectPathConstructor(context, "{a0c1ea79-9e20-4f8e-96b7-b18956a5cffb}", new object[1] { item }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Export(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "Status")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Status"] = reader.ReadEnum<ExportStatus>();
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

	[Remote]
	public ClientResult<string> GetExportContent()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetExportContent", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}

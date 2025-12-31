using System.ComponentModel;
using Microsoft.SharePoint.Client.Search.Administration;

namespace Microsoft.SharePoint.Client.Search.Portability;

[ScriptType("Microsoft.SharePoint.Client.Search.Portability.SearchConfigurationPortability", ServerTypeId = "{f44b2c90-ddc4-49c8-8d4d-4fb56dcc3247}")]
public class SearchConfigurationPortability : ClientObject
{
	[Remote]
	public string ImportWarnings
	{
		get
		{
			CheckUninitializedProperty("ImportWarnings");
			return (string)base.ObjectData.Properties["ImportWarnings"];
		}
	}

	public SearchConfigurationPortability(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{f44b2c90-ddc4-49c8-8d4d-4fb56dcc3247}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SearchConfigurationPortability(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "ImportWarnings")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImportWarnings"] = reader.ReadString();
		}
		return flag;
	}

	[Remote]
	public virtual ClientResult<string> ExportSearchConfiguration(SearchObjectOwner owningScope)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ExportSearchConfiguration", new object[1] { owningScope });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual void ImportSearchConfiguration(SearchObjectOwner owningScope, string searchConfiguration)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ImportSearchConfiguration", new object[2] { owningScope, searchConfiguration });
		context.AddQuery(query);
	}

	[Remote]
	public void DeleteSearchConfiguration(SearchObjectOwner owningScope, string searchConfiguration)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteSearchConfiguration", new object[2] { owningScope, searchConfiguration });
		context.AddQuery(query);
	}
}

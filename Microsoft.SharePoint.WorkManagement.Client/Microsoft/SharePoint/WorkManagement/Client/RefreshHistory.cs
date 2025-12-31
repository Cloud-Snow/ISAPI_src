using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.RefreshHistory", ServerTypeId = "{7f30cb13-9617-4fe3-936f-d3c0bea1b2f7}")]
public sealed class RefreshHistory : ClientObject
{
	[Remote]
	public RefreshEventInfoClientCollection Refreshes
	{
		get
		{
			RefreshEventInfoClientCollection refreshEventInfoClientCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Refreshes", out var value))
			{
				refreshEventInfoClientCollection = (RefreshEventInfoClientCollection)value;
			}
			else
			{
				refreshEventInfoClientCollection = new RefreshEventInfoClientCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Refreshes"));
				base.ObjectData.ClientObjectProperties["Refreshes"] = refreshEventInfoClientCollection;
			}
			return refreshEventInfoClientCollection;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Refreshes"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Refreshes", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RefreshHistory(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "Refreshes")
		{
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Refreshes", Refreshes, reader);
			Refreshes.FromJson(reader);
		}
		return flag;
	}
}

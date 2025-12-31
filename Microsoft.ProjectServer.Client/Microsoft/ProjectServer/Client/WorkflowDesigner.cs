using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.WorkflowDesigner", ServerTypeId = "{0a351619-cd71-45a7-a308-5b899d34e8ce}")]
public class WorkflowDesigner : ClientObject
{
	[Remote]
	public WorkflowDesignerFieldCollection Fields
	{
		get
		{
			WorkflowDesignerFieldCollection workflowDesignerFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Fields", out var value))
			{
				workflowDesignerFieldCollection = (WorkflowDesignerFieldCollection)value;
			}
			else
			{
				workflowDesignerFieldCollection = new WorkflowDesignerFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Fields"));
				base.ObjectData.ClientObjectProperties["Fields"] = workflowDesignerFieldCollection;
			}
			return workflowDesignerFieldCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WorkflowDesigner(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "Fields")
		{
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Fields", Fields, reader);
			Fields.FromJson(reader);
		}
		return flag;
	}
}

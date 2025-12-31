using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel.Collections;

[ScriptType("SP.BusinessData.Collections.FilterCollection", ServerTypeId = "{508617ea-e4bd-4ec7-817c-b8335c6384a2}")]
public sealed class FilterCollection : ClientObjectCollection<Filter>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public FilterCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void SetFilterValue(string inputFilterName, int valueIndex, object value)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (inputFilterName == null)
			{
				throw ClientUtility.CreateArgumentNullException("inputFilterName");
			}
			if (inputFilterName != null && inputFilterName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("inputFilterName");
			}
			if (valueIndex < 0)
			{
				throw ClientUtility.CreateArgumentException("valueIndex");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "SetFilterValue", new object[3] { inputFilterName, valueIndex, value });
		context.AddQuery(query);
	}
}

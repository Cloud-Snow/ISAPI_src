using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing.Navigation;

[ScriptType("SP.Publishing.Navigation.NavigationTermCollection", ServerTypeId = "{e651f3af-bf88-44ba-8208-798ebf7d4f1f}")]
public sealed class NavigationTermCollection : ClientObjectCollection<NavigationTerm>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public NavigationTermCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}

using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TaxonomyFieldValueCollection", ServerTypeId = "{c3dfae10-f3bf-4894-9012-bb60665b6d91}")]
public class TaxonomyFieldValueCollection : ClientObjectCollection<TaxonomyFieldValue>
{
	public TaxonomyFieldValueCollection(ClientRuntimeContext context, string fieldValue, Field creatingField)
		: this(context, new ObjectPathConstructor(context, "{c3dfae10-f3bf-4894-9012-bb60665b6d91}", new object[2] { fieldValue, creatingField }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaxonomyFieldValueCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void PopulateFromLabelGuidPairs(string text)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "PopulateFromLabelGuidPairs", new object[1] { text });
		context.AddQuery(query);
	}
}

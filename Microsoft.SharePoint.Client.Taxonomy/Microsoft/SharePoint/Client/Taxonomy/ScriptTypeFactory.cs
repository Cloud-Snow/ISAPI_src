using System;

namespace Microsoft.SharePoint.Client.Taxonomy;

public class ScriptTypeFactory : IScriptTypeFactory
{
	public IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		if (scriptType == null)
		{
			throw new ArgumentNullException("scriptType");
		}
		return scriptType switch
		{
			"SP.Taxonomy.ChangedGroup" => new ChangedGroup(context, null), 
			"SP.Taxonomy.ChangedItem" => new ChangedItem(context, null), 
			"SP.Taxonomy.ChangedItemCollection" => new ChangedItemCollection(context, null), 
			"SP.Taxonomy.ChangedSite" => new ChangedSite(context, null), 
			"SP.Taxonomy.ChangedTerm" => new ChangedTerm(context, null), 
			"SP.Taxonomy.ChangedTermSet" => new ChangedTermSet(context, null), 
			"SP.Taxonomy.ChangedTermStore" => new ChangedTermStore(context, null), 
			"SP.Taxonomy.ChangeInformation" => new ChangeInformation(context, null), 
			"SP.Taxonomy.CustomPropertyMatchInformation" => new CustomPropertyMatchInformation(context, null), 
			"SP.Taxonomy.TermGroup" => new TermGroup(context, null), 
			"SP.Taxonomy.TermGroupCollection" => new TermGroupCollection(context, null), 
			"SP.Taxonomy.Label" => new Label(context, null), 
			"SP.Taxonomy.LabelCollection" => new LabelCollection(context, null), 
			"SP.Taxonomy.LabelMatchInformation" => new LabelMatchInformation(context, null), 
			"SP.Taxonomy.MobileTaxonomyField" => new MobileTaxonomyField(context, null), 
			"SP.Taxonomy.TaxonomyField" => new TaxonomyField(context, null), 
			"SP.Taxonomy.TaxonomyFieldValueCollection" => new TaxonomyFieldValueCollection(context, null), 
			"SP.Taxonomy.TaxonomyItem" => new TaxonomyItem(context, null), 
			"SP.Taxonomy.TaxonomySession" => new TaxonomySession(context, null), 
			"SP.Taxonomy.Term" => new Term(context, null), 
			"SP.Taxonomy.TermCollection" => new TermCollection(context, null), 
			"SP.Taxonomy.TermSet" => new TermSet(context, null), 
			"SP.Taxonomy.TermSetCollection" => new TermSetCollection(context, null), 
			"SP.Taxonomy.TermSetItem" => new TermSetItem(context, null), 
			"SP.Taxonomy.TermStore" => new TermStore(context, null), 
			"SP.Taxonomy.TermStoreCollection" => new TermStoreCollection(context, null), 
			"SP.Taxonomy.TaxonomyFieldValue" => new TaxonomyFieldValue(), 
			_ => null, 
		};
	}
}

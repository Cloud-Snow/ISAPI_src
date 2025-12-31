using System.Xml.Linq;

namespace Microsoft.SharePoint.Publishing.Internal.Packaging;

internal class ContentTypeProcessor : ManifestElementProcessorBase
{
	internal ContentTypeProcessor(DesignPackageContext context, XElement element)
		: base(context, element)
	{
		base.Context.CurrentContentTypeProcessor = this;
	}

	protected override bool HasAnyValidRequiredChildren()
	{
		return true;
	}

	internal override bool ShouldNodeBeExported()
	{
		if (base.Context.Site.IsSmallBusinessWebsite())
		{
			return false;
		}
		string attributeValue = DesignPackageUtilities.GetAttributeValue(base.Element, "ID");
		return new SPContentTypeId(attributeValue).IsChildOf(ContentTypeId.Page);
	}

	internal new static ManifestElementProcessorBase Create(DesignPackageContext context, XElement element)
	{
		return new ContentTypeProcessor(context, element);
	}
}

using System;
using System.Collections.Generic;
using System.IO.Packaging;

namespace Microsoft.SharePoint.Packaging;

internal class SPOfficeExtensionAppPart : SPAppPart
{
	private static IAppPartValidator[] validators = new IAppPartValidator[0];

	internal string ManifestPath
	{
		get
		{
			if (!base.IsExtracted)
			{
				throw new InvalidOperationException();
			}
			return extractedBasePartFilePath;
		}
	}

	internal override string ManifestRelationshipType => "http://schemas.microsoft.com/sharepoint/2012/app/relationships/manifest-oemanifest";

	protected override IEnumerable<IAppPartValidator> Validators => validators;

	internal SPOfficeExtensionAppPart(PackagePart part)
		: base(part)
	{
	}
}

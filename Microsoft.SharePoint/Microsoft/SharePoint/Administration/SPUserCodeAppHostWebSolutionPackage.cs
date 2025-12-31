using System;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPUserCodeAppHostWebSolutionPackage : SPUserCodeSolutionPackage
{
	private string m_validationXsdPath;

	internal override string DefaultFeatureAndElementsManifestXsd
	{
		get
		{
			if (string.IsNullOrEmpty(m_validationXsdPath))
			{
				m_validationXsdPath = SPUtility.GetVersionedGenericSetupPath("template\\xml\\apphostwebfeatures.xsd", 15);
			}
			return m_validationXsdPath;
		}
	}

	internal override bool ValidAtWebScope => true;

	internal override bool ValidAtSiteScope => false;

	internal SPUserCodeAppHostWebSolutionPackage(Guid? appInstanceId, string name, string solutionHash, string cabDir, string tempDir, SPUserSolutionWebPartData solutionWebPartData)
		: base(appInstanceId, name, solutionHash, cabDir, tempDir, solutionWebPartData)
	{
	}

	protected override void ValidateSolutionManifest()
	{
		base.ValidateSolutionManifest();
	}
}

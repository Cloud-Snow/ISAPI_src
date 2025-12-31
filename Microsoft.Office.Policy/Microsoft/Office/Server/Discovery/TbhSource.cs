using System;
using System.Collections.Generic;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Discovery;

internal class TbhSource : BaseSource
{
	private const string NotSupportedMessage = "Function not supported in Time-Based Hold site";

	internal override SPContentTypeId LocationContentTypeId => DlcContentTypeIds.ComplianceLocation;

	internal override IList<Custodian> Custodians
	{
		get
		{
			throw new NotSupportedException("Function not supported in Time-Based Hold site");
		}
	}

	internal override CustodianCollection Custodians_Client
	{
		get
		{
			throw new NotSupportedException("Function not supported in Time-Based Hold site");
		}
	}

	internal TbhSource(SPListItem item, Case parentCase, Source parent)
		: base(item, parentCase, parent)
	{
		if (item.ParentList.TemplateFeatureId != DlcFeatureIds.TimeBasedHoldConsole)
		{
			throw new ArgumentException("item.ParentList");
		}
		if (!item.ContentTypeId.IsChildOf(DlcContentTypeIds.ComplianceSource))
		{
			throw new ArgumentException("item.ContentTypeId");
		}
	}

	internal override void AddCustodian(Custodian custodianToAdd)
	{
		throw new NotSupportedException("Function not supported in Time-Based Hold site");
	}

	internal override void RemoveCustodian(Custodian custodianToRemove)
	{
		throw new NotSupportedException("Function not supported in Time-Based Hold site");
	}
}

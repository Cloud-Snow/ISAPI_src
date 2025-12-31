using System;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

/// <summary>Contains the Web template ID used for creating a new Records Center.</summary>
public static class RecordsRepositoryCommon
{
	/// <summary>The Web template ID used for creating new Records Center. </summary>
	public const int RecordsRepositoryWebTemplateID = 14483;

	public static bool IsRecordCenterWeb(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.WebTemplateId == 14483;
	}
}

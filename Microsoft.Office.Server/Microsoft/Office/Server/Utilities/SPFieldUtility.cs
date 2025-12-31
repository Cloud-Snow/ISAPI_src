using System;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Utilities;

internal sealed class SPFieldUtility
{
	private SPFieldUtility()
	{
	}

	public static SPField GetFieldFromInternalName(SPFieldCollection fields, string internalName)
	{
		if (fields == null)
		{
			throw new ArgumentNullException("fields");
		}
		foreach (SPField field in fields)
		{
			if (field != null && field.InternalName == internalName)
			{
				return field;
			}
		}
		return null;
	}
}

using System;
using System.ComponentModel;
using System.Globalization;

namespace Microsoft.Office.Workflow.Actions;

[AttributeUsage(AttributeTargets.All)]
internal sealed class SRDescriptionAttribute : DescriptionAttribute
{
	public SRDescriptionAttribute(SR.Ids description)
	{
		base.DescriptionValue = SR.GetString(description, CultureInfo.CurrentUICulture);
	}
}

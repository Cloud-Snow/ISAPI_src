using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.CommandLine;

internal class SiteValidator : ParameterValidator
{
	public override string Validate(Field[] fields)
	{
		string strFailureMessage = base.Validate(fields);
		if (strFailureMessage == null)
		{
			((SPSite)ValidatedValue(fields[0].Value, ref strFailureMessage))?.Dispose();
		}
		return strFailureMessage;
	}

	internal override object ValidatedValue(string strIn, ref string strFailureMessage)
	{
		SPSite sPSite = null;
		try
		{
			sPSite = new SPSite(strIn);
			if (!UrlUtility.EquivalentUris(new Uri(strIn), new Uri(sPSite.Url)))
			{
				strFailureMessage = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Validator_Site_Error_InvalidSite"), new object[1] { strIn });
				return null;
			}
			return sPSite;
		}
		catch (Exception ex)
		{
			if (sPSite != null)
			{
				sPSite.Dispose();
				sPSite = null;
			}
			ULS.SendTraceTag(929462633u, ULSCat.msoulscat_validators_cs, ULSTraceLevel.Verbose, "{0}", string.Format(CultureInfo.InvariantCulture, "Failure to get site from URL '{0}': {1}", new object[2]
			{
				strIn,
				ex.ToString()
			}));
		}
		if (sPSite == null)
		{
			strFailureMessage = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Validator_Site_Error_InvalidSite"), new object[1] { strIn });
		}
		return null;
	}
}

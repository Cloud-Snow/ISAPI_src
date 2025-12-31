using System.Globalization;
using System.Security.Principal;
using Microsoft.Office.Server.Search;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class AccountValidator : Microsoft.Search.Administration.CommandLine.NonEmptyValidator
{
	internal override string Validate(Microsoft.Search.Administration.CommandLine.Field[] fields)
	{
		string text = base.Validate(fields);
		if (text == null)
		{
			string value = fields[0].Value;
			IdentityType identityType;
			try
			{
				identityType = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIdentityType(value);
			}
			catch (IdentityNotMappedException)
			{
				return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidValueErrorText), new object[1] { value });
			}
			if (SPServer.LocalServerRole != SPServerRole.SingleServer && identityType != IdentityType.SpecificUser)
			{
				return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_NonBuiltinAccount);
			}
		}
		return text;
	}
}

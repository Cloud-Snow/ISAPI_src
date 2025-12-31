using System.Globalization;
using System.Security.Principal;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search;
using Microsoft.SharePoint.Search.Administration;

namespace Microsoft.Search.Administration.CommandLine;

internal class AccountValidator : NonEmptyValidator
{
	internal override string Validate(Field[] fields)
	{
		string text = base.Validate(fields);
		if (text == null)
		{
			string value = fields[0].Value;
			IdentityType identityType;
			try
			{
				identityType = SearchAdminUtils.GetIdentityType(value);
			}
			catch (IdentityNotMappedException)
			{
				return string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.InvalidValueErrorText), new object[1] { value });
			}
			if (SPServer.LocalServerRole != SPServerRole.SingleServer && identityType != IdentityType.SpecificUser)
			{
				return StringResourceManager.GetString(LocStringId.SPSearchServiceInstance_NonBuiltinAccount);
			}
		}
		return text;
	}
}

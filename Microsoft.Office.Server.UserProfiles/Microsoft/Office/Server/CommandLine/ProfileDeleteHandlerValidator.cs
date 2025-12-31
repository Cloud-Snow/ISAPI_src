using System;
using System.Globalization;
using System.Reflection;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.Office.Server.CommandLine;

internal class ProfileDeleteHandlerValidator : ParameterValidator
{
	public override string Validate(Field[] fields)
	{
		string text = base.Validate(fields);
		if (text == null)
		{
			try
			{
				Type type = Type.GetType(fields[0].Value, throwOnError: true, ignoreCase: true);
				if (!Microsoft.Office.Server.UserProfiles.MySiteCleanupJob.IsIProfileEventInterface(type))
				{
					text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("IProfileEventInterface_Validator"));
				}
			}
			catch (ArgumentNullException ex)
			{
				text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("UnableToLoadType"), new object[2]
				{
					fields[0].Value,
					ex.Message
				});
			}
			catch (TargetInvocationException ex2)
			{
				text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("UnableToLoadType"), new object[2]
				{
					fields[0].Value,
					ex2.Message
				});
			}
			catch (ArgumentException ex3)
			{
				text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("UnableToLoadType"), new object[2]
				{
					fields[0].Value,
					ex3.Message
				});
			}
			catch (TypeLoadException ex4)
			{
				text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("UnableToLoadType"), new object[2]
				{
					fields[0].Value,
					ex4.Message
				});
			}
		}
		return text;
	}
}

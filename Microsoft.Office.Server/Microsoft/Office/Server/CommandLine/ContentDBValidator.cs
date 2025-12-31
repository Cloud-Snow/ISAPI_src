using System.Globalization;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.CommandLine;

internal class ContentDBValidator : ParameterValidator
{
	public override string Validate(Field[] fields)
	{
		string strFailureMessage = base.Validate(fields);
		if (strFailureMessage == null)
		{
			ValidatedValue(fields[0].Value, ref strFailureMessage);
		}
		return strFailureMessage;
	}

	internal override object ValidatedValue(string strIn, ref string strFailureMessage)
	{
		string[] array = strIn.Split(':');
		string text = null;
		string text2 = string.Empty;
		string text3 = strIn;
		if (array.Length == 2)
		{
			text = array[0];
			text3 = array[1];
			array = text.Split('\\');
			if (array.Length == 2)
			{
				text = array[0];
				text2 = array[1];
			}
		}
		SPServer sPServer = ((text == null) ? SPServer.Local : SPFarm.Local.Servers[text]);
		if (sPServer == null)
		{
			strFailureMessage = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Validator_ContentDB_Error_InvalidContentDBServer"), new object[1] { text });
			return null;
		}
		SPFarm.Local.Services.GetValue<SPDatabaseService>();
		SPDatabaseServiceInstanceCollection sPDatabaseServiceInstanceCollection = new SPDatabaseServiceInstanceCollection(sPServer);
		SPDatabaseServiceInstance sPDatabaseServiceInstance = sPDatabaseServiceInstanceCollection[text2];
		if (sPDatabaseServiceInstance == null)
		{
			strFailureMessage = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Validator_ContentDB_Error_InvalidContentDBInstance"), new object[1] { text2 });
			return null;
		}
		SPContentDatabase value = sPDatabaseServiceInstance.Databases.GetValue<SPContentDatabase>(text3);
		if (value == null)
		{
			strFailureMessage = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Validator_ContentDB_Error_InvalidContentDB"), new object[1] { text3 });
			return null;
		}
		return value;
	}
}

using System;
using System.Configuration;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Search.Extended.Administration;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

namespace Microsoft.Office.Server.Search.Extended.Administration.Facade;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
internal class CentralAdminOMHelperBase : IDisposable
{
	private SearchServiceApplication ssa;

	protected string _lastError;

	protected int _numericErrorCode;

	protected SchemaContext _schemaContext;

	protected SpellCheckerContext _spellCheckerContext;

	protected EntityExtractorContext _entityExtractorContext;

	public string LastError => _lastError;

	public int NumericErrorCode => _numericErrorCode;

	public CentralAdminOMHelperBase()
	{
		_lastError = "";
		ssa = GetSearchServiceApplication(Guid.Empty);
	}

	public CentralAdminOMHelperBase(Guid appId)
	{
		_lastError = "";
		ssa = GetSearchServiceApplication(appId);
	}

	public virtual string GetLocalizedLanguageName(string shortLanguageName)
	{
		string result = shortLanguageName;
		switch (shortLanguageName)
		{
		case "EN":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_EN);
			break;
		case "AR":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_AR);
			break;
		case "DE":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_DE);
			break;
		case "ES":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_ES);
			break;
		case "FR":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_FR);
			break;
		case "IT":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_IT);
			break;
		case "JA":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_JA);
			break;
		case "KO":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_KO);
			break;
		case "NL":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_NL);
			break;
		case "NO":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_NO);
			break;
		case "PT":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_PT);
			break;
		case "RU":
			result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_Language_RU);
			break;
		}
		return result;
	}

	protected SchemaContext GetSchemaContext()
	{
		try
		{
			if (_schemaContext == null)
			{
				FASTAdminProxy fASTAdminProxy = ssa.FASTAdminProxy;
				if (fASTAdminProxy == null)
				{
					throw new ConfigurationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_InValid_Configuration_Error_Message));
				}
				_schemaContext = ssa.FASTAdminProxy.SchemaContext;
			}
			return _schemaContext;
		}
		catch (NullReferenceException ex)
		{
			ULS.SendTraceTag(1731492194u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "CentralAdminOMHhelperBase.GetSchemaContext - Schema Context context could not be retrieved. Exception Message: {0} Stacktrace:{1}", ex.Message, ex.StackTrace);
			throw new ConfigurationErrorsException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_InValid_Configuration_Error_Message));
		}
		catch (Exception ex2)
		{
			if (ex2 is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813669u, ULSCat.msoulscat_SEARCH_Admin, ex2);
			_lastError = "Exception thrown creating SchemaContext. Message: " + ex2.Message;
			throw;
		}
	}

	protected SpellCheckerContext GetSpellCheckerContext()
	{
		try
		{
			if (_spellCheckerContext == null)
			{
				_spellCheckerContext = ssa.FASTAdminProxy.SpellCheckerContext;
			}
			return _spellCheckerContext;
		}
		catch (NullReferenceException ex)
		{
			ULS.SendTraceTag(1731492195u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "CentralAdminOMHhelperBase.GetSpellCheckerContext - Spell checker Context context could not be retrieved. Exception Message: {0} Stacktrace:{1}", ex.Message, ex.StackTrace);
			throw new ConfigurationErrorsException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_InValid_Configuration_Error_Message));
		}
		catch (Exception ex2)
		{
			if (ex2 is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813671u, ULSCat.msoulscat_SEARCH_Admin, ex2);
			_lastError = "Exception thrown creating SpellCheckerContext. Message: " + ex2.Message;
			throw;
		}
	}

	protected EntityExtractorContext GetEntityExtracorContext()
	{
		try
		{
			if (_entityExtractorContext == null)
			{
				_entityExtractorContext = ssa.FASTAdminProxy.EntityExtractorContext;
			}
			return _entityExtractorContext;
		}
		catch (NullReferenceException ex)
		{
			ULS.SendTraceTag(1731492196u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "CentralAdminOMHhelperBase.GetEntityExtracorContext - entity extractor context could not be retrieved. Exception Message: {0} Stacktrace:{1}", ex.Message, ex.StackTrace);
			throw new ConfigurationErrorsException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FSAdmin_InValid_Configuration_Error_Message));
		}
		catch (Exception ex2)
		{
			if (ex2 is AdminException)
			{
				throw;
			}
			ULS.SendExceptionTag(1684813673u, ULSCat.msoulscat_SEARCH_Admin, ex2);
			_lastError = "Exception thrown creating EntityExtractorContext. Message: " + ex2.Message;
			throw;
		}
	}

	private static SearchServiceApplication GetSearchServiceApplication(Guid appId)
	{
		try
		{
			foreach (SearchServiceApplication searchApplication in SearchService.Service.SearchApplications)
			{
				if (FSMasterJobDefinition.ISFastSearchServiceApplication(searchApplication) && (appId.Equals(Guid.Empty) || appId.Equals(searchApplication.Id)))
				{
					return searchApplication;
				}
			}
		}
		catch (Exception)
		{
			ULS.SendTraceTag(1684813674u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "CentralAdminOHhelperBase.GetSearchServiceApplication - SearchServiceApplication could not be retrieved");
			throw;
		}
		return null;
	}

	public void Dispose()
	{
		GC.SuppressFinalize(this);
	}

	protected static Language GetLanguageFromString(string languageStr)
	{
		foreach (Language value in Enum.GetValues(typeof(Language)))
		{
			if (value.ToString().Equals(languageStr))
			{
				return value;
			}
		}
		return Language.ANY;
	}

	protected static string EscapeWildCards(string strToEscape)
	{
		string text = strToEscape.Replace("*", "[*]");
		text = text.Replace("'", "\\'");
		return text.Replace("%", "[%]");
	}

	protected static string GetYesNoLocalized(bool yesNo)
	{
		string result = SPResource.GetString("No");
		switch (yesNo)
		{
		case true:
			result = SPResource.GetString("Yes");
			break;
		case false:
			result = SPResource.GetString("No");
			break;
		}
		return result;
	}
}

using System;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Search.Administration.CommandLine;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Search.Administration.CommandLine;

internal class SPSearch : CommandBase
{
	private SqlConnectionStringBuilder DefaultBuilder => new SqlConnectionStringBuilder(SearchAdminUtils.DefaultDatabaseConnectionString);

	internal override string HelpMessage
	{
		get
		{
			DatabaseParameter databaseParameter = new DatabaseParameter(DefaultBuilder, null);
			return "\r\n    [-action <list|start|stop|attachcontentdatabase|detachcontentdatabase|fullcrawlstart|fullcrawlstop>]\r\n    [-f (suppress prompts)]\r\n    [-farmperformancelevel <Reduced|PartlyReduced|Maximum>]\r\n    [-farmserviceaccount <DOMAIN\\name> (service credentials)]\r\n    [-farmservicepassword <password>]\r\n    [-farmcontentaccessaccount <DOMAIN\\name>]\r\n    [-farmcontentaccesspassword <password>]\r\n    [-indexlocation <new index location>]\r\n    [-databaseserver <server\\instance> (default: " + databaseParameter.DefaultDatabaseServer + ")]\r\n    [-databasename <database name> (default: " + databaseParameter.DefaultDatabaseName + ")]\r\n    [-sqlauthlogin <SQL authenticated database user>]\r\n    [-sqlauthpassword <password>]\r\n\r\n    -action list\r\n\r\n    -action stop\r\n       [-f (suppress prompts)]\r\n\r\n    -action start\r\n       -farmserviceaccount <DOMAIN\\name> (service credentials)\r\n       [-farmservicepassword <password>]\r\n\r\n    -action attachcontentdatabase\r\n       [-databaseserver <server\\instance> (default: " + databaseParameter.DefaultDatabaseServer + ")]\r\n       -databasename <content database name>\r\n       [-searchserver <search server name> (default: " + SPServer.Local.Name + ")]\r\n\r\n    -action detachcontentdatabase\r\n       [-databaseserver <server\\instance> (default: " + databaseParameter.DefaultDatabaseServer + ")]\r\n       -databasename <content database name>\r\n       [-f (suppress prompts)]\r\n       \r\n    -action fullcrawlstart\r\n       \r\n    -action fullcrawlstop";
		}
	}

	internal override void MakeDefaultParameters()
	{
		ActionParameter actionParameter = new ActionParameter();
		base.Parameters.Add("f", new Parameter("f", new Field(null, required: false), null));
		base.Parameters.Add("action", actionParameter);
		base.Parameters.Add("indexlocation", new Parameter("indexlocation", new Field(null, required: false), new LocationValidator()));
		AccountParameter accountParameter = new AccountParameter(actionParameter, "farmserviceaccount", requiredByDefault: true);
		base.Parameters.Add("farmserviceaccount", accountParameter);
		base.Parameters.Add("farmservicepassword", new PasswordParameter(accountParameter, "farmservicepassword"));
		AccountParameter accountParameter2 = new AccountParameter(actionParameter, "farmcontentaccessaccount", requiredByDefault: false);
		base.Parameters.Add("farmcontentaccessaccount", accountParameter2);
		base.Parameters.Add("farmcontentaccesspassword", new PasswordParameter(accountParameter2, "farmcontentaccesspassword"));
		base.Parameters.Add("database", new DatabaseParameter(DefaultBuilder, actionParameter));
		base.Parameters.Add("farmperformancelevel", new PerformanceLevelParameter());
		base.Parameters.Add("searchserver", new SearchServerParameter());
	}

	internal override int GetParameterPosition(string argument)
	{
		int result = 0;
		switch (argument)
		{
		case "databasename":
			result = 1;
			break;
		case "sqlauthlogin":
			result = 2;
			break;
		case "sqlauthpassword":
			result = 3;
			break;
		}
		return result;
	}

	internal override void Execute()
	{
		m_Outcome = Result.Success;
		try
		{
			if (SPServer.Local == null)
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
			}
			ActionParameter actionParameter = base.Parameters["action"] as ActionParameter;
			if (actionParameter.IsSpecified && (actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.List || actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.FullCrawlStart || actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.FullCrawlStop))
			{
				if (!actionParameter.Run(ref m_OutputBuilder))
				{
					m_Outcome = Result.Error;
				}
				return;
			}
			SPSearchServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
			if (value == null)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.NoSearchServiceInstanceOnServer), new object[1] { SPServer.Local.Name }));
			}
			SPSearchDatabase searchDatabase = value.SearchDatabase;
			Parameter parameter = null;
			if (actionParameter.IsSpecified)
			{
				if (actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.Stop)
				{
					parameter = base.Parameters["f"];
					if (!parameter.IsSpecified && !Continue(StringResourceManager.GetString(LocStringId.stsadm_SPSearch_StopPrompt), StringResourceManager.GetString(LocStringId.stsadm_OperationCanceled)))
					{
						return;
					}
				}
				else if (actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.DetachContentDatabase)
				{
					parameter = base.Parameters["f"];
					if (!parameter.IsSpecified && !Continue(StringResourceManager.GetString(LocStringId.stsadm_SPSearch_DetachPrompt), StringResourceManager.GetString(LocStringId.stsadm_OperationCanceled)))
					{
						return;
					}
				}
			}
			AccountParameter accountParameter = base.Parameters["farmserviceaccount"] as AccountParameter;
			AccountParameter accountParameter2 = base.Parameters["farmcontentaccessaccount"] as AccountParameter;
			if (!actionParameter.IsSpecified || actionParameter.Action != Microsoft.Search.Administration.CommandLine.Action.Stop)
			{
				SPSearchService sPSearchService = value.Service as SPSearchService;
				parameter = base.Parameters["farmperformancelevel"];
				if (parameter.IsSpecified)
				{
					sPSearchService.PerformanceLevel = (parameter as PerformanceLevelParameter).PerformanceLevel;
					sPSearchService.Update();
				}
				DatabaseParameter databaseParameter = base.Parameters["database"] as DatabaseParameter;
				if (databaseParameter.IsSpecified)
				{
					switch (actionParameter.Action)
					{
					case Microsoft.Search.Administration.CommandLine.Action.AttachContentDatabase:
					case Microsoft.Search.Administration.CommandLine.Action.DetachContentDatabase:
					{
						string server = null;
						string instance = null;
						SPSqlConnectionString.SplitServerAndInstance(databaseParameter.DatabaseServer, out server, out instance);
						SPServer sPServer = SPFarm.Local.Servers[server];
						if (sPServer == null)
						{
							throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.NoServer), new object[1] { server }));
						}
						SPDatabaseServiceInstance value2 = sPServer.ServiceInstances.GetValue<SPDatabaseServiceInstance>(instance);
						if (value2 == null)
						{
							throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.NoSqlInstance), new object[1] { databaseParameter.DatabaseServer }));
						}
						SPContentDatabase value3 = value2.Databases.GetValue<SPContentDatabase>(databaseParameter.DatabaseName);
						if (value3 == null)
						{
							throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.NoDatabase), new object[2] { databaseParameter.DatabaseName, databaseParameter.DatabaseServer }));
						}
						value3 = value3.Clone() as SPContentDatabase;
						if (actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.AttachContentDatabase)
						{
							parameter = base.Parameters["searchserver"];
							string value4 = parameter.GetValue();
							SPSearchServiceInstance sPSearchServiceInstance = value;
							if (!SPServer.Local.Name.Equals(value4, StringComparison.OrdinalIgnoreCase))
							{
								SPServer sPServer2 = SPFarm.Local.Servers[value4];
								if (sPServer2 == null)
								{
									throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.NoServer), new object[1] { value4 }));
								}
								sPSearchServiceInstance = sPServer2.ServiceInstances.GetValue<SPSearchServiceInstance>();
								if (sPSearchServiceInstance == null)
								{
									throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.NoSearchServiceInstanceOnServer), new object[1] { value4 }));
								}
							}
							value3.SearchServiceInstance = sPSearchServiceInstance;
						}
						else
						{
							value3.SearchServiceInstance = null;
						}
						value3.Update();
						break;
					}
					case Microsoft.Search.Administration.CommandLine.Action.None:
					case Microsoft.Search.Administration.CommandLine.Action.Start:
					{
						bool flag = true;
						if (searchDatabase != null)
						{
							if (searchDatabase.Name.Equals(databaseParameter.DatabaseName, StringComparison.InvariantCultureIgnoreCase) && searchDatabase.ServiceInstance.NormalizedDataSource.Equals(databaseParameter.DatabaseServer, StringComparison.InvariantCultureIgnoreCase) && ((string.IsNullOrEmpty(searchDatabase.Username) && string.IsNullOrEmpty(databaseParameter.SqlAuthLogin)) || (!string.IsNullOrEmpty(searchDatabase.Username) && !string.IsNullOrEmpty(databaseParameter.SqlAuthLogin) && searchDatabase.Username.Equals(databaseParameter.SqlAuthLogin, StringComparison.InvariantCultureIgnoreCase) && ((string.IsNullOrEmpty(searchDatabase.Password) && string.IsNullOrEmpty(databaseParameter.SqlAuthPassword)) || (!string.IsNullOrEmpty(searchDatabase.Password) && !string.IsNullOrEmpty(databaseParameter.SqlAuthPassword) && searchDatabase.Password.Equals(databaseParameter.SqlAuthPassword, StringComparison.InvariantCultureIgnoreCase))))))
							{
								flag = false;
							}
							else
							{
								if (searchDatabase.Status == SPObjectStatus.Disabled && value.Status == SPObjectStatus.Disabled)
								{
									if (searchDatabase.Name.Equals(databaseParameter.DatabaseName, StringComparison.InvariantCultureIgnoreCase) && searchDatabase.ServiceInstance.NormalizedDataSource.Equals(databaseParameter.DatabaseServer, StringComparison.InvariantCultureIgnoreCase))
									{
										flag = false;
									}
								}
								else if (searchDatabase.Status == SPObjectStatus.Online && value.Status == SPObjectStatus.Online)
								{
									flag = false;
									if (!string.IsNullOrEmpty(databaseParameter.DatabaseName) && !searchDatabase.Name.Equals(databaseParameter.DatabaseName, StringComparison.InvariantCultureIgnoreCase))
									{
										m_OutputBuilder.Append(StringResourceManager.GetString(LocStringId.SPSearch_CannotChangeDatabaseName));
										m_Outcome = Result.Error;
										return;
									}
									if (!string.IsNullOrEmpty(databaseParameter.DatabaseServer) && !searchDatabase.ServiceInstance.NormalizedDataSource.Equals(databaseParameter.DatabaseServer, StringComparison.InvariantCultureIgnoreCase))
									{
										m_OutputBuilder.Append(StringResourceManager.GetString(LocStringId.SPSearch_CannotChangeDatabaseServer));
										m_Outcome = Result.Error;
										return;
									}
								}
								searchDatabase.Username = databaseParameter.SqlAuthLogin;
								searchDatabase.Password = databaseParameter.SqlAuthPassword;
								searchDatabase.Update();
							}
						}
						if (!flag)
						{
							break;
						}
						SPSearchDatabase sPSearchDatabase = SPSearchDatabase.Create(new SqlConnectionStringBuilder(databaseParameter.ConnectionString));
						sPSearchDatabase.Provision();
						try
						{
							value.SearchDatabase = sPSearchDatabase;
							value.Update();
						}
						catch
						{
							try
							{
								sPSearchDatabase.Delete();
							}
							catch
							{
							}
							throw;
						}
						if (searchDatabase != null)
						{
							searchDatabase.Delete();
						}
						break;
					}
					}
				}
				parameter = base.Parameters["indexlocation"];
				string value5 = parameter.GetValue();
				if (!string.IsNullOrEmpty(value5))
				{
					value.DefaultIndexLocation = value5;
					value.Update();
					if (value.IsConfigurationOnline)
					{
						value.UpdateIndexLocation(value5);
					}
				}
				if (accountParameter.IsSpecified)
				{
					string value6 = accountParameter.GetValue();
					string text = null;
					IdentityType identityType = accountParameter.IdentityType;
					if (identityType == IdentityType.SpecificUser)
					{
						parameter = base.Parameters["farmservicepassword"];
						if (parameter.IsSpecified)
						{
							text = parameter.GetValue();
							if (!SearchAdminUtils.IsValidUserLogon(value6, SPSecureString.FromString(text)))
							{
								m_OutputBuilder.Append(StringResourceManager.GetString(LocStringId.InvalidCredentialsError));
								m_Outcome = Result.Error;
								return;
							}
						}
					}
					bool flag2 = false;
					SPProcessIdentity processIdentity = sPSearchService.ProcessIdentity;
					if (processIdentity.CurrentIdentityType != identityType || (processIdentity.CurrentIdentityType == IdentityType.SpecificUser && !string.Equals(processIdentity.Username, value6, StringComparison.OrdinalIgnoreCase)))
					{
						flag2 = true;
					}
					processIdentity.CurrentIdentityType = identityType;
					processIdentity.Username = ((identityType == IdentityType.SpecificUser) ? value6 : null);
					if (text != null && identityType == IdentityType.SpecificUser)
					{
						flag2 |= processIdentity.SetPassword(SearchAdminUtils.SecureStringFromString(text));
					}
					processIdentity.Update();
					sPSearchService.Update();
					if (flag2)
					{
						SearchAdminUtils.DeployServiceInstances(sPSearchService, reProvisionLocal: false);
					}
				}
				if (accountParameter2.IsSpecified)
				{
					string value7 = accountParameter2.GetValue();
					string strIn = null;
					IdentityType identityType2 = accountParameter2.IdentityType;
					if (identityType2 == IdentityType.SpecificUser)
					{
						parameter = base.Parameters["farmcontentaccesspassword"];
						if (parameter.IsSpecified)
						{
							strIn = parameter.GetValue();
							if (!SearchAdminUtils.IsValidUserLogon(value7, SPSecureString.FromString(strIn)))
							{
								m_OutputBuilder.Append(StringResourceManager.GetString(LocStringId.InvalidCredentialsError));
								m_Outcome = Result.Error;
								return;
							}
						}
					}
					sPSearchService.CrawlAccount = value7;
					sPSearchService.CrawlPassword = SearchAdminUtils.SecureStringFromString(strIn);
					sPSearchService.Update();
				}
			}
			if (!actionParameter.IsSpecified && (value.Status != SPObjectStatus.Online || !accountParameter.IsSpecified))
			{
				return;
			}
			if ((actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.Start || actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.Stop || actionParameter.Action == Microsoft.Search.Administration.CommandLine.Action.None) && !actionParameter.Run(ref m_OutputBuilder))
			{
				m_Outcome = Result.Error;
				return;
			}
			switch (actionParameter.Action)
			{
			case Microsoft.Search.Administration.CommandLine.Action.Stop:
				m_OutputBuilder.Append(StringResourceManager.GetString(LocStringId.StoppedSPSearch));
				break;
			case Microsoft.Search.Administration.CommandLine.Action.AttachContentDatabase:
				m_OutputBuilder.Append(StringResourceManager.GetString(LocStringId.AttachedContentDatabase));
				break;
			case Microsoft.Search.Administration.CommandLine.Action.DetachContentDatabase:
				m_OutputBuilder.Append(StringResourceManager.GetString(LocStringId.DetachedContentDatabase));
				break;
			default:
				m_OutputBuilder.Append(StringResourceManager.GetString(LocStringId.StartedSPSearch));
				break;
			}
		}
		catch (Exception ex)
		{
			m_OutputBuilder.Append(ex.Message);
			m_Outcome = Result.Error;
		}
	}
}

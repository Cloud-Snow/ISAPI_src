using System;
using System.Collections.Specialized;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration.Security;
using Microsoft.Search.Administration.CommandLine;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.CommandLine;

internal class PluggableSecurityTrimmerRegistrationCommand : Microsoft.Search.Administration.CommandLine.CommandBase
{
	internal override string HelpMessage => "\r\n    -ssp <search application name>\r\n    -id <0 - 2147483647>\r\n    -typename <assembly qualified TypeName of ISecurityTrimmer2 implementation>\r\n    -rulepath <crawl rule URL>\r\n    [-configprops <name value pairs delimited by '~'>]\r\n\r\n    Example:\r\n        stsadm -o registersecuritytrimmer -ssp \"Search Service Application\" -id 0 -typeName \"CustomSecurityTrimmerSample.CustomSecurityTrimmer, CustomSecurityTrimmerSample, Version=1.0.0.0, Culture=neutral, PublicKeyToken=fb5ca871112471c7\" -rulepath file://* -configprops name1~value1~name2~value2";

	internal override void MakeDefaultParameters()
	{
		base.Parameters.Add("ssp", new Microsoft.Search.Administration.CommandLine.Parameter("ssp", new Microsoft.Search.Administration.CommandLine.Field(null, required: true), new Microsoft.Search.Administration.CommandLine.ExistingSearchAppValidator()));
		base.Parameters.Add("id", new Microsoft.Search.Administration.CommandLine.Parameter("id", new Microsoft.Search.Administration.CommandLine.Field(null, required: true), new Microsoft.Search.Administration.CommandLine.TrimmerIdValidator()));
		base.Parameters.Add("rulepath", new Microsoft.Search.Administration.CommandLine.CrawlRuleParameter());
		base.Parameters.Add("configprops", new Microsoft.Search.Administration.CommandLine.Parameter("configprops", new Microsoft.Search.Administration.CommandLine.Field(null, required: false), new Microsoft.Search.Administration.CommandLine.ConfigurationPropertiesValidator()));
		base.Parameters.Add("typename", new Microsoft.Search.Administration.CommandLine.Parameter("typename", new Microsoft.Search.Administration.CommandLine.Field(null, required: true), new Microsoft.Search.Administration.CommandLine.PluggableSecurityTrimmerTypeNameValidator()));
		base.Parameters.Add("isprephase", new Microsoft.Search.Administration.CommandLine.Parameter("isprephase", new Microsoft.Search.Administration.CommandLine.Field("false", required: false), new Microsoft.Search.Administration.CommandLine.PluggableSecurityTrimmerTypeNameValidator()));
	}

	internal override void ValidateInput()
	{
		Microsoft.Search.Administration.CommandLine.Parameter parameter = base.Parameters["ssp"];
		string text = parameter.Validate();
		if (text != null)
		{
			m_Outcome = Microsoft.Search.Administration.CommandLine.Result.InvalidInput;
			m_OutputBuilder.Append(text);
			m_OutputBuilder.Append(Environment.NewLine);
			return;
		}
		string value = parameter.GetValue();
		SearchServiceApplication applicationByName = SearchServiceApplication.GetApplicationByName(value);
		if (applicationByName.Status != SPObjectStatus.Online)
		{
			m_Outcome = Microsoft.Search.Administration.CommandLine.Result.InvalidInput;
			m_OutputBuilder.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAppNotOnline));
			m_OutputBuilder.Append(Environment.NewLine);
		}
		else
		{
			Microsoft.Search.Administration.CommandLine.CrawlRuleParameter crawlRuleParameter = base.Parameters["rulepath"] as Microsoft.Search.Administration.CommandLine.CrawlRuleParameter;
			crawlRuleParameter.SetSearchApplication(applicationByName);
			base.ValidateInput();
		}
	}

	internal override void Execute()
	{
		m_Outcome = Microsoft.Search.Administration.CommandLine.Result.Success;
		try
		{
			Microsoft.Search.Administration.CommandLine.Parameter parameter = base.Parameters["ssp"];
			string value = parameter.GetValue();
			SearchServiceApplication applicationByName = SearchServiceApplication.GetApplicationByName(value);
			PluggableSecurityTrimmerManager.Instance.SetSearchApplicationToUse(applicationByName);
			Microsoft.Search.Administration.CommandLine.Parameter parameter2 = base.Parameters["id"];
			uint num = uint.Parse(parameter2.GetValue());
			Microsoft.Search.Administration.CommandLine.Parameter parameter3 = base.Parameters["typename"];
			string value2 = parameter3.GetValue();
			Microsoft.Search.Administration.CommandLine.Parameter parameter4 = base.Parameters["rulepath"];
			Microsoft.Search.Administration.CommandLine.Parameter parameter5 = base.Parameters["isprephase"];
			bool isPrePhaseTrimmer = bool.Parse(parameter5.GetValue());
			Microsoft.Search.Administration.CommandLine.Parameter parameter6 = base.Parameters["configprops"];
			NameValueCollection nameValueCollection = new NameValueCollection();
			if (parameter6.GetValue() != null)
			{
				string[] array = parameter6.GetValue().Split(new char[1] { '~' }, StringSplitOptions.RemoveEmptyEntries);
				for (int i = 0; i < array.Length; i++)
				{
					string name = array[i++];
					if (i < array.Length)
					{
						nameValueCollection[name] = array[i];
					}
				}
			}
			Content content = new Content(applicationByName);
			CrawlRule crawlRule = null;
			foreach (CrawlRule crawlRule2 in content.CrawlRules)
			{
				if (crawlRule2.Path.Equals(parameter4.GetValue()))
				{
					crawlRule2.PluggableSecurityTrimmerId = Convert.ToInt32(num);
					crawlRule2.Update();
					crawlRule = crawlRule2;
				}
			}
			if (crawlRule == null)
			{
				throw new InvalidProgramException();
			}
			PluggableSecurityTrimmerManager.Instance.RegisterPluggableSecurityTrimmer(Convert.ToInt32(num), value2, nameValueCollection, isPrePhaseTrimmer);
			m_OutputBuilder.Append(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_RegisteredTrimmerSuccess), new object[3] { value2, num, crawlRule.Path }));
			m_OutputBuilder.Append(Environment.NewLine);
			foreach (string key in nameValueCollection.Keys)
			{
				m_OutputBuilder.Append(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_TrimmerProperty), new object[2]
				{
					key,
					nameValueCollection[key]
				}));
				m_OutputBuilder.Append(Environment.NewLine);
			}
			m_OutputBuilder.Append(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.stsadm_RegisteredTrimmerFullCrawlNote));
		}
		catch (Exception ex)
		{
			m_OutputBuilder.Append(ex.Message);
			m_Outcome = Microsoft.Search.Administration.CommandLine.Result.Error;
		}
	}
}

using System;
using System.Collections.Generic;
using System.Text;
using Microsoft.SharePoint.Instrumentation.Utilities;

namespace Microsoft.SharePoint.Instrumentation.DataContract;

internal class PiiDictionary
{
	private enum PiiType
	{
		None,
		General,
		Email,
		Url,
		UserLogin
	}

	private Dictionary<string, string> dictAliasValue = new Dictionary<string, string>();

	private Dictionary<string, string> dictNameAlias = new Dictionary<string, string>();

	private Dictionary<string, object> dictNameObject = new Dictionary<string, object>();

	public string this[string name]
	{
		get
		{
			return dictAliasValue[dictNameAlias[name]];
		}
		set
		{
			string key = dictNameAlias[name];
			dictAliasValue[key] = value.ToString();
			dictNameObject[name] = value;
		}
	}

	public void Add(string name, GeneralPii value)
	{
		AddNameObjectPair(name, value);
	}

	public void Add(string name, string value)
	{
		AddNameObjectPair(name, value);
	}

	public string SerializeToJson()
	{
		return EventHelper.SerializeObjectToJson(dictAliasValue);
	}

	public PiiDictionary DeserializeFromJson(string jsonString)
	{
		dictAliasValue = (Dictionary<string, string>)EventHelper.DeserializeFromJson(jsonString, typeof(Dictionary<string, string>));
		dictNameAlias.Clear();
		dictNameObject.Clear();
		foreach (string key in dictAliasValue.Keys)
		{
			KeyValuePair<string, object> nameObject = GetNameObject(key, dictAliasValue[key]);
			dictNameAlias.Add(nameObject.Key, key);
			dictNameObject.Add(nameObject.Key, nameObject.Value);
		}
		return this;
	}

	private void AddNameObjectPair(string name, object value)
	{
		string alias = GetAlias(name, value);
		if (dictAliasValue.ContainsKey(alias) || dictNameAlias.ContainsKey(name))
		{
			throw new ArgumentException(name);
		}
		dictAliasValue.Add(alias, value.ToString());
		dictNameAlias.Add(name, alias);
		dictNameObject.Add(name, value);
	}

	private KeyValuePair<string, object> GetNameObject(string alias, string valueString)
	{
		Dictionary<string, PiiType> dictionary = new Dictionary<string, PiiType>();
		dictionary.Add("<email:", PiiType.Email);
		dictionary.Add("<url:", PiiType.Url);
		dictionary.Add("<userlogin:", PiiType.UserLogin);
		PiiType piiType = PiiType.None;
		string key = alias;
		foreach (string key2 in dictionary.Keys)
		{
			if (alias.StartsWith(key2))
			{
				key = alias.Substring(key2.Length, alias.Length - key2.Length - 1);
				piiType = dictionary[key2];
			}
		}
		if (alias.StartsWith("<"))
		{
			key = alias.Substring(1, alias.Length - 2);
			piiType = PiiType.General;
		}
		object obj = null;
		return new KeyValuePair<string, object>(key, piiType switch
		{
			PiiType.Email => new EmailPii(valueString), 
			PiiType.Url => new UrlPii(valueString), 
			PiiType.UserLogin => new UserLoginPii(valueString), 
			PiiType.General => new GeneralPii(valueString), 
			_ => valueString, 
		});
	}

	private string GetAlias(string name, object value)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (value == null)
		{
			return name;
		}
		if (value is UserLoginPii)
		{
			return stringBuilder.Append("<userlogin:").Append(name).Append('>')
				.ToString();
		}
		if (value is UrlPii)
		{
			return stringBuilder.Append("<url:").Append(name).Append('>')
				.ToString();
		}
		if (value is EmailPii)
		{
			return stringBuilder.Append("<email:").Append(name).Append('>')
				.ToString();
		}
		if (value is GeneralPii)
		{
			return stringBuilder.Append("<").Append(name).Append('>')
				.ToString();
		}
		return name;
	}
}

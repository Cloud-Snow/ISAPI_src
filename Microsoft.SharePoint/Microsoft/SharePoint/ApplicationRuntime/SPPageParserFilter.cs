using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web.Compilation;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.ApplicationRuntime;

[PermissionSet(SecurityAction.LinkDemand, Unrestricted = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPPageParserFilter : PageParserFilter
{
	private static string[] _directivesAllowed = new string[11]
	{
		"page", "control", "master", "mastertype", "register", "previouspage", "previouspagetype", "reference", "assembly", "import",
		"implements"
	};

	private static string[] _pageAttributesAllowed = new string[31]
	{
		"autoeventwireup", "buffer", "classname", "clienttarget", "codebehind", "codepage", "compileroptions", "contenttype", "culture", "debug",
		"description", "enabletheming", "enableviewstate", "errorpage", "explicit", "inherits", "language", "lcid", "linepragmas", "maincontentid",
		"maintainscrollpositiononpostback", "masterpagefile", "responsencoding", "smartnavigation", "strict", "stylesheettheme", "targetschema", "theme", "title", "uiculture",
		"warninglevel"
	};

	private static string[] _controlAttributesAllowed = new string[14]
	{
		"autoeventwireup", "classname", "codebehind", "compileroptions", "debug", "description", "enableviewstate", "explicit", "inherits", "language",
		"linepragmas", "strict", "targetschema", "warninglevel"
	};

	private static string[] _masterAttributesAllowed = new string[17]
	{
		"autoeventwireup", "classname", "compileroptions", "codebehind", "debug", "description", "enabletheming", "enableviewstate", "explicit", "inherits",
		"language", "linepragmas", "masterpagefile", "strict", "targetschema", "title", "warninglevel"
	};

	private static string[] _masterTypeAttributesAllowed = new string[2] { "typename", "virtualpath" };

	private static string[] _registerAttributesAllowed = new string[5] { "assembly", "namespace", "src", "tagprefix", "tagname" };

	private static string[] _previousPageAttributesAllowed = new string[2] { "typename", "virtualpath" };

	private static string[] _previousPageTypeAttributesAllowed = new string[2] { "typename", "virtualpath" };

	private static string[] _referenceAttributesAllowed = new string[3] { "control", "page", "virtualpath" };

	private static string[] _assemblyAttributesAllowed = new string[2] { "name", "src" };

	private static string[] _importAttributesAllowed = new string[1] { "namespace" };

	private static string[] _implementsAttributesAllowed = new string[1] { "interface" };

	private SafeControls _safeControls;

	private string _cacheKey;

	private bool _isAppWeb;

	private PageParserSettings _pageParserSettings;

	private SafeModeDefaults _safeModeDefaults;

	private bool _exclusion;

	private bool _IsMasterPage;

	private bool _pageContainsWebPartZones;

	private bool _ignoreClassName;

	private List<string> _allowedUserControlVirtualPaths;

	private List<Type> _allowUserControlTypes;

	private static Dictionary<string, Dictionary<string, string>> _allowedDirectives;

	public override bool AllowCode
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (_exclusion)
			{
				return true;
			}
			return _pageParserSettings.AllowServerSideScript;
		}
	}

	public override int NumberOfControlsAllowed
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (_exclusion)
			{
				return -1;
			}
			return _safeModeDefaults.MaxControls;
		}
	}

	public override int TotalNumberOfDependenciesAllowed
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (_exclusion)
			{
				return -1;
			}
			return _safeModeDefaults.TotalFileDependencies;
		}
	}

	public override int NumberOfDirectDependenciesAllowed
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (_exclusion)
			{
				return -1;
			}
			return _safeModeDefaults.DirectFileDependencies;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Initialize()
	{
		if (SPRequestModule.IsExcludedPath(base.VirtualPath))
		{
			if (SPRequestModule.IsUntrustedLayoutsPath(base.VirtualPath))
			{
				_pageParserSettings = PageParserSettings.DefaultSettings;
				_safeModeDefaults = SafeModeSettings.SafeModeDefaults;
				_safeControls = SPContext.Current.Web.SafeControls;
				_cacheKey = null;
				_ignoreClassName = true;
			}
			else
			{
				_exclusion = true;
				_pageParserSettings = null;
				_safeControls = null;
			}
		}
		else
		{
			_pageParserSettings = SPVirtualFile.GetEffectivePageParserSettings(base.VirtualPath, out _safeControls, out _cacheKey, out _isAppWeb);
			_safeModeDefaults = SafeModeSettings.SafeModeDefaults;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void ParseComplete(ControlBuilder rootBuilder)
	{
		if (_pageContainsWebPartZones && _IsMasterPage)
		{
			throw new WebPartPageUserException(SPResource.GetString("WebpartZoneNotAllowedOnMaster"));
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override CompilationMode GetCompilationMode(CompilationMode current)
	{
		if (_exclusion)
		{
			return current;
		}
		return _pageParserSettings.CompilationMode;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool AllowControl(Type controlType, ControlBuilder childBuilder)
	{
		bool flag = false;
		string unsafeErrorMessage = null;
		if (_exclusion)
		{
			flag = true;
		}
		else
		{
			if (IsTypeOrSubclass(typeof(WebPartZoneBase), controlType))
			{
				_pageContainsWebPartZones = true;
			}
			if (IsTypeOrSubclass(typeof(ObjectTagBuilder), childBuilder.GetType()))
			{
				flag = false;
			}
			else if ((IsTypeOrSubclass(typeof(Control), controlType) || !_safeModeDefaults.ControlCompatMode) && !_pageParserSettings.AllowUnsafeControls)
			{
				flag = _safeControls.IsSafeControl(_isAppWeb, controlType, out unsafeErrorMessage);
				if (!flag && IsTypeOrSubclass(typeof(UserControl), controlType) && _allowedUserControlVirtualPaths != null)
				{
					if (_allowUserControlTypes == null)
					{
						_allowUserControlTypes = new List<Type>(_allowedUserControlVirtualPaths.Count);
						foreach (string allowedUserControlVirtualPath in _allowedUserControlVirtualPaths)
						{
							Type compiledType = BuildManager.GetCompiledType(allowedUserControlVirtualPath);
							_allowUserControlTypes.Add(compiledType);
						}
					}
					foreach (Type allowUserControlType in _allowUserControlTypes)
					{
						if (controlType.Equals(allowUserControlType))
						{
							flag = true;
							break;
						}
					}
				}
				if (flag)
				{
					flag = AllowControlProperties(controlType, childBuilder);
				}
			}
			else
			{
				if (!_pageParserSettings.AllowUnsafeControls && !_safeControls.IsSafeControl(_isAppWeb, controlType, out var _))
				{
					ULS.SendTraceTag(2744449u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.High, "Allowing ControlCompatMode=true class on page. Class: {0}, VirtualPath: {1}, TagName: {2}", controlType.AssemblyQualifiedName, base.VirtualPath, childBuilder.TagName);
				}
				flag = true;
			}
		}
		if (!flag && unsafeErrorMessage != null)
		{
			throw new SafeControls.UnsafeControlException(SPResource.GetString("UnsafeControlPageParserFilterError", controlType.FullName, unsafeErrorMessage));
		}
		return flag;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool AllowBaseType(Type baseType)
	{
		_IsMasterPage = IsTypeOrSubclass(typeof(MasterPage), baseType);
		string unsafeErrorMessage = null;
		bool flag = false;
		flag = _exclusion || _pageParserSettings.AllowUnsafeControls || _safeControls.IsSafeControl(_isAppWeb, baseType, out unsafeErrorMessage);
		if (!flag && unsafeErrorMessage != null)
		{
			throw new SafeControls.UnsafeControlException(SPResource.GetString("UnsafeBaseTypePageParserFilterError", baseType.FullName, unsafeErrorMessage));
		}
		return flag;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool AllowVirtualReference(string referenceVirtualPath, VirtualReferenceType referenceType)
	{
		bool flag = false;
		if (_exclusion)
		{
			flag = SPRequestModule.IsExcludedPath(referenceVirtualPath);
		}
		else
		{
			switch (referenceType)
			{
			case VirtualReferenceType.Page:
				flag = !SPRequestModule.IsExcludedPath(referenceVirtualPath);
				break;
			case VirtualReferenceType.Master:
				flag = !SPRequestModule.IsExcludedPath(referenceVirtualPath);
				break;
			case VirtualReferenceType.UserControl:
				flag = _pageParserSettings.AllowUnsafeControls || _safeControls.IsSafeControl(_isAppWeb, referenceVirtualPath);
				if (flag)
				{
					if (_allowedUserControlVirtualPaths == null)
					{
						_allowedUserControlVirtualPaths = new List<string>(10);
					}
					_allowedUserControlVirtualPaths.Add(referenceVirtualPath);
					_allowUserControlTypes = null;
				}
				break;
			default:
				flag = false;
				break;
			}
		}
		return flag;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool AllowServerSideInclude(string includeVirtualPath)
	{
		if (_exclusion)
		{
			return SPRequestModule.IsExcludedPath(includeVirtualPath);
		}
		string message = SPResource.GetString("FileNotFound");
		throw new FileNotFoundException(message);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void PreprocessDirective(string directiveName, IDictionary attributes)
	{
		if (_exclusion || directiveName == null)
		{
			return;
		}
		Dictionary<string, Dictionary<string, string>> allowedDirectives = GetAllowedDirectives();
		if (allowedDirectives.TryGetValue(directiveName, out var value))
		{
			if (attributes == null)
			{
				return;
			}
			string text = directiveName.ToUpperInvariant();
			if (string.Equals("PAGE", text))
			{
				attributes.Remove("enableviewstatemac");
			}
			foreach (DictionaryEntry attribute in attributes)
			{
				string text2 = (string)attribute.Key;
				if (value.ContainsKey(text2))
				{
					continue;
				}
				bool flag = false;
				string text3 = text2.ToUpperInvariant();
				string text4;
				if (text3.StartsWith("META:"))
				{
					flag = true;
				}
				else if ((text4 = text) != null && text4 == "PAGE")
				{
					switch (text3)
					{
					case "ENABLESESSIONSTATE":
						flag = _pageParserSettings.AllowServerSideScript;
						break;
					case "TRACE":
					case "TRACEMODE":
						flag = _safeModeDefaults.AllowPageLevelTrace;
						break;
					}
				}
				if (!flag)
				{
					throw new WebPartPageUserException(SPResource.GetString("DirectiveAttributeNotAllowed", text2, directiveName));
				}
			}
			switch (text)
			{
			case "PAGE":
			case "MASTER":
			case "CONTROL":
				if (attributes["classname"] == null && !_ignoreClassName)
				{
					string value2 = MakeValidClassName(_cacheKey);
					if (!string.IsNullOrEmpty(value2))
					{
						attributes["classname"] = value2;
					}
				}
				break;
			}
			return;
		}
		throw new WebPartPageUserException(SPResource.GetString("DirectiveNotAllowed", directiveName));
	}

	private bool AllowControlProperties(Type controlType, ControlBuilder childBuilder)
	{
		if (IsTypeOrSubclass(typeof(DataBoundControl), controlType) || IsTypeOrSubclass(typeof(Repeater), controlType))
		{
			ObjectPersistData objectPersistData = childBuilder.GetObjectPersistData();
			if (objectPersistData != null && objectPersistData.AllPropertyEntries != null)
			{
				foreach (PropertyEntry allPropertyEntry in objectPersistData.AllPropertyEntries)
				{
					string name = allPropertyEntry.Name;
					if (string.Compare(name, "SelectMethod", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(name, "UpdateMethod", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(name, "InsertMethod", StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(name, "DeleteMethod", StringComparison.OrdinalIgnoreCase) == 0)
					{
						ULS.SendTraceTag(2495004u, ULSCat.msoulscat_WSS_Runtime, ULSTraceLevel.Medium, "Modelbinding on control is not allowed. Control: {0}, Method: {1}", controlType, name);
						return false;
					}
				}
			}
		}
		return true;
	}

	private bool IsTypeOrSubclass(Type typeBase, Type typeOrSubclass)
	{
		if (!typeOrSubclass.Equals(typeBase))
		{
			return typeOrSubclass.IsSubclassOf(typeBase);
		}
		return true;
	}

	private static string MakeValidClassName(string cacheKey)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(cacheKey))
		{
			if (char.IsDigit(cacheKey[0]))
			{
				stringBuilder.Append('_');
			}
			for (int i = 0; i < cacheKey.Length; i++)
			{
				if (char.IsLetterOrDigit(cacheKey[i]))
				{
					stringBuilder.Append(cacheKey[i]);
				}
				else
				{
					stringBuilder.Append('_');
				}
			}
		}
		return stringBuilder.ToString();
	}

	private Dictionary<string, Dictionary<string, string>> GetAllowedDirectives()
	{
		if (_allowedDirectives == null)
		{
			Dictionary<string, Dictionary<string, string>> dictionary = new Dictionary<string, Dictionary<string, string>>(_directivesAllowed.Length, StringComparer.OrdinalIgnoreCase);
			string[][] array = new string[11][]
			{
				_pageAttributesAllowed, _controlAttributesAllowed, _masterAttributesAllowed, _masterTypeAttributesAllowed, _registerAttributesAllowed, _previousPageAttributesAllowed, _previousPageTypeAttributesAllowed, _referenceAttributesAllowed, _assemblyAttributesAllowed, _importAttributesAllowed,
				_implementsAttributesAllowed
			};
			for (int i = 0; i < _directivesAllowed.Length; i++)
			{
				dictionary.Add(_directivesAllowed[i], MakeDirectiveAttributesDictionary(array[i]));
			}
			_allowedDirectives = dictionary;
		}
		return _allowedDirectives;
	}

	private Dictionary<string, string> MakeDirectiveAttributesDictionary(string[] allowedAttributes)
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>(allowedAttributes.Length, StringComparer.OrdinalIgnoreCase);
		foreach (string key in allowedAttributes)
		{
			dictionary.Add(key, null);
		}
		return dictionary;
	}
}

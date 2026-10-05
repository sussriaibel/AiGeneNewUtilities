using System;

// Minimal stubs for PMLNet types used by project when vendor assemblies are not present.
// Included only when IncludeMicrostation property is not set (see csproj conditional).

[AttributeUsage(AttributeTargets.Method | AttributeTargets.Class, AllowMultiple = false)]
public class PMLNetCallableAttribute : Attribute
{
    public PMLNetCallableAttribute() { }
}

// Placeholder marker type
public class PMLNetCallable { }

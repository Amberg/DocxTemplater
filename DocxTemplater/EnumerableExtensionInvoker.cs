using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;
using Microsoft.CSharp.RuntimeBinder;

namespace DocxTemplater
{
    /// <summary>
    /// Calls the extension methods of <see cref="Enumerable"/> on a model value, e.g. <c>ds.Items.Count()</c>.
    /// Model values are accessed with dynamic dispatch, which knows no extension methods. Only the methods of
    /// <see cref="Enumerable"/> are reachable: no other static class, and no method that needs a lambda.
    /// </summary>
    internal static class EnumerableExtensionInvoker
    {
        // by the name used in the template: member invocation on the model ignores the case
        private static readonly Dictionary<string, string> MethodNames = typeof(Enumerable)
            .GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Where(x => x.IsDefined(typeof(ExtensionAttribute), false))
            .Select(x => x.Name)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToDictionary(x => x, StringComparer.OrdinalIgnoreCase);

        private static readonly ConcurrentDictionary<(string Name, int ArgumentCount), Func<object, object[], object>> Invokers = new();

        /// <returns><c>false</c> if <paramref name="target"/> is no sequence or <see cref="Enumerable"/> has no such method.</returns>
        /// <exception cref="RuntimeBinderException">No overload of the method fits the arguments.</exception>
        public static bool TryInvoke(object target, string name, object[] args, out object result)
        {
            result = null;
            if (target is not IEnumerable || !MethodNames.TryGetValue(name, out var methodName))
            {
                return false;
            }
            var invoker = Invokers.GetOrAdd((methodName, args.Length), key => CreateInvoker(key.Name, key.ArgumentCount));
            result = invoker(target, args);
            return true;
        }

        // (target, args) => Enumerable.Name(target, args[0], ...) - bound by the C# runtime binder with the runtime
        // types of the values, so overloads and type arguments are resolved as the compiler would
        private static Func<object, object[], object> CreateInvoker(string name, int argumentCount)
        {
            var argumentInfos = new CSharpArgumentInfo[argumentCount + 2];
            argumentInfos[0] = CSharpArgumentInfo.Create(CSharpArgumentInfoFlags.UseCompileTimeType | CSharpArgumentInfoFlags.IsStaticType, null);
            for (int i = 1; i < argumentInfos.Length; i++)
            {
                argumentInfos[i] = CSharpArgumentInfo.Create(CSharpArgumentInfoFlags.None, null);
            }
            var binder = Microsoft.CSharp.RuntimeBinder.Binder.InvokeMember(CSharpBinderFlags.None, name, null, typeof(EnumerableExtensionInvoker), argumentInfos);

            var target = Expression.Parameter(typeof(object), "target");
            var args = Expression.Parameter(typeof(object[]), "args");
            var callArguments = new List<Expression> { Expression.Constant(typeof(Enumerable), typeof(Type)), target };
            for (int i = 0; i < argumentCount; i++)
            {
                callArguments.Add(Expression.ArrayIndex(args, Expression.Constant(i)));
            }
            var call = Expression.Dynamic(binder, typeof(object), callArguments);
            return Expression.Lambda<Func<object, object[], object>>(call, target, args).Compile();
        }
    }
}

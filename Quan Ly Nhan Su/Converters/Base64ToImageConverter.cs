using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Data;
using System.Windows.Media.Imaging;
using TaxPersonnelManagement.Helpers;

namespace TaxPersonnelManagement.Converters
{
    public class Base64ToImageConverter : IValueConverter
    {
        private const int MaxCacheEntries = 200;
        private const int AvatarDecodePixelWidth = 120;
        private static readonly object _cacheLock = new();
        private static readonly Dictionary<string, LinkedListNode<(string Key, BitmapSource? Image)>> _cache = new();
        private static readonly LinkedList<(string Key, BitmapSource? Image)> _lruList = new();

        public static void ClearCache()
        {
            lock (_cacheLock)
            {
                _cache.Clear();
                _lruList.Clear();
            }
        }

        private static string ComputeShortKey(string base64)
        {
            byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes(base64));
            return $"{base64.Length}:{System.Convert.ToHexString(hash, 0, 8)}";
        }

        public object? Convert(object? value, Type targetType, object? parameter, CultureInfo culture)
        {
            try
            {
                var base64 = value as string;
                if (string.IsNullOrEmpty(base64))
                    return null;

                string key = ComputeShortKey(base64);
                lock (_cacheLock)
                {
                    if (_cache.TryGetValue(key, out var existingNode))
                    {
                        _lruList.Remove(existingNode);
                        _lruList.AddFirst(existingNode);
                        return existingNode.Value.Image;
                    }
                }

                byte[] binaryData = System.Convert.FromBase64String(base64);
                var img = ImageHelper.LoadAndOrientImage(binaryData, AvatarDecodePixelWidth);

                lock (_cacheLock)
                {
                    if (!_cache.ContainsKey(key))
                    {
                        var node = new LinkedListNode<(string Key, BitmapSource? Image)>((key, img));
                        _lruList.AddFirst(node);
                        _cache[key] = node;

                        while (_cache.Count > MaxCacheEntries && _lruList.Last != null)
                        {
                            var last = _lruList.Last;
                            _lruList.RemoveLast();
                            _cache.Remove(last.Value.Key);
                        }
                    }
                }

                return img;
            }
            catch
            {
                return null;
            }
        }

        public object? ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture)
        {
            return Binding.DoNothing;
        }
    }
}

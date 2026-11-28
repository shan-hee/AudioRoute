using System;
using System.IO;
using System.Threading.Tasks;
using Microsoft.UI.Xaml.Media.Imaging;
using Windows.Storage;
using Windows.Storage.FileProperties;

namespace AudioRoute;

public static class AppIconService
{
    private static readonly TimeSpan IconCacheDuration = TimeSpan.FromMinutes(30);
    private const int MaxIconCacheEntries = 128;
    private static readonly ExpiringCache<IconCacheKey, Task<BitmapImage?>> IconCache = new(IconCacheDuration, MaxIconCacheEntries);

    public static bool TryGetCachedIcon(string executablePath, out BitmapImage? icon, uint size = 32)
    {
        icon = null;
        if (string.IsNullOrWhiteSpace(executablePath))
            return false;

        var cacheKey = CreateCacheKey(executablePath, size);
        if (IconCache.TryGetValue(cacheKey, out var cachedTask) &&
            cachedTask is not null &&
            cachedTask.IsCompletedSuccessfully &&
            cachedTask.Result is not null)
        {
            icon = cachedTask.Result;
            return true;
        }

        return false;
    }

    public static Task<BitmapImage?> TryLoadIconAsync(string executablePath, uint size = 32)
    {
        if (string.IsNullOrWhiteSpace(executablePath))
            return Task.FromResult<BitmapImage?>(null);

        var cacheKey = CreateCacheKey(executablePath, size);
        if (IconCache.TryGetValue(cacheKey, out var cachedIcon) && cachedIcon is not null)
            return cachedIcon;

        if (!File.Exists(cacheKey.ExecutablePath))
            return Task.FromResult<BitmapImage?>(null);

        var loadTask = LoadIconAndPruneOnFailureAsync(cacheKey);
        IconCache.Set(cacheKey, loadTask);
        return loadTask;
    }

    private static IconCacheKey CreateCacheKey(string executablePath, uint size)
    {
        try
        {
            return new IconCacheKey(Path.GetFullPath(executablePath), size);
        }
        catch
        {
            return new IconCacheKey(executablePath, size);
        }
    }

    private static async Task<BitmapImage?> LoadIconAndPruneOnFailureAsync(IconCacheKey cacheKey)
    {
        var bitmap = await LoadIconAsync(cacheKey.ExecutablePath, cacheKey.Size);
        if (bitmap is null)
            IconCache.Remove(cacheKey);

        return bitmap;
    }

    private static async Task<BitmapImage?> LoadIconAsync(string executablePath, uint size)
    {
        try
        {
            var file = await StorageFile.GetFileFromPathAsync(executablePath);
            using var thumbnail = await file.GetThumbnailAsync(
                ThumbnailMode.SingleItem,
                size,
                ThumbnailOptions.UseCurrentScale);

            if (thumbnail is null)
                return null;

            var bitmap = new BitmapImage();
            await bitmap.SetSourceAsync(thumbnail);
            return bitmap;
        }
        catch
        {
            return null;
        }
    }

    private readonly record struct IconCacheKey(string ExecutablePath, uint Size);
}

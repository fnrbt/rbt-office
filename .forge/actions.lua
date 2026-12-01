local function nuget(id)
    return function(_)
        return {
            output = "package",
            base = "set -euo pipefail; python3 .forge/publish-nuget " .. id,
            packages = {
                read = { { registry = "41021897", ecosystem = "nuget" } },
                publish = { { registry = "41021897", ecosystem = "nuget", mode = "explicit", prefix = id } },
            },
        }
    end
end

return {
    select = function(ctx)
        if string.match(ctx.ref_name, "^refs/tags/v%d+%.%d+%.%d+%-desktop%.%d+$") then
            return { "release-desktop" }
        end
        if string.match(ctx.ref_name, "^refs/tags/v%d+%.%d+%.%d+") then
            return { "publish-npm", "publish-format", "publish-fable", "publish-ui",
                     "publish-word", "publish-shaper", "publish-pdf", "publish-native",
                     "publish-word-native", "publish-office-wisp", "publish-word-import",
                     "publish-spreadsheet", "publish-spreadsheet-pdf", "publish-spreadsheet-native" }
        end
        return {}
    end,
    ["release-desktop"] = function(ctx)
        local version = assert(string.match(ctx.ref_name, "^refs/tags/(v%d+%.%d+%.%d+%-desktop%.%d+)$"))
        return {
            output = "release",
            base = "set -euo pipefail; bash scripts/package-apps.sh " .. version .. " /workspace/build-output",
            packages = {
                read = { { registry = "41021897", ecosystem = "nuget" } },
            },
        }
    end,
    ["publish-npm"] = function(_)
        return {
            output = "package",
            base = ".forge/publish-npm",
            packages = {
                -- Restores the other Rbt libraries (Rbt.Vb, Rbt.Text.*, Rbt.Pdf)
                -- through the sandbox's credentialed gateway.
                read = {
                    { registry = "41021897", ecosystem = "nuget" },
                },
                publish = {
                    { registry = "41021897", ecosystem = "npm", mode = "explicit", prefix = "@rbt/office" },
                },
            },
        }
    end,
    ["publish-format"] = nuget("Rbt.OfficeFormat"),
    ["publish-fable"] = nuget("Rbt.FableUI"),
    ["publish-ui"] = nuget("Rbt.OfficeUi"),
    ["publish-word"] = nuget("Rbt.Word"),
    ["publish-shaper"] = nuget("Rbt.Word.ShaperText"),
    ["publish-pdf"] = nuget("Rbt.Word.Pdf"),
    ["publish-native"] = nuget("Rbt.OfficeNative"),
    ["publish-word-native"] = nuget("Rbt.WordNative"),
    ["publish-office-wisp"] = nuget("Rbt.OfficeWisp"),
    ["publish-word-import"] = nuget("Rbt.WordImport"),
    ["publish-spreadsheet"] = nuget("Rbt.Spreadsheet"),
    ["publish-spreadsheet-pdf"] = nuget("Rbt.Spreadsheet.Pdf"),
    ["publish-spreadsheet-native"] = nuget("Rbt.SpreadsheetNative"),
}

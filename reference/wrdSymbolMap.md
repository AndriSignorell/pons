# Symbol Replacements for Word Output

Default map of perl regex patterns (names) and their typographic
replacements (values), applied in the given order (longer tokens first).

## Usage

``` r
wrdSymbolMap()
```

## Value

a named character vector.

## Details

The map is built with
[`setNames()`](https://rdrr.io/r/stats/setNames.html): non-ASCII
patterns as argument tags, `c("\u2264" = ...)`, would be translated to
the native encoding and broken in non-UTF-8 locales.

## Examples

``` r
wrdSymbolMap()
#>                                   <=>                                    => 
#>                                   "⇔"                                   "⇒" 
#>                                   <->                                    -> 
#>                                   "↔"                                   "→" 
#>                                    <-                                    <= 
#>                                   "←"                                   "≤" 
#>                                    >=                                    != 
#>                                   "≥"                                   "≠" 
#>                            \\+/-|\\+-                             \\.\\.\\. 
#>                                   "±"                                   "…" 
#>                     (?<=\\d)--(?=\\d)                  (?<=\\d) ?x ?(?=\\d) 
#>                                   "–"                                 " × " 
#>                                  \\^2                                  \\^3 
#>                                   "²"                                   "³" 
#>   (?<=[pnN]) ?([<=>≤≥]) ?(?=[−.\\d-]) (^|(?<=[\\s (\\[;,=<>≤≥]))-(?=[\\d.]) 
#>                               " \\1 "                                   "−" 
# extend the map
map <- c(wrdSymbolMap(), "chi2" = "\u03C7\u00B2")
```

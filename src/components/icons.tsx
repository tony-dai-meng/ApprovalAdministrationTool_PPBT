const icon = (path: string, size = 16) => (
  <svg width={size} height={size} viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinejoin="round" strokeLinecap="round" aria-hidden="true">
    <path d={path} />
  </svg>
)

export const FilterIcon = () => icon('M2.500 3h11L9.500 8v5.500l-3-2V8z')
export const SwitchIcon = () => icon('M2 5.500h11M10.500 3 13 5.500 10.500 8M14 10.500H3M5.500 8 3 10.500 5.500 13')
export const SearchIcon = () => icon('M6.500 11a4.500 4.500 0 1 0 0-9 4.500 4.500 0 0 0 0 9zM10 10l4 4', 13)
export const RefreshIcon = () => icon('M13.500 8a5.500 5.500 0 1 1-1.800-4.100M13.500 1.500v3h-3', 18)

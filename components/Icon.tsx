/** Google Material Symbols (Rounded) icon. Font is loaded in app/layout.tsx. */
export default function Icon({ name, size = 18, fill = false, className = "" }: { name: string; size?: number; fill?: boolean; className?: string }) {
  return <span className={`msi ${fill ? "fill" : ""} ${className}`} style={{ fontSize: size }} aria-hidden="true">{name}</span>;
}

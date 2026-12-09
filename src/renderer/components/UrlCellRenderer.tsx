import { memo } from 'react';
import type { ICellRendererParams } from 'ag-grid-community';
import { api } from '../api';

// 识别 http(s):// 与 www. 开头的网址。排除空白和常见中英文标点，
// 避免把网址后面紧跟的中文说明或句号一起吞进去。
const URL_PATTERN = /(?:https?:\/\/|www\.)[^\s<>"'`，。、；：！？（）【】「」《》]+/gi;
// 网址紧跟在文字中时，末尾常带上句读符号，这些不属于链接。
const TRAILING_PUNCT = /[),.;!?]+$/;

type Part = { text: string; url?: string };

function splitParts(value: string): Part[] {
  const parts: Part[] = [];
  URL_PATTERN.lastIndex = 0;
  let lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = URL_PATTERN.exec(value)) !== null) {
    if (match.index > lastIndex) parts.push({ text: value.slice(lastIndex, match.index) });
    const matched = match[0];
    const trailing = matched.match(TRAILING_PUNCT);
    const raw = trailing ? matched.slice(0, -trailing[0].length) : matched;
    parts.push({ text: raw, url: /^www\./i.test(raw) ? `https://${raw}` : raw });
    if (trailing) parts.push({ text: trailing[0] });
    lastIndex = match.index + matched.length;
  }
  if (lastIndex < value.length) parts.push({ text: value.slice(lastIndex) });
  return parts.length ? parts : [{ text: value }];
}

function UrlCellRenderer(params: ICellRendererParams) {
  const value = params.value;
  if (typeof value !== 'string' || value === '') return null;
  if (!/https?:\/\/|www\./i.test(value)) return <>{value}</>;

  const handleOpen = (event: React.MouseEvent<HTMLAnchorElement>, url: string) => {
    // 阻止冒泡，避免点击链接时触发单元格选中/进入编辑。
    event.preventDefault();
    event.stopPropagation();
    void api.openExternal(url);
  };

  return (
    <span className="cell-links">
      {splitParts(value).map((part, index) =>
        part.url ? (
          <a
            key={`${index}-${part.url}`}
            className="cell-link"
            href={part.url}
            title={part.url}
            onClick={(event) => handleOpen(event, part.url as string)}
            onMouseDown={(event) => event.stopPropagation()}
          >
            {part.text}
          </a>
        ) : (
          <span key={index}>{part.text}</span>
        ),
      )}
    </span>
  );
}

export default memo(UrlCellRenderer);

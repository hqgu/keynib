// 厂商标志：SVG 来自 @lobehub/icons-static-svg（MIT）；标志本身为各厂商商标，见 NOTICE.md
// 统一垫白色圆角底：单色标志（OpenAI、Grok）在 <img> 中为黑色，深色主题下也清晰

import { makeStyles, tokens } from '@fluentui/react-components';
import { PlugConnectedRegular } from '@fluentui/react-icons';
import anthropic from '../assets/logos/anthropic.svg';
import openai from '../assets/logos/openai.svg';
import gemini from '../assets/logos/gemini.svg';
import xai from '../assets/logos/xai.svg';
import deepseek from '../assets/logos/deepseek.svg';
import glm from '../assets/logos/glm.svg';
import minimax from '../assets/logos/minimax.svg';

const LOGOS: Record<string, string> = { anthropic, openai, gemini, xai, deepseek, glm, minimax };

const useStyles = makeStyles({
  tile: {
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    flexShrink: 0,
    borderRadius: '8px',
    backgroundColor: '#fff',
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    boxSizing: 'border-box',
    color: tokens.colorNeutralForeground2,
  },
});

export function ProviderLogo({ id, size = 28 }: { id: string; size?: number }) {
  const s = useStyles();
  const src = LOGOS[id];
  return (
    <span className={s.tile} style={{ width: size, height: size, borderRadius: size <= 18 ? 4 : 8, backgroundColor: src ? '#fff' : tokens.colorNeutralBackground3 }} aria-hidden>
      {src ? <img src={src} width={Math.round(size * 0.62)} height={Math.round(size * 0.62)} alt="" /> : <PlugConnectedRegular fontSize={Math.round(size * 0.6)} />}
    </span>
  );
}

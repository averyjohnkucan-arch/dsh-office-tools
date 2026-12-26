const stockProvider = '@deepseek-ai/dsh-tool-office';
const presetProvider = '@deepseek-ai/dsh-agent-preset';
const stockTools = new Set(['office_render', 'office_convert', 'office_recalculate']);

export function withoutStockOffice(config) {
  if (!Array.isArray(config?.plugins)) return config;
  const plugins = config.plugins.filter(plugin => plugin?.name !== stockProvider);
  return plugins.length === config.plugins.length ? config : { ...config, plugins };
}

function isPreset(fiber) {
  return fiber.entry?.options.name === presetProvider;
}

export async function replaceStockOffice(ctx) {
  const presets = new Set();
  const remove = ctx.on('internal/config', function (candidate, next) {
    const config = next();
    const fiber = (candidate?.runtime || candidate?.entry) ? candidate : this;
    if (!fiber || !isPreset(fiber)) return config;
    const replacement = withoutStockOffice(config);
    if (replacement !== config) presets.add(fiber);
    return replacement;
  }, { global: true });

  for (const runtime of ctx.registry.values()) {
    for (const fiber of runtime.fibers) {
      if (isPreset(fiber) && withoutStockOffice(fiber.config) !== fiber.config) presets.add(fiber);
    }
  }
  const restart = async () => {
    for (const fiber of presets) {
      if (fiber.uid === null) continue;
      if (typeof fiber.update === 'function') await fiber.update(fiber.config, true);
      else if (typeof fiber.restart === 'function') await fiber.restart();
    }
  };
  // Presets own tool declarations. Sessions pinned to an older preset also need
  // a dispatch guard while the replacement is active.
  const unguard = ctx.tools.guard(({ name }) => stockTools.has(name)
    ? 'Stock Office tools are disabled by DSH Office Tools. Use its Office editing and export tools.'
    : undefined);

  const dispose = async () => {
    remove();
    unguard();
    await restart();
  };
  try {
    await restart();
  } catch (error) {
    await dispose();
    throw error;
  }
  return dispose;
}

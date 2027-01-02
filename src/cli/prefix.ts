// 前缀只用于显示命令。是否为专家仍由原有的会话检查决定。
export const hostPrefix = "dashbear plugin writing";
export const cliPrefix = process.env.DASHBEAR_CLI_PREFIX === hostPrefix
  ? hostPrefix
  : "dashbear-writing";

// 只渲染出厂指导与示例，保留用户覆写和原始资料。
export function hostCommands(text: string) {
  return text.replace(/\bdashbear-writing(?=[ \t])/g, hostPrefix);
}

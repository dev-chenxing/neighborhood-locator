import 园区映射 from "./parks.json";
import { 按映射匹配 } from "../core/resolver";
import type { 街道号数映射 } from "../core/types";

export function 匹配所属园区(address: string): string | undefined {
  return 按映射匹配(address, 园区映射 as 街道号数映射);
}

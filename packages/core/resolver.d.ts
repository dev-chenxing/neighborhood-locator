import type { 街道号数映射 } from "./types";
export declare function getAddressNumber(street: string, address: string): number;
export declare function 按映射匹配(address: string, 映射: 街道号数映射): string | undefined;
export declare function 匹配所属社区(address: string): string | undefined;

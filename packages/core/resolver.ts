import 街道映射 from "./streets.json";
import type { 街道号数映射 } from "./types";

export function getAddressNumber(street: string, address: string): number {
  // First try exact: 街道123号
  const exactMatch = address.match(new RegExp(`${street}(\\d+)号`));
  if (exactMatch?.[1]) return Number(exactMatch[1]);

  // Try: 街道某某123号
  let vagueMatch = address.match(new RegExp(`${street}(.+)号`));
  let candidateText: string | null = null;
  if (vagueMatch?.[1]) {
    candidateText = vagueMatch[1];
  } else {
    candidateText = address;
  }

  // Try to find the digits in the candidate text
  const digitMatches = candidateText.match(/\d+/g);
  if (digitMatches?.[0]) {
    return Number(digitMatches[0]);
  }

  return 0;
}

export function 按映射匹配(address: string, 映射: 街道号数映射): string | undefined {
  for (const street in 映射) {
    const neighborhoods = 映射[street];
    if (!neighborhoods) continue;
    if (!address.includes(street)) continue;

    for (const neighborhood of neighborhoods) {
      if (neighborhood["all"]) {
        return neighborhood["name"];
      }

      const addressNumber = getAddressNumber(street, address);
      if (neighborhood["oddity"] !== addressNumber % 2) {
        continue;
      }

      if (neighborhood["start"] && neighborhood["end"]) {
        if (neighborhood["start"] <= addressNumber && addressNumber <= neighborhood["end"]) {
          return neighborhood["name"];
        }
        continue;
      }

      return neighborhood["name"];
    }

    return undefined;
  }

  return undefined;
}

export function 匹配所属社区(address: string): string | undefined {
  return 按映射匹配(address, 街道映射 as 街道号数映射);
}

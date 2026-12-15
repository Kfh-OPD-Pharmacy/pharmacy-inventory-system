export function medicationNameMatches(name:string,query:string):boolean{
  const terms=query.trim().toLocaleLowerCase().split(/\s+/).filter(Boolean);
  if(!terms.length)return true;
  const words=name.toLocaleLowerCase().split(/[^\p{L}\p{N}]+/u).filter(Boolean);
  return terms.every(term=>words.some(word=>word.startsWith(term)));
}

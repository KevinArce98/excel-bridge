import { functionNames } from './functions';

const FUNCTION_SIGNATURES =
  '0uVR 23VVRR 11VV 11VV 0uVR 1uVR 1uVR 1uVR 01VR 01VR 00V 2uVVR 1uVR 12VV 13VV 11VV 11VV 11VV 11VV 00V 11VV 11VV 11VV 11VV 11VV 11VV 11VV 22VV 23VVR 24RRV 22VV 33VV 11VV 11VV 00V 00V 1uVR 1uVR 11VV 22VV 33VR 33VR 33VR 33VR 33VR 33VR 1uVR 33VR 22VV 14ARRV 14ARRRV 14ARRV 14ARRRV    35VV 35VV 35VV 35VV 36VV 33VRV 12VRV 00v 23VVRR 33VV 33VV 11VV 11VV 11VV 12VV 11VV 11VV 11VV 00v 11VR 11VR 11VR 35rRV    23VV 11AA   11VV           22VV 11VV 11VV 2uVVR 34VVRRV 34VVRRV   11VR    12VV  11VV 11VV 11VV 11VV 12VV 12VV 22VV 11VV 44VV 34VV 11VV   23VV 12vVR 11VV 11VV 11VV 11VV 11VR 11VR         11VV 11VV 33VV 44VV 45VV    12rV              11VV 11VA 11AA 22AA  46VV 46VV 0uVR              0uVR 11VV     33VR 11VV   1uVR 1uVR 33VR 33VR 12VV 11VV 33VR     12VV 23VV 23VV 44VV 12VV 12VV 33VV 11VV 22VV 22VV 11VV 11VV 23VVRV   25VV 23VV 00v 57VV     1uVR 1uVA 11VV 11VV 11VV 11VV 11VV 11VV 33VR         11vV   45VV     22AR         11VV        1uVR 35VV 11VV 35VV 44VV 22VV 22VV 22VV 33VV 33VV 11VV 33VV 33VV 33VV 11VV 11VV 22VV 44VV 33VV 22VV 44VV 33VV 33VV 33VV 44VV 11VV 33VV 11VV 33VV 11VV 22VV 33VV 33VV 44VV 22VA 22VA 22VA 22VA 22VA 22VA 33VVA 22VA 22VA 22VA 22VA 22VA 22VA 44VAAV 34VAAV 1uVR 1uVR 1uVR 0uVR 1uVR 1uVR 23VRV 22VRV 22VRV 22VRV 22VRV 23VRV 1uVA 22VRV 22VV    0uVV 22VV     11VV 11VV 2uVVR 23VRVR 22VRV 11VR   44VV 33VV 11VV 22VV 12VV    2uVVRV 12VV 11VR 1uVR 1uVR 1uVR 1uVR 1uVR 1uVR 1uVR 11VV 11VV 11VV 11VV 11VV 11VV 11VV 11VV 11VV 11VV 11VV 25VV';

export type OperandClass = 'R' | 'V' | 'A';

export interface FunctionSignature {
  index: number;
  minimum: number;
  maximum: number;
  returns: OperandClass;
  volatile: boolean;
  parameters: OperandClass[];
}

let signatureIndexes: Map<string, number> | undefined;
let signatureList: string[] | undefined;

export const functionSignature = (name: string): FunctionSignature | undefined => {
  signatureIndexes ??= new Map(functionNames().map((entry, index) => [entry, index]));
  signatureList ??= FUNCTION_SIGNATURES.split(' ');
  const index = signatureIndexes.get(name.toUpperCase());
  const entry = index === undefined ? undefined : signatureList[index];
  if (index === undefined || !entry) return undefined;
  const returns = entry[2];
  return {
    index,
    minimum: parseInt(entry[0], 36),
    maximum: parseInt(entry[1], 36),
    returns: returns.toUpperCase() as OperandClass,
    volatile: returns !== returns.toUpperCase(),
    parameters: entry.slice(3).split('') as OperandClass[],
  };
};

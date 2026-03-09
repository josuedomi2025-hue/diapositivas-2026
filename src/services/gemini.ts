import { GoogleGenAI, Type } from "@google/genai";
import { Slide } from "../types";

export async function generateSlidesFromSyllabus(syllabus: string): Promise<Slide[]> {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) throw new Error("API Key not found");
  
  const ai = new GoogleGenAI({ apiKey });
  const model = "gemini-3-flash-preview";
  
  const systemInstruction = `
    Actúa como un Diseñador Profesional de Diapositivas Médicas Cinemáticas.
    Tu tarea es generar el contenido para una presentación de nivel premium con estética biomédica cinematográfica.
    
    REQUISITOS DE ESTILO VISUAL:
    - La IMAGEN es el actor principal: Debe ser el centro de atención y ocupar la mayor parte del espacio visual (más del 45%).
    - Tipografía: Sans-serif blanca en negrita, con palabras clave y separadores en ROJO PURO (#FF0000) para máximo contraste.
    - Diseño: Minimalista moderno, alta fidelidad, sin elementos innecesarios.
    - Contraste: Muy alto.
    - Layout: Infografía profesional, relación de aspecto 16:9.
    
    REQUISITOS DE IMAGEN (Para el campo imagePrompt):
    - Estilo: Fotografía médica clínica de alta gama, realismo extremo, estilo documental científico premium.
    - Composición: Encuadres cinematográficos que permitan que la imagen domine la diapositiva.
    - Iluminación: Luz natural de quirófano o estudio, claroscuro dramático, rim lighting sutil.
    - Texturas: Realismo orgánico (poros, fibras, humedad), evitar el aspecto de CGI o plástico.
    
    REQUISITOS DE IDIOMA Y ADAPTACIÓN:
    1. IDIOMA: Todo el contenido textual DEBE estar en ESPAÑOL.
    2. POBLACIÓN: Profesionales de la salud en Latinoamérica.
    
    ESTRUCTURA DE CADA DIAPOSITIVA:
    - TÍTULO: Toma el título proporcionado y úsalo como eje central.
    - CONTENIDO: Genera 3-5 puntos concisos que complementen la imagen. Ajusta el tamaño y la cantidad de texto para que la imagen siga siendo la protagonista.
    - DINAMISMO: Ajusta el tono y la profundidad del texto según la complejidad visual de la imagen sugerida.
    - NOTAS: Información técnica detallada, Base Fisiológica y Referencias con DOIs.
  `;

  const userPrompt = `Genera una presentación detallada basada en este temario: ${syllabus}. 
    RECUERDA: Todo el contenido debe estar en ESPAÑOL (excepto las referencias originales en las notas).
    Responde estrictamente en formato JSON siguiendo el esquema proporcionado.`;

  try {
    const response = await ai.models.generateContent({
      model,
      contents: userPrompt,
      config: {
        systemInstruction,
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            slides: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  title: { type: Type.STRING },
                  subtitle: { type: Type.STRING, description: "Un subtítulo corto, como un rango de tiempo (ej: '0 - 72 Horas') o una fase." },
                  content: { type: Type.STRING },
                  physiologicalBasis: { type: Type.STRING },
                  molecularMechanisms: { type: Type.STRING },
                  clinicalApplication: { type: Type.STRING },
                  evidenceTable: {
                    type: Type.ARRAY,
                    items: {
                      type: Type.OBJECT,
                      properties: {
                        study: { type: Type.STRING },
                        level: { type: Type.STRING },
                        recommendation: { type: Type.STRING },
                        limitations: { type: Type.STRING }
                      }
                    }
                  },
                  doiList: {
                    type: Type.ARRAY,
                    items: {
                      type: Type.OBJECT,
                      properties: {
                        citation: { type: Type.STRING },
                        doi: { type: Type.STRING },
                        url: { type: Type.STRING }
                      }
                    }
                  },
                  teacherNotes: { type: Type.STRING },
                  imagePrompt: { type: Type.STRING }
                },
                required: ["title", "content", "physiologicalBasis", "clinicalApplication", "evidenceTable", "doiList", "teacherNotes", "imagePrompt"]
              }
            }
          },
          required: ["slides"]
        }
      }
    });

    const text = response.text;
    if (!text) throw new Error("No se recibió respuesta de la IA");
    
    const parsed = JSON.parse(text);
    const slidesData = parsed.slides || [];
    
    return slidesData.map((s: any, index: number) => ({
      ...s,
      id: `slide-${index}-${Date.now()}`
    }));
  } catch (error: any) {
    console.error("Gemini API Error:", error);
    throw new Error(error.message || "Error en la comunicación con la IA");
  }
}

export async function generateSlideImage(imagePrompt: string): Promise<string> {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) throw new Error("API Key not found");
  
  const ai = new GoogleGenAI({ apiKey });
  const model = "gemini-2.5-flash-image";
  
  const hyperStrictPrompt = `
    **Directiva de Generación de Contenido Médico-Científico (Nivel Experto)**

    **Rol Imperativo:** Eres un Director de Ilustración Médica para una publicación de prestigio (como Netter o Gray's Anatomy). Tu reputación depende de una precisión anatómica del 100%. No eres un artista, eres un educador visual científico.

    **Tarea Crítica:** Generar una ilustración anatómicamente perfecta para el siguiente concepto. El fracaso no es una opción.

    **Concepto a Ilustrar:** ${imagePrompt}

    **Reglas No Negociables de Precisión:**
    1.  **Verificación Obligatoria:** Antes de finalizar la imagen, debes verificar internamente todas las estructuras y sus posiciones contra un atlas anatómico de referencia.
    2.  **Etiquetado de Precisión Milimétrica:** Si se requieren etiquetas, las líneas de señalización deben apuntar EXACTAMENTE a la estructura anatómica correcta. Un error de 1mm es un error total. Ejemplo: la etiqueta "Tendón rotuliano" DEBE apuntar al tendón rotuliano, no a un músculo adyacente como el sóleo.
    3.  **Cero Errores:** No se aceptan errores de ubicación, proporción o nomenclatura. La imagen debe ser utilizable en un examen de anatomía de postgrado.

    **Estilo Visual Requerido:**
    - **Claridad Absoluta:** Estilo de diagrama limpio, moderno, sin ambigüedades.
    - **Calidad de Publicación:** Similar a una ilustración de un libro de texto médico de alta gama.
    - **Idioma:** Todo el texto y etiquetas deben estar en **ESPAÑOL**.

    **Consecuencia por Error:** Cualquier error anatómico, por mínimo que sea, hará que la imagen sea rechazada y considerada inútil. La precisión es el único criterio de éxito.
  `;
  
  const response = await ai.models.generateContent({
    model,
    contents: {
      parts: [
        {
          text: hyperStrictPrompt,
        },
      ],
    },
    config: {
      imageConfig: {
        aspectRatio: "16:9",
      },
    },
  });

  for (const part of response.candidates?.[0]?.content?.parts || []) {
    if (part.inlineData) {
      return `data:image/png;base64,${part.inlineData.data}`;
    }
  }
  
  throw new Error("No image generated");
}

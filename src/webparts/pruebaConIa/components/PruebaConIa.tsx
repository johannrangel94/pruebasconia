import * as React from 'react';
import type { IPruebaConIaProps } from './IPruebaConIaProps';
import { RichText } from "@pnp/spfx-controls-react/lib/RichText";
//import { DefaultButton } from '@fluentui/react';
//import { OpenAI } from 'openai';

import { AadHttpClient } from '@microsoft/sp-http';


export default class PruebaConIa extends React.Component<IPruebaConIaProps> {

  /*private openai = new OpenAI({
        baseURL: 'https://api.deepseek.com',
        apiKey: "sk-bf923e9cce4f454d97c11d47794debb7",
        dangerouslyAllowBrowser: true
  });*/

  constructor(props: IPruebaConIaProps) {
    super(props);
  }

  private async callApi(): Promise<void> {
  const apiResource = "api://8f620bab-cf05-4705-a8cf-485b64e59201"; // el mismo audience de tu Function
  const apiBaseUrl = "https://gptjerp.azurewebsites.net"; // HTTPS

  const client: AadHttpClient = await this.props.context.aadHttpClientFactory.getClient(apiResource);


  console.log("Procederemos a llamar a la API con el token obtenido...");
  const res = await client.post(
    `${apiBaseUrl}/api/tools/spGroup_create`,
    AadHttpClient.configurations.v1,
    {
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        siteUrl: this.props.context.pageContext.web.absoluteUrl,
        groupName: "Test From SPFx",
        role: "Read"
      })
    }
  );

  const text = await res.text();
  console.log("API status:", res.status, text);
}


  async componentDidMount(): Promise<void> {
    await this.callApi();
  }

  // creamos el estado
  state = {
    text: ""
  }

/*
  private async main(html: string) {
    const completion = await this.openai.chat.completions.create({
      model: "deepseek-chat",
      messages: [
        {
          role: "system",
          content:
            "Eres un editor profesional de contenido corporativo en español. " +
            "Recibirás HTML proveniente de un editor Rich Text. " +
            "Debes mejorar significativamente la redacción del texto: " +
            "corrige ortografía y gramática, mejora claridad, eleva el tono a nivel profesional, " +
            "elimina expresiones informales y haz que el mensaje suene más sólido y estructurado. " +
            "Mantén exactamente la estructura y las etiquetas HTML originales " +
            "(p, br, ul, ol, li, strong/b, em/i, u, a, img, h1-h6, blockquote). " +
            "No conviertas a Markdown. No agregues explicaciones. Devuelve únicamente HTML válido."
        },
        { role: "user", content: html }
      ],
      temperature: 0.2
    });

    const improvedHtml = completion.choices?.[0]?.message?.content?.trim() ?? html;
    this.setState({ text: improvedHtml });
  }
*/

  public render(): React.ReactElement<IPruebaConIaProps> {


    return (

      <div>
        {/*
          <DefaultButton text='Asistencia de redaccion' onClick={() => this.main(this.state.text)} />
        */}
        <RichText
          value={this.state.text}
          onChange={(text) => {
            this.setState({ text });
            return text;
          }}
        />
      </div>
    );
  }


}


// ola este es mi blog vienvenidos bamos a romperla duro, seremos los mejores jeje no lo duden.
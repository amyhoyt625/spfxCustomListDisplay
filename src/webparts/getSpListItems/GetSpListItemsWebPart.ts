import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';

import styles from './GetSpListItemsWebPart.module.scss';
import * as strings from 'GetSpListItemsWebPartStrings';

import {
  SPHttpClient,
  SPHttpClientResponse   
} from '@microsoft/sp-http';
import {
  Environment,
  EnvironmentType
} from '@microsoft/sp-core-library';

export interface IGetSpListItemsWebPartProps {
  description: string;
}
export interface ISPLists {
  value: ISPList[];
}

export interface ISPList {
  Title: string;
  Conros_ProductCode : string;
  Conros_ProductDescription :string;
}
  
export default class GetSpListItemsWebPart extends BaseClientSideWebPart<IGetSpListItemsWebPartProps> {
  private _getListData(): Promise<ISPLists> {
    return this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + "/_api/web/lists/GetByTitle('Conros Products')/Items",SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
        return response.json();
        });
    }

    private _renderListAsync(): void {
      if (
        Environment.type === EnvironmentType.SharePoint ||
        Environment.type === EnvironmentType.ClassicSharePoint
      ) {
        // Ensure we handle any errors from the promise
        void this._getListData()
          .then((response) => {
            if (response && response.value && response.value.length > 0) {
              this._renderList(response.value);
            } else {
              const listContainer = this.domElement.querySelector('#spListContainer');
              if (listContainer) {
                listContainer.innerHTML = '<p>No items found in the list.</p>';
              }
            }
          })
          .catch((error) => {
            console.error('Error retrieving SharePoint list data:', error);
            const listContainer = this.domElement.querySelector('#spListContainer');
            if (listContainer) {
              listContainer.innerHTML = `<p style="color:red;">Error loading list: ${error.message}</p>`;
            }
          });
      }
    }

    
    private _renderList(items: ISPList[]): void {
      let html: string = `<div class="${styles.cardsContainer}">`;
      
      items.forEach((item: ISPList) => {
        html += `
          <div class="${styles.productCard}">
            <h3 class="${styles.cardTitle}">${item.Title}</h3>
            <div class="${styles.cardContent}">
              <div class="${styles.cardField}">
                <span class="${styles.fieldLabel}">Product Code:</span>
                <span class="${styles.fieldValue}">${item.Conros_ProductCode}</span>
              </div>
              <div class="${styles.cardField}">
                <span class="${styles.fieldLabel}">Description:</span>
                <span class="${styles.fieldValue}">${item.Conros_ProductDescription}</span>
              </div>
            </div>
          </div>
        `;
      });
      
      html += '</div>';
    
      const listContainer: HTMLElement | null = this.domElement.querySelector('#spListContainer');
      if (listContainer) {
        listContainer.innerHTML = html;
      } else {
        console.error('spListContainer element not found');
      }
    }
      
    public render(): void {
      this.domElement.innerHTML = `
        <div class="${styles.getSpListItems}">
          <div class="${styles.container}">
            <div class="${styles.header}">
              <div class="${styles.headerContent}">
                <span class="${styles.welcomeTitle}">Welcome back!</span>
                <p class="${styles.welcomeText}">This Sharepoint List is stored in my ${this.context.pageContext.web.title}</p>
              </div>
            </div>
            
            <div class="${styles.listSection}">
              <div id="spListContainer"></div>
            </div>

                        <!-- NEW: Add Item Form -->
            <div class="${styles.addItemSection}">
              <h3 class="${styles.formTitle}">Add New Product</h3>
              <div class="${styles.formGroup}">
                <label class="${styles.formLabel}">Title:</label>
                <input type="text" id="titleInput" class="${styles.formInput}" placeholder="Enter product title" />
              </div>
              <div class="${styles.formGroup}">
                <label class="${styles.formLabel}">Product Code:</label>
                <input type="text" id="productCodeInput" class="${styles.formInput}" placeholder="Enter product code" />
              </div>
              <div class="${styles.formGroup}">
                <label class="${styles.formLabel}">Description:</label>
                <textarea id="descriptionInput" class="${styles.formTextarea}" placeholder="Enter product description" rows="3"></textarea>
              </div>
              <button id="addItemButton" class="${styles.addButton}">Add Product</button>
              <div id="formMessage" class="${styles.formMessage}"></div>
            </div>
            
          </div>
        </div>`;
    
      this._renderListAsync();
      this._setButtonEventHandlers();
    }

    private _addListItem(): Promise<SPHttpClientResponse> {
      const titleInput = this.domElement.querySelector('#titleInput') as HTMLInputElement;
      const productCodeInput = this.domElement.querySelector('#productCodeInput') as HTMLInputElement;
      const descriptionInput = this.domElement.querySelector('#descriptionInput') as HTMLTextAreaElement;
    
      const body: string = JSON.stringify({
        'Title': titleInput.value,
        'Conros_ProductCode': productCodeInput.value,
        'Conros_ProductDescription': descriptionInput.value
      });
    
      return this.context.spHttpClient.post(
        this.context.pageContext.web.absoluteUrl + "/_api/web/lists/GetByTitle('Conros Products')/Items",
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-type': 'application/json;odata=nometadata',
            'odata-version': ''
          },
          body: body
        }
      );
    }

    private _setButtonEventHandlers(): void {
      const addButton = this.domElement.querySelector('#addItemButton');
      const messageDiv = this.domElement.querySelector('#formMessage') as HTMLElement;
      
      if (addButton) {
        addButton.addEventListener('click', () => {
          const titleInput = this.domElement.querySelector('#titleInput') as HTMLInputElement;
          const productCodeInput = this.domElement.querySelector('#productCodeInput') as HTMLInputElement;
          const descriptionInput = this.domElement.querySelector('#descriptionInput') as HTMLTextAreaElement;
    
          // Validate inputs
          if (!titleInput.value || !productCodeInput.value || !descriptionInput.value) {
            messageDiv.innerHTML = '<span style="color: red;">Please fill in all fields.</span>';
            return;
          }
    
          messageDiv.innerHTML = '<span style="color: blue;">Adding product...</span>';
    
          void this._addListItem()
            .then((response: SPHttpClientResponse) => {
              if (response.ok) {
                messageDiv.innerHTML = '<span style="color: green;">Product added successfully!</span>';
                
                // Clear form
                titleInput.value = '';
                productCodeInput.value = '';
                descriptionInput.value = '';
                
                // Refresh the list
                this._renderListAsync();
                
                // Clear message after 3 seconds
                setTimeout(() => {
                  messageDiv.innerHTML = '';
                }, 3000);
              } else {
                messageDiv.innerHTML = '<span style="color: red;">Error adding product.</span>';
              }
            })
            .catch((error) => {
              console.error('Error adding item:', error);
              messageDiv.innerHTML = `<span style="color: red;">Error: ${error.message}</span>`;
            });
        });
      }
    }


  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      
      ]
    };
  }
}